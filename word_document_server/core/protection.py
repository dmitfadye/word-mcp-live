"""
Document protection / digital signature functionality for Word Document Server.

Password protection uses real Office encryption (msoffcrypto-tool). Restricted
editing writes a real ``w:documentProtection`` element into word/settings.xml.
Digital signatures store a SHA-256 hash of the final package in a sidecar
``.protection`` JSON file; the hash is computed after the visible signature
block is saved so an untouched signature verifies immediately.
"""
import os
import io
import json
import base64
import hashlib
import hmac
import struct
import datetime
import shutil
import zipfile
from typing import Dict, List, Tuple, Optional, Any

from lxml import etree

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'


def _metadata_path(doc_path: str) -> str:
    base_path, _ = os.path.splitext(doc_path)
    return f"{base_path}.protection"


def _read_metadata(doc_path: str) -> Optional[Dict[str, Any]]:
    metadata_path = _metadata_path(doc_path)
    if not os.path.exists(metadata_path):
        return None
    try:
        with open(metadata_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def _write_metadata(doc_path: str, data: Dict[str, Any]) -> None:
    with open(_metadata_path(doc_path), 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2)


# ============================================================================
# ENCRYPTION HELPERS
# ============================================================================

def is_encrypted_document(doc_path: str) -> bool:
    """Return True when the file is an encrypted Office package."""
    if not os.path.exists(doc_path):
        return False
    try:
        with open(doc_path, 'rb') as f:
            office_file = __import__('msoffcrypto').OfficeFile(f)
            return bool(office_file.is_encrypted())
    except Exception:
        try:
            with open(doc_path, 'rb') as f:
                return f.read(8) == bytes.fromhex('D0CF11E0A1B11AE1')
        except OSError:
            return False


def _decrypt_to_bytes(doc_path: str, password: str) -> bytes:
    import msoffcrypto
    with open(doc_path, 'rb') as f:
        office_file = msoffcrypto.OfficeFile(f)
        office_file.load_key(password=password)
        out = io.BytesIO()
        office_file.decrypt(outfile=out)
        return out.getvalue()


def _encrypt_file(doc_path: str, password: str) -> None:
    import msoffcrypto
    temp_fd, temp_path = __import__('tempfile').mkstemp(
        suffix='.docx', dir=os.path.dirname(os.path.abspath(doc_path)) or None)
    os.close(temp_fd)
    try:
        with open(doc_path, 'rb') as f:
            office_file = msoffcrypto.OfficeFile(f)
            office_file.load_key(password=password)
            with open(temp_path, 'wb') as out_file:
                office_file.encrypt(password=password, outfile=out_file)
        os.replace(temp_path, doc_path)
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.unlink(temp_path)
            except OSError:
                pass
        raise


def add_protection_info(doc_path: str, protection_type: str, password_hash: str,
                        sections: Optional[List[str]] = None,
                        signature_info: Optional[Dict[str, Any]] = None,
                        raw_password: Optional[str] = None) -> bool:
    """Legacy helper: write the .protection sidecar (and optionally encrypt).

    New protection tools write real OOXML metadata directly; this function is
    kept for API compatibility and for the signature sidecar.
    """
    protection_data = {
        "type": protection_type,
        "password_hash": password_hash,
        "applied_date": datetime.datetime.now().isoformat(),
    }
    if sections is not None:
        protection_data["editable_sections"] = list(sections)
    if signature_info:
        protection_data["signature"] = signature_info

    try:
        if protection_type == "password" and raw_password:
            _encrypt_file(doc_path, raw_password)
            protection_data["true_encryption"] = True
        _write_metadata(doc_path, protection_data)
        return True
    except Exception as e:
        print(f"Protection error: {str(e)}")
        return False


# ============================================================================
# REAL w:documentProtection
# ============================================================================

_SETTINGS_AFTER_DOCUMENTPROTECTION = {
    'autoFormatOverride', 'styleLockTheme', 'styleLockQFSet', 'defaultTabStop',
    'autoHyphenation', 'consecutiveHyphenLimit', 'hyphenationZone',
    'doNotHyphenateCaps', 'showEnvelope', 'summaryLength',
    'clickAndTypeStyle', 'defaultTableStyle', 'evenAndOddHeaders',
    'bookFoldRevPrinting', 'bookFoldPrinting', 'bookFoldPrintingSheets',
    'drawingGridHorizontalSpacing', 'drawingGridVerticalSpacing',
    'displayHorizontalDrawingGridEvery', 'displayVerticalDrawingGridEvery',
    'doNotUseMarginsForDrawingGridOrigin', 'drawingGridHorizontalOrigin',
    'drawingGridVerticalOrigin', 'doNotShadeFormData', 'noPunctuationKerning',
    'characterSpacingControl', 'printTwoOnOne', 'strictFirstAndLastChars',
    'noLineBreaksAfter', 'noLineBreaksBefore', 'savePreviewPicture',
    'doNotValidateAgainstSchema', 'saveInvalidXml', 'ignoreMixedContent',
    'alwaysShowPlaceholderText', 'doNotDemarcateInvalidXml',
    'saveXmlDataOnly', 'useXSLTWhenSaving', 'saveThroughXslt', 'showXMLTags',
    'alwaysMergeEmptyNamespace', 'updateFields', 'hdrShapeDefaults',
    'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr',
    'uiCompat97To2003', 'attachedSchema', 'themeFontLang',
    'clrSchemeMapping', 'doNotIncludeSubdocsInStats',
    'doNotAutoCompressPictures', 'forceUpgrade', 'captions',
    'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults',
    'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator',
}

_HASH_INFO = {
    4: 'sha1',
    12: 'sha256',
    13: 'sha384',
    14: 'sha512',
}
_HASH_NAME_TO_SID = {name: sid for sid, name in _HASH_INFO.items()}
DEFAULT_PROTECTION_HASH = 'sha512'
DEFAULT_SPIN_COUNT = 100000


def compute_protection_hash(password: str, salt: bytes,
                            spin_count: int = DEFAULT_SPIN_COUNT,
                            algorithm: str = DEFAULT_PROTECTION_HASH) -> bytes:
    """Compute an OOXML documentProtection password hash."""
    digest = hashlib.new(
        algorithm, salt + (password or '').encode('utf-16-le')).digest()
    for i in range(int(spin_count)):
        digest = hashlib.new(
            algorithm, digest + struct.pack('<I', i & 0xFFFFFFFF)).digest()
    return digest


def _get_or_create_settings_root(zin, modified):
    W = f'{{{W_NS}}}'
    names = zin.namelist()
    if 'word/settings.xml' in names:
        return etree.fromstring(zin.read('word/settings.xml')), modified

    settings_root = etree.Element(W + 'settings', nsmap={'w': W_NS})
    modified['word/settings.xml'] = settings_root

    # Ensure relationship to settings.xml.
    if 'word/_rels/document.xml.rels' in names:
        rels_root = etree.fromstring(zin.read('word/_rels/document.xml.rels'))
    else:
        rels_root = etree.Element(
            f'{{{REL_NS}}}Relationships', nsmap={None: REL_NS})
        modified['word/_rels/document.xml.rels'] = rels_root
    REL = f'{{{REL_NS}}}'
    has_rel = any(
        (rel.get('Type') or '').endswith('/settings')
        for rel in rels_root.findall(REL + 'Relationship')
    )
    if not has_rel:
        existing_ids = {
            rel.get('Id') for rel in rels_root.findall(REL + 'Relationship')
            if rel.get('Id')
        }
        n = 1
        while f'rId{n}' in existing_ids:
            n += 1
        rel = etree.SubElement(rels_root, REL + 'Relationship')
        rel.set('Id', f'rId{n}')
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings')
        rel.set('Target', 'settings.xml')

    # Ensure content type override.
    if '[Content_Types].xml' in names:
        ct_root = etree.fromstring(zin.read('[Content_Types].xml'))
    else:
        ct_root = etree.Element(
            f'{{{CT_NS}}}Types', nsmap={None: CT_NS})
    CT = f'{{{CT_NS}}}'
    has_override = any(
        ov.get('PartName') == '/word/settings.xml'
        for ov in ct_root.findall(CT + 'Override')
    )
    if not has_override:
        ov = etree.SubElement(ct_root, CT + 'Override')
        ov.set('PartName', '/word/settings.xml')
        ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml')
    modified['[Content_Types].xml'] = ct_root
    return settings_root, modified


def _serialize_modified_zip(doc_path: str, temp_path: str,
                            modified_roots: Dict[str, Any]) -> None:
    serialized = {
        name: etree.tostring(root, xml_declaration=True, encoding='UTF-8',
                             standalone=True)
        for name, root in modified_roots.items()
    }
    with zipfile.ZipFile(doc_path, 'r') as zin:
        with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in serialized:
                    continue
                zout.writestr(item, zin.read(item.filename))
            for name, data in serialized.items():
                zout.writestr(name, data)


def apply_document_protection(doc_path: str, password: Optional[str] = None,
                              edit: str = 'readOnly',
                              spin_count: int = DEFAULT_SPIN_COUNT) -> None:
    """Write a real w:documentProtection element into word/settings.xml."""
    W = f'{{{W_NS}}}'
    valid_edit = {'readOnly', 'comments', 'trackedChanges', 'forms'}
    if edit not in valid_edit:
        raise ValueError(f"Unsupported protection edit mode: {edit}")
    temp_path = doc_path + '.tmp'
    modified = {}
    try:
        with zipfile.ZipFile(doc_path, 'r') as zin:
            settings_root, modified = _get_or_create_settings_root(zin, modified)

        prot = settings_root.find(W + 'documentProtection')
        if prot is None:
            prot = etree.Element(W + 'documentProtection')
            pos = len(settings_root)
            for i, child in enumerate(settings_root):
                if etree.QName(child).localname in _SETTINGS_AFTER_DOCUMENTPROTECTION:
                    pos = i
                    break
            settings_root.insert(pos, prot)

        prot.set(W + 'edit', edit)
        prot.set(W + 'enforcement', '1')

        # Clear password attributes from any previous protection.
        for attr in ('cryptProviderType', 'cryptAlgorithmClass',
                     'cryptAlgorithmType', 'cryptAlgorithmSid',
                     'cryptSpinCount', 'hash', 'salt'):
            prot.attrib.pop(W + attr, None)

        if password:
            salt = os.urandom(16)
            digest = compute_protection_hash(
                password, salt, spin_count=spin_count,
                algorithm=DEFAULT_PROTECTION_HASH)
            prot.set(W + 'cryptProviderType', 'rsAESFull')
            prot.set(W + 'cryptAlgorithmClass', 'hash')
            prot.set(W + 'cryptAlgorithmType', 'typeAny')
            prot.set(W + 'cryptAlgorithmSid',
                     str(_HASH_NAME_TO_SID[DEFAULT_PROTECTION_HASH]))
            prot.set(W + 'cryptSpinCount', str(int(spin_count)))
            prot.set(W + 'hash', base64.b64encode(digest).decode('ascii'))
            prot.set(W + 'salt', base64.b64encode(salt).decode('ascii'))

        modified['word/settings.xml'] = settings_root
        _serialize_modified_zip(doc_path, temp_path, modified)
        os.replace(temp_path, doc_path)
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass
        raise


def remove_document_protection(doc_path: str) -> bool:
    """Remove w:documentProtection from word/settings.xml if present."""
    W = f'{{{W_NS}}}'
    temp_path = doc_path + '.tmp'
    try:
        with zipfile.ZipFile(doc_path, 'r') as zin:
            names = zin.namelist()
            if 'word/settings.xml' not in names:
                return False
            settings_root = etree.fromstring(zin.read('word/settings.xml'))
        prot = settings_root.find(W + 'documentProtection')
        if prot is None:
            return False
        settings_root.remove(prot)
        _serialize_modified_zip(
            doc_path, temp_path, {'word/settings.xml': settings_root})
        os.replace(temp_path, doc_path)
        return True
    except Exception:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass
        raise


def remove_document_protection_verified(doc_path: str,
                                        password: Optional[str] = None) -> Tuple[bool, str]:
    """Verify the password (when required) and remove w:documentProtection."""
    if not os.path.exists(doc_path):
        return False, f"File not found: {doc_path}"
    if is_encrypted_document(doc_path):
        return False, "Document is encrypted; use password decryption instead"
    W = f'{{{W_NS}}}'
    try:
        with zipfile.ZipFile(doc_path, 'r') as zf:
            if 'word/settings.xml' not in zf.namelist():
                return False, "Document is not protected"
            settings_root = etree.fromstring(zf.read('word/settings.xml'))
    except Exception as e:
        return False, f"Error reading document protection: {e}"
    prot = settings_root.find(W + 'documentProtection')
    if prot is None:
        return False, "Document is not protected"

    requires_password = bool(prot.get(W + 'hash') and prot.get(W + 'salt'))
    if requires_password:
        if not password:
            return False, "Password is required to remove document protection"
        if not _verify_document_protection_password(password, prot, W):
            return False, "Incorrect password"

    try:
        remove_document_protection(doc_path)
    except Exception as e:
        return False, f"Error removing document protection: {e}"
    return True, "Document protection removed successfully"


def _verify_document_protection_password(password: str, prot, W: str) -> bool:
    hash_b64 = prot.get(W + 'hash')
    salt_b64 = prot.get(W + 'salt')
    if not hash_b64 or not salt_b64:
        return False
    try:
        expected = base64.b64decode(hash_b64)
        salt = base64.b64decode(salt_b64)
    except Exception:
        return False
    try:
        sid = int(prot.get(W + 'cryptAlgorithmSid') or '14')
    except ValueError:
        sid = 14
    algorithm = _HASH_INFO.get(sid, 'sha512')
    try:
        spin_count = int(prot.get(W + 'cryptSpinCount') or DEFAULT_SPIN_COUNT)
    except ValueError:
        spin_count = DEFAULT_SPIN_COUNT
    actual = compute_protection_hash(
        password, salt, spin_count=spin_count, algorithm=algorithm)
    return hmac.compare_digest(actual, expected)


def verify_document_protection(doc_path: str, password: Optional[str] = None) -> Tuple[bool, str]:
    """Verify real document protection (encryption or w:documentProtection)."""
    if not os.path.exists(doc_path):
        return False, f"File not found: {doc_path}"

    if is_encrypted_document(doc_path):
        if password is None:
            return True, "Document is protected with password encryption (password required to verify)"
        try:
            _decrypt_to_bytes(doc_path, password)
            return True, "Document is protected with password encryption (password verified)"
        except Exception as e:
            # msoffcrypto raises InvalidKeyError for wrong passwords.
            if type(e).__name__ == 'InvalidKeyError' or 'password' in str(e).lower():
                return False, "Incorrect password"
            return False, f"Error verifying encrypted document: {e}"

    W = f'{{{W_NS}}}'
    try:
        with zipfile.ZipFile(doc_path, 'r') as zf:
            if 'word/settings.xml' not in zf.namelist():
                return False, "Document is not protected"
            settings_root = etree.fromstring(zf.read('word/settings.xml'))
    except Exception as e:
        return False, f"Error verifying protection: {e}"

    prot = settings_root.find(W + 'documentProtection')
    if prot is None:
        return False, "Document is not protected"

    enforcement = prot.get(W + 'enforcement')
    if enforcement is not None and enforcement.lower() in ('0', 'false', 'off'):
        return False, "Document protection is not enforced"

    edit = prot.get(W + 'edit') or 'readOnly'
    if password is not None:
        if prot.get(W + 'hash') and prot.get(W + 'salt'):
            if not _verify_document_protection_password(password, prot, W):
                return False, "Incorrect password"
        else:
            metadata = _read_metadata(doc_path)
            if metadata and metadata.get('password_hash'):
                expected = hashlib.sha256(password.encode()).hexdigest()
                if expected != metadata.get('password_hash'):
                    return False, "Incorrect password"
            else:
                return True, f"Document is protected with {edit} protection (no password set)"
        return True, f"Document is protected with {edit} protection (password verified)"

    return True, f"Document is protected with {edit} protection"


def is_section_editable(doc_path: str, section_name: str) -> bool:
    """Check whether a section is editable in a restricted document."""
    if not os.path.exists(doc_path):
        return False
    if is_encrypted_document(doc_path):
        return False
    W = f'{{{W_NS}}}'
    try:
        with zipfile.ZipFile(doc_path, 'r') as zf:
            if 'word/settings.xml' in zf.namelist():
                settings_root = etree.fromstring(zf.read('word/settings.xml'))
                prot = settings_root.find(W + 'documentProtection')
                if prot is not None:
                    enforcement = prot.get(W + 'enforcement')
                    if enforcement is None or enforcement.lower() not in ('0', 'false', 'off'):
                        metadata = _read_metadata(doc_path) or {}
                        editable = metadata.get('editable_sections', [])
                        return section_name in editable
    except Exception:
        return False

    metadata = _read_metadata(doc_path)
    if not metadata:
        return True
    if metadata.get("type") != "restricted":
        return metadata.get("type") != "password"
    return section_name in metadata.get("editable_sections", [])


# ============================================================================
# SIGNATURES
# ============================================================================

def compute_document_hash(doc_path: str) -> str:
    """Deterministic SHA-256 over the meaningful content of a .docx package.

    Zip metadata/timestamps are ignored; docProps/core.xml is skipped because
    python-docx updates its modified timestamp even on a no-op save.
    """
    h = hashlib.sha256()
    with zipfile.ZipFile(doc_path, 'r') as zf:
        for name in sorted(zf.namelist()):
            if name == 'docProps/core.xml':
                continue
            data = zf.read(name)
            h.update(name.encode('utf-8'))
            h.update(b'\0')
            h.update(len(data).to_bytes(8, 'little'))
            h.update(data)
    return h.hexdigest()


def _legacy_text_hash(doc) -> str:
    text_content = "\n".join([p.text for p in doc.paragraphs])
    return hashlib.sha256(text_content.encode()).hexdigest()


def create_signature_info(doc, signer_name: str, reason: Optional[str] = None,
                          content_hash: Optional[str] = None,
                          hash_version: Optional[str] = None) -> Dict[str, Any]:
    """Create signature metadata for a document.

    When content_hash is omitted the historical paragraph-text hash is used;
    tools pass the SHA-256 package hash computed after saving the visible
    signature block.
    """
    signature_info = {
        "signer": signer_name,
        "timestamp": datetime.datetime.now().isoformat(),
    }
    if reason:
        signature_info["reason"] = reason

    if content_hash is None:
        signature_info["content_hash"] = _legacy_text_hash(doc)
        signature_info["hash_version"] = hash_version or "text-v1"
    else:
        signature_info["content_hash"] = content_hash
        signature_info["hash_version"] = hash_version or "package-v1"
    return signature_info


def verify_signature(doc_path: str) -> Tuple[bool, str]:
    """Verify a document's stored signature hash."""
    from docx import Document

    metadata = _read_metadata(doc_path)
    if not metadata:
        return False, "Document is not signed"

    try:
        if metadata.get("type") != "signature":
            return False, f"Document is protected with {metadata.get('type')} protection, not a signature"

        signature_info = metadata.get("signature", {})
        original_hash = signature_info.get("content_hash")
        if not original_hash:
            return False, "Invalid signature: missing content hash"

        if signature_info.get("hash_version") == "package-v1":
            current_hash = compute_document_hash(doc_path)
        else:
            doc = Document(doc_path)
            current_hash = _legacy_text_hash(doc)

        if current_hash != original_hash:
            return False, f"Document has been modified since it was signed by {signature_info.get('signer')}"

        return True, (
            f"Document signature is valid. Signed by {signature_info.get('signer')} "
            f"on {signature_info.get('timestamp')}"
        )
    except Exception as e:
        return False, f"Error verifying signature: {str(e)}"
