"""
Protection tools for Word Document Server.

These tools handle document protection features such as
password protection, restricted editing, and digital signatures.
"""
import os
import io
import json
import uuid
import hashlib
import datetime
from typing import List, Optional

from docx import Document
import msoffcrypto

from word_document_server.utils.file_utils import (
    check_file_writeable, ensure_docx_extension, get_file_lock,
)
from word_document_server.core.protection import (
    add_protection_info,
    apply_document_protection,
    create_signature_info,
    compute_document_hash,
    is_encrypted_document,
    remove_document_protection_verified,
    verify_document_protection,
    verify_signature,
)


async def protect_document(filename: str, password: str) -> str:
    """Encrypt a Word document with a real Office password (msoffcrypto)."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot protect document: {error_message}"

    try:
        async with get_file_lock(filename):
            with open(filename, "rb") as infile:
                original_data = infile.read()

            file = msoffcrypto.OfficeFile(io.BytesIO(original_data))
            file.load_key(password=password)

            encrypted_data_io = io.BytesIO()
            file.encrypt(password=password, outfile=encrypted_data_io)

            with open(filename, "wb") as outfile:
                outfile.write(encrypted_data_io.getvalue())

            base_path, _ = os.path.splitext(filename)
            metadata_path = f"{base_path}.protection"
            if os.path.exists(metadata_path):
                os.remove(metadata_path)

        return f"Document {filename} encrypted successfully with password."

    except Exception as e:
        try:
            if 'original_data' in locals():
                with open(filename, "wb") as outfile:
                    outfile.write(original_data)
                return f"Failed to encrypt document {filename}: {str(e)}. Original file restored."
            return f"Failed to encrypt document {filename}: {str(e)}. Could not restore original file."
        except Exception as restore_e:
            return (
                f"Failed to encrypt document {filename}: {str(e)}. "
                f"Also failed to restore original file: {str(restore_e)}"
            )


async def add_restricted_editing(filename: str, password: str, editable_sections: List[str]) -> str:
    """Protect a document with a real Word w:documentProtection restriction.

    The document becomes read-only in Word; the password is written using the
    OOXML documentProtection hash attributes. Requested editable section names
    are recorded in the .protection sidecar metadata.
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    if is_encrypted_document(filename):
        return (
            f"Cannot add restricted editing to {filename}: the document is "
            "encrypted. Unprotect it first."
        )

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot protect document: {error_message}"

    editable_sections = list(editable_sections or [])
    try:
        async with get_file_lock(filename):
            apply_document_protection(
                filename,
                password=password if password else None,
                edit="readOnly",
            )
            password_hash = (
                hashlib.sha256(password.encode()).hexdigest() if password else ""
            )
            success = add_protection_info(
                filename,
                protection_type="restricted",
                password_hash=password_hash,
                sections=editable_sections,
            )

        if not success:
            return f"Failed to protect document {filename} with restricted editing"
        if not editable_sections:
            return (
                f"Document {filename} protected with read-only editing restrictions. "
                "No editable sections specified; the document is fully protected."
            )
        return (
            f"Document {filename} protected with restricted editing. "
            f"Editable sections: {', '.join(editable_sections)}"
        )
    except Exception as e:
        return f"Failed to add restricted editing: {str(e)}"


async def add_digital_signature(filename: str, signer_name: str, reason: Optional[str] = None) -> str:
    """Sign a document: add a visible signature block and store its package hash.

    The SHA-256 package hash is computed *after* the visible signature block is
    saved, so verify_document/verify_signature succeed immediately.
    """
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot add signature to document: {error_message}"

    if is_encrypted_document(filename):
        return (
            f"Cannot add signature to document {filename}: the document is encrypted. "
            "Unprotect it first."
        )

    try:
        async with get_file_lock(filename):
            doc = Document(filename)
            signature_id = uuid.uuid4().hex[:8]
            now = datetime.datetime.now()

            doc.add_paragraph("")
            signature_para = doc.add_paragraph()
            bold_run = signature_para.add_run(f"Digitally signed by: {signer_name}")
            bold_run.bold = True
            if reason:
                signature_para.add_run().add_break()
                signature_para.add_run(f"Reason: {reason}")
            signature_para.add_run().add_break()
            signature_para.add_run(f"Date: {now.strftime('%Y-%m-%d %H:%M:%S')}")
            signature_para.add_run().add_break()
            signature_para.add_run(f"Signature ID: {signature_id}")

            # Save first; the hash must cover the final package bytes/content.
            doc.save(filename)
            content_hash = compute_document_hash(filename)
            signature_info = create_signature_info(
                doc, signer_name, reason,
                content_hash=content_hash, hash_version="package-v1",
            )
            signature_info["signature_id"] = signature_id
            success = add_protection_info(
                filename,
                protection_type="signature",
                password_hash="",
                signature_info=signature_info,
            )

        if success:
            return f"Digital signature added to document {filename}"
        return f"Failed to add digital signature to document {filename}"
    except Exception as e:
        return f"Failed to add digital signature: {str(e)}"


async def verify_document(filename: str, password: Optional[str] = None) -> str:
    """Verify encrypted protection, documentProtection, or a stored signature."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    try:
        # Encrypted files cannot be opened as zip/python-docx; msoffcrypto verifies.
        if is_encrypted_document(filename):
            is_verified, message = verify_document_protection(filename, password)
            if not is_verified and password:
                return f"Document verification failed: {message}"
            return message

        base_path, _ = os.path.splitext(filename)
        metadata_path = f"{base_path}.protection"

        if os.path.exists(metadata_path):
            try:
                with open(metadata_path, 'r', encoding='utf-8') as f:
                    protection_data = json.load(f)
                if protection_data.get("type") == "signature":
                    _is_valid, message = verify_signature(filename)
                    return message
            except Exception as e:
                return f"Error verifying signature: {str(e)}"

        is_verified, message = verify_document_protection(filename, password)
        if not is_verified and password:
            return f"Document verification failed: {message}"
        return message
    except Exception as e:
        return f"Failed to verify document: {str(e)}"


async def unprotect_document(filename: str, password: str) -> str:
    """Remove password encryption or real w:documentProtection from a document."""
    filename = ensure_docx_extension(filename)

    if not os.path.exists(filename):
        return f"Document {filename} does not exist"

    is_writeable, error_message = check_file_writeable(filename)
    if not is_writeable:
        return f"Cannot modify document: {error_message}"

    if not is_encrypted_document(filename):
        try:
            async with get_file_lock(filename):
                success, message = remove_document_protection_verified(
                    filename, password)
                if success:
                    base_path, _ = os.path.splitext(filename)
                    metadata_path = f"{base_path}.protection"
                    if os.path.exists(metadata_path):
                        try:
                            with open(metadata_path, 'r', encoding='utf-8') as f:
                                metadata = json.load(f)
                            if metadata.get('type') == 'restricted':
                                os.remove(metadata_path)
                        except Exception:
                            pass
                    return f"Document {filename} protection removed successfully."
            if message == "Document is not protected":
                return f"Document {filename} is not protected."
            return f"Failed to remove protection from {filename}: {message}"
        except Exception as e:
            return f"Failed to remove protection from {filename}: {str(e)}"

    try:
        async with get_file_lock(filename):
            with open(filename, "rb") as infile:
                encrypted_data = infile.read()

            file = msoffcrypto.OfficeFile(io.BytesIO(encrypted_data))
            file.load_key(password=password)

            decrypted_data_io = io.BytesIO()
            file.decrypt(outfile=decrypted_data_io)

            with open(filename, "wb") as outfile:
                outfile.write(decrypted_data_io.getvalue())

        return f"Document {filename} decrypted successfully."

    except msoffcrypto.exceptions.InvalidKeyError:
        return f"Failed to decrypt document {filename}: Incorrect password."
    except msoffcrypto.exceptions.InvalidFormatError:
        return (
            f"Failed to decrypt document {filename}: "
            "File is not encrypted or is not a supported Office format."
        )
    except Exception as e:
        try:
            if 'encrypted_data' in locals():
                with open(filename, "wb") as outfile:
                    outfile.write(encrypted_data)
                return f"Failed to decrypt document {filename}: {str(e)}. Encrypted file restored."
            return f"Failed to decrypt document {filename}: {str(e)}. Could not restore encrypted file."
        except Exception as restore_e:
            return (
                f"Failed to decrypt document {filename}: {str(e)}. "
                f"Also failed to restore encrypted file: {str(restore_e)}"
            )
