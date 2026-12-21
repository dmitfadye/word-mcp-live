"""OOXML-aware document merging.

The original ``merge_documents`` rebuilt a document from ``paragraph.text``,
which dropped inline formatting, hyperlinks, images, lists and document order
(tables were appended after all paragraphs).  The helpers here copy body
elements as XML instead, so the merged document keeps the original structure
and formatting of every source document.

What is preserved
-----------------
* body order: paragraphs, tables, content controls, etc.
* inline run formatting, styles, colors, lists (numbering definitions are
  imported and their IDs remapped)
* images (imported into the target package and relationship IDs remapped)
* hyperlinks (external relationships re-created)
* real footnotes and endnotes (definitions copied and IDs remapped)
* bookmarks (IDs made unique across documents)
* the first source document's styles, theme, section layout and
  headers/footers (the target starts as a copy of the first document)

Limitations
-----------
Headers/footers, page size/margins and theme of *subsequent* documents are not
merged; their content flows into the first document's last section.  Comments
from subsequent documents are not imported.
"""

import copy
import io
import os
from typing import Dict, Any, List, Optional
from lxml import etree

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part, XmlPart
from docx.opc.packuri import PackURI
from docx.oxml.ns import qn

from word_document_server.core.footnotes import (
    NOTE_KINDS,
    RESERVED_FOOTNOTE_IDS,
    _create_minimal_notes_xml_root,
    _ensure_note_styles_root,
    _is_separator_note,
)


W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
_REL_ATTRS = {R + 'embed', R + 'id', R + 'link'}


def _related_part(doc, reltype: str):
    try:
        return doc.part.part_related_by(reltype)
    except KeyError:
        return None


def _part_element(part):
    if isinstance(part, XmlPart):
        return part.element
    return etree.fromstring(part.blob)


def _append_body_element(target_doc, element) -> None:
    body = target_doc.element.body
    sect_pr = body.find(W + 'sectPr')
    if sect_pr is not None:
        sect_pr.addprevious(element)
    else:
        body.append(element)


# ---------------------------------------------------------------------------
# Relationships (images, hyperlinks)
# ---------------------------------------------------------------------------

def _copy_relationship(rel, target_doc) -> Optional[str]:
    """Recreate a source relationship in the target document; return new rId."""
    if rel.is_external:
        return target_doc.part.relate_to(
            rel.target_ref, rel.reltype, is_external=True)

    source_part = rel.target_part
    if rel.reltype == RT.IMAGE:
        try:
            new_rid, _image = target_doc.part.get_or_add_image(
                io.BytesIO(source_part.blob))
            return new_rid
        except Exception:
            pass

    package = target_doc.part.package
    original = str(source_part.partname)
    directory = os.path.dirname(original) or '/word'
    extension = os.path.splitext(original)[1]
    partname = package.next_partname(f'{directory}/merged%d{extension}')
    new_part = Part(
        partname, source_part.content_type, source_part.blob, package=package)
    return target_doc.part.relate_to(new_part, rel.reltype)


def _remap_relationships(element, source_doc, target_doc) -> None:
    """Rewrite r:embed/r:id/r:link IDs in copied XML to target relationships."""
    cache: Dict[str, str] = {}
    for node in element.iter():
        for attr, value in list(node.attrib.items()):
            if attr not in _REL_ATTRS or not value:
                continue
            if value in cache:
                node.set(attr, cache[value])
                continue
            rel = source_doc.part.rels.get(value)
            if rel is None:
                continue
            new_rid = _copy_relationship(rel, target_doc)
            if new_rid is not None:
                cache[value] = new_rid
                node.set(attr, new_rid)


# ---------------------------------------------------------------------------
# Styles and numbering
# ---------------------------------------------------------------------------

def _remap_num_ids(element, num_map: Dict[str, str]) -> None:
    if not num_map:
        return
    for num_id in element.iter(qn('w:numId')):
        value = num_id.get(qn('w:val'))
        if value in num_map:
            num_id.set(qn('w:val'), num_map[value])


def _source_missing_styles(source_doc, target_doc) -> list:
    target_ids = {
        style.get(W + 'styleId')
        for style in target_doc.styles.element.findall(W + 'style')
    }
    missing = []
    for style in source_doc.styles.element.findall(W + 'style'):
        style_id = style.get(W + 'styleId')
        if style_id and style_id not in target_ids:
            missing.append(style)
    return missing


def _copy_numbering(source_doc, target_doc,
                    missing_styles: list) -> Dict[str, str]:
    """Import only the numbering definitions used by copied content/styles."""
    src_part = _related_part(source_doc, RT.NUMBERING)
    if src_part is None:
        return {}

    src_root = _part_element(src_part)
    used_num_ids = set()
    for num_id in source_doc.element.body.iter(qn('w:numId')):
        value = num_id.get(qn('w:val'))
        if value:
            used_num_ids.add(value)
    for style in missing_styles:
        for num_id in style.iter(qn('w:numId')):
            value = num_id.get(qn('w:val'))
            if value:
                used_num_ids.add(value)
    if not used_num_ids:
        return {}

    src_nums = {}
    for num in src_root.findall(W + 'num'):
        num_id = num.get(W + 'numId')
        if num_id in used_num_ids:
            src_nums[num_id] = num
    if not src_nums:
        return {}

    needed_abstract_ids = set()
    for num in src_nums.values():
        abstract = num.find(W + 'abstractNumId')
        if abstract is not None and abstract.get(W + 'val'):
            needed_abstract_ids.add(abstract.get(W + 'val'))

    src_abstracts = {}
    for abstract in src_root.findall(W + 'abstractNum'):
        abstract_id = abstract.get(W + 'abstractNumId')
        if abstract_id in needed_abstract_ids:
            src_abstracts[abstract_id] = abstract

    target_root = target_doc.part.numbering_part.element

    used_abstract_ids = set()
    used_ids = set()
    for abstract in target_root.findall(W + 'abstractNum'):
        val = abstract.get(W + 'abstractNumId')
        if val:
            try:
                used_abstract_ids.add(int(val))
            except ValueError:
                pass
    for num in target_root.findall(W + 'num'):
        val = num.get(W + 'numId')
        if val:
            try:
                used_ids.add(int(val))
            except ValueError:
                pass

    def next_id(used: set) -> int:
        candidate = 0
        while candidate in used:
            candidate += 1
        used.add(candidate)
        return candidate

    abstract_map: Dict[str, str] = {}
    for old_id, abstract in src_abstracts.items():
        new_id = next_id(used_abstract_ids)
        cloned = copy.deepcopy(abstract)
        cloned.set(W + 'abstractNumId', str(new_id))
        abstract_map[old_id] = str(new_id)
        # abstractNum elements must precede num elements.
        insert_before = None
        for child in target_root:
            if child.tag in (W + 'num', W + 'numIdMacAtCleanup'):
                insert_before = child
                break
        if insert_before is not None:
            insert_before.addprevious(cloned)
        else:
            target_root.append(cloned)

    num_map: Dict[str, str] = {}
    for old_id, num in src_nums.items():
        new_id = next_id(used_ids)
        cloned = copy.deepcopy(num)
        cloned.set(W + 'numId', str(new_id))
        abstract_ref = cloned.find(W + 'abstractNumId')
        if abstract_ref is not None:
            old_abstract = abstract_ref.get(W + 'val')
            if old_abstract in abstract_map:
                abstract_ref.set(W + 'val', abstract_map[old_abstract])
        num_map[old_id] = str(new_id)
        cleanup = target_root.find(W + 'numIdMacAtCleanup')
        if cleanup is not None:
            cleanup.addprevious(cloned)
        else:
            target_root.append(cloned)

    return num_map


def _merge_styles(source_doc, target_doc, missing_styles: list,
                  num_map: Dict[str, str]) -> None:
    target_root = target_doc.styles.element
    for style in missing_styles:
        cloned = copy.deepcopy(style)
        _remap_num_ids(cloned, num_map)
        # A style can point at another style that was also missing; it has now
        # been appended (or existed already), so the reference stays valid.
        target_root.append(cloned)


# ---------------------------------------------------------------------------
# Footnotes / endnotes
# ---------------------------------------------------------------------------

def _ensure_notes_part(target_doc, kind: str):
    spec = NOTE_KINDS[kind]
    part = _related_part(target_doc, spec['rel_type'])
    if part is not None:
        return part
    root = _create_minimal_notes_xml_root(kind)
    part = XmlPart(
        PackURI('/' + spec['part']), spec['content_type'], root,
        target_doc.part.package)
    target_doc.part.relate_to(part, spec['rel_type'])
    return part


def _merge_notes_for_source(source_doc, target_doc, kind: str,
                            state: Dict[str, Any]) -> Dict[str, str]:
    """Copy note definitions from source into target; return old->new id map."""
    spec = NOTE_KINDS[kind]
    src_part = _related_part(source_doc, spec['rel_type'])
    if src_part is None:
        return {}
    try:
        src_root = _part_element(src_part)
    except Exception:
        return {}

    src_notes = []
    for note in src_root.findall(W + spec['note_tag']):
        if _is_separator_note(note):
            continue
        if note.get(W + 'id') is None:
            continue
        src_notes.append(note)
    if not src_notes:
        return {}

    tgt_part = _ensure_notes_part(target_doc, kind)
    tgt_is_xmlpart = isinstance(tgt_part, XmlPart)
    if tgt_is_xmlpart:
        tgt_root = tgt_part.element
    else:
        tgt_root = etree.fromstring(tgt_part.blob)

    used = set()
    for note in tgt_root.findall(W + spec['note_tag']):
        try:
            used.add(int(note.get(W + 'id')))
        except (TypeError, ValueError):
            pass

    candidate = state.setdefault('note_next', {}).get(kind, 2)
    id_map: Dict[str, str] = {}
    for note in src_notes:
        while candidate in used or candidate in RESERVED_FOOTNOTE_IDS:
            candidate += 1
        new_id = candidate
        candidate += 1
        used.add(new_id)
        old_id = note.get(W + 'id')
        id_map[old_id] = str(new_id)
        cloned = copy.deepcopy(note)
        cloned.set(W + 'id', str(new_id))
        tgt_root.append(cloned)
    state.setdefault('note_next', {})[kind] = candidate

    _ensure_note_styles_root(target_doc.styles.element, kind)
    if not tgt_is_xmlpart:
        tgt_part._blob = etree.tostring(
            tgt_root, xml_declaration=True, encoding='UTF-8', standalone=True)
    return id_map


def _remap_note_refs(element, kind: str, id_map: Dict[str, str]) -> None:
    if not id_map:
        return
    spec = NOTE_KINDS[kind]
    for ref in element.iter(W + spec['ref_tag']):
        old_id = ref.get(W + 'id')
        if old_id in id_map:
            ref.set(W + 'id', id_map[old_id])


# ---------------------------------------------------------------------------
# Bookmarks
# ---------------------------------------------------------------------------

def _initial_bookmark_seq(doc) -> int:
    max_id = 0
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        for el in doc.element.body.iter(qn(f'w:{tag}')):
            try:
                max_id = max(max_id, int(el.get(qn('w:id')) or 0))
            except ValueError:
                pass
    return max_id


def _remap_bookmarks(element, state: Dict[str, Any],
                     source_map: Dict[str, str]) -> None:
    for tag in ('bookmarkStart', 'bookmarkEnd'):
        for el in element.iter(qn(f'w:{tag}')):
            old_id = el.get(qn('w:id'))
            if old_id is None:
                continue
            if old_id not in source_map:
                state['bookmark_seq'] += 1
                source_map[old_id] = str(state['bookmark_seq'])
            el.set(qn('w:id'), source_map[old_id])


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def merge_documents_ooxml(target_filename: str,
                          source_filenames: List[str],
                          add_page_breaks: bool = True) -> str:
    """Create ``target_filename`` from ``source_filenames`` preserving XML.

    All source documents are opened before the target is saved, so the target
    may safely be one of the source paths.
    """
    if not source_filenames:
        return "Cannot merge documents: no source files provided"

    source_docs = []
    for filename in source_filenames:
        try:
            source_docs.append(Document(filename))
        except Exception as e:
            return f"Failed to open source document {filename}: {str(e)}"

    try:
        target_doc = source_docs[0]
        state: Dict[str, Any] = {
            'bookmark_seq': _initial_bookmark_seq(target_doc),
            'note_next': {},
        }

        for source_doc in source_docs[1:]:
            if add_page_breaks:
                target_doc.add_page_break()

            missing_styles = _source_missing_styles(source_doc, target_doc)
            num_map = _copy_numbering(source_doc, target_doc, missing_styles)
            _merge_styles(source_doc, target_doc, missing_styles, num_map)

            footnote_map = _merge_notes_for_source(
                source_doc, target_doc, 'footnote', state)
            endnote_map = _merge_notes_for_source(
                source_doc, target_doc, 'endnote', state)

            bookmark_map: Dict[str, str] = {}
            source_body = source_doc.element.body
            for child in list(source_body):
                if child.tag == W + 'sectPr':
                    continue
                cloned = copy.deepcopy(child)
                _remap_num_ids(cloned, num_map)
                _remap_relationships(cloned, source_doc, target_doc)
                _remap_note_refs(cloned, 'footnote', footnote_map)
                _remap_note_refs(cloned, 'endnote', endnote_map)
                _remap_bookmarks(cloned, state, bookmark_map)
                _append_body_element(target_doc, cloned)

        target_doc.save(target_filename)
        return (
            f"Successfully merged {len(source_filenames)} documents into "
            f"{target_filename}"
        )
    except Exception as e:
        return f"Failed to merge documents: {str(e)}"
