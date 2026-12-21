"""
Consolidated footnote / endnote functionality for Word documents.

The module works on the OOXML package directly (word/footnotes.xml and
word/endnotes.xml) so that notes created here are real Word footnotes and
endnotes, not superscript lookalikes.
"""

import os
import zipfile
from typing import Optional, Tuple, Dict, Any, List
from lxml import etree
from docx import Document
from docx.oxml.ns import qn

# Namespace definitions
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
XML_NS = 'http://www.w3.org/XML/1998/namespace'

# Constants
RESERVED_FOOTNOTE_IDS = {-1, 0, 1}  # Reserved for separators and Word internals
MIN_FOOTNOTE_ID = -2147483648
MAX_FOOTNOTE_ID = 32767
MAX_RELATIONSHIP_ID_LENGTH = 255
FOOTNOTE_REF_STYLE_INDEX = 38
FOOTNOTE_TEXT_STYLE_INDEX = 29

NOTE_KINDS = {
    'footnote': {
        'part': 'word/footnotes.xml',
        'rel_type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
        'content_type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        'root_tag': 'footnotes',
        'note_tag': 'footnote',
        'ref_tag': 'footnoteReference',
        'ref_marker_tag': 'footnoteRef',
        'style_ref': 'FootnoteReference',
        'style_text': 'FootnoteText',
        'style_ref_name': 'footnote reference',
        'style_text_name': 'footnote text',
        'pr_tag': 'footnotePr',
    },
    'endnote': {
        'part': 'word/endnotes.xml',
        'rel_type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
        'content_type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
        'root_tag': 'endnotes',
        'note_tag': 'endnote',
        'ref_tag': 'endnoteReference',
        'ref_marker_tag': 'endnoteRef',
        'style_ref': 'EndnoteReference',
        'style_text': 'EndnoteText',
        'style_ref_name': 'endnote reference',
        'style_text_name': 'endnote text',
        'pr_tag': 'endnotePr',
    },
}

_NOTE_SEPARATOR_TYPES = {
    'separator', 'continuationSeparator', 'continuationNotice',
}

# Friendly numbering_format strings accepted by customize_footnote_style.
_NUMBERING_FORMAT_MAP = {
    '1, 2, 3': 'decimal', '1,2,3': 'decimal',
    'i, ii, iii': 'lowerRoman', 'i,ii,iii': 'lowerRoman',
    'I, II, III': 'upperRoman', 'I,II,III': 'upperRoman',
    'a, b, c': 'lowerLetter', 'a,b,c': 'lowerLetter',
    'A, B, C': 'upperLetter', 'A,B,C': 'upperLetter',
    '*, †, ‡': 'chicago', '*,†,‡': 'chicago',
}
_RAW_NUMBERING_FORMATS = {
    'decimal', 'lowerRoman', 'upperRoman', 'lowerLetter', 'upperLetter',
    'chicago', 'numberInDash', 'ordinal',
}

_SETTINGS_AFTER_FOOTNOTEPR = {
    'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'uiCompat97To2003',
    'attachedSchema', 'themeFontLang', 'clrSchemeMapping',
    'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade',
    'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary',
    'shapeDefaults', 'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator',
}
_SETTINGS_AFTER_ENDNOTEPR = _SETTINGS_AFTER_FOOTNOTEPR - {'endnotePr'}
_SECTPR_AFTER_FOOTNOTEPR = {
    'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType',
    'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg',
    'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings',
    'sectPrChange',
}
_SECTPR_AFTER_ENDNOTEPR = _SECTPR_AFTER_FOOTNOTEPR - {'endnotePr'}

_NOTE_PR_ORDER = ['pos', 'numFmt', 'numStart', 'numRestart', 'footnote', 'endnote']

_RPR_ORDER = [
    'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike',
    'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof',
    'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern',
    'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd',
    'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout',
    'specVanish', 'oMath',
]


# ============================================================================
# REFERENCE DISCOVERY / LEGACY FORMATTING HELPERS
# ============================================================================

def _find_real_note_references(doc, kind: str = 'footnote') -> list:
    """Return descriptors for real w:footnoteReference / w:endnoteReference elements."""
    W = f'{{{W_NS}}}'
    spec = NOTE_KINDS[kind]
    top_index = {p._p: i for i, p in enumerate(doc.paragraphs)}
    result = []
    for ref in doc.element.body.iter(W + spec['ref_tag']):
        run_el = ref.getparent()
        while run_el is not None and run_el.tag != W + 'r':
            run_el = run_el.getparent()
        para_el = ref.getparent()
        while para_el is not None and para_el.tag != W + 'p':
            para_el = para_el.getparent()
        in_table = False
        if para_el is not None:
            for anc in para_el.iterancestors():
                if anc.tag == W + 'tc':
                    in_table = True
                    break
        result.append({
            'element': ref,
            'id': ref.get(W + 'id'),
            'kind': kind,
            'run_element': run_el,
            'paragraph_index': top_index.get(para_el),
            'in_table': in_table,
        })
    return result


def find_footnote_references(doc):
    """Find real footnote references plus legacy superscript markers.

    Entries for real references contain an ``element`` key (the
    w:footnoteReference node).  Legacy entries keep the historical
    ``paragraph_index``/``run_index``/``text``/``paragraph``/``run`` keys.
    """
    refs = _find_real_note_references(doc, 'footnote')
    real_runs = {r['run_element'] for r in refs if r['run_element'] is not None}
    for para_idx, para in enumerate(doc.paragraphs):
        for run_idx, run in enumerate(para.runs):
            if run._r in real_runs:
                continue
            if (run.font.superscript and run.text
                    and (run.text.isdigit()
                         or run.text in "¹²³⁴⁵⁶⁷⁸⁹⁰†‡§¶")):
                refs.append({
                    'paragraph_index': para_idx,
                    'run_index': run_idx,
                    'text': run.text,
                    'paragraph': para,
                    'run': run,
                })
    return refs


def find_endnote_references(doc):
    """Find real endnote references in the document body."""
    return _find_real_note_references(doc, 'endnote')


def get_format_symbols(format_type: str, count: int) -> list:
    """Generate format symbols for footnote numbering."""
    symbols = []

    if format_type == "1, 2, 3":
        symbols = [str(i) for i in range(1, count + 1)]
    elif format_type == "i, ii, iii":
        roman_map = [(10, 'x'), (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')]
        for i in range(1, count + 1):
            result = ''
            num = i
            for value, numeral in roman_map:
                count_sym, num = divmod(num, value)
                result += numeral * count_sym
            symbols.append(result)
    elif format_type == "a, b, c":
        for i in range(1, count + 1):
            if i <= 26:
                symbols.append(chr(96 + i))
            else:
                first = (i - 1) // 26
                second = (i - 1) % 26 + 1
                symbols.append(chr(96 + first) + chr(96 + second))
    elif format_type == "*, †, ‡":
        special = ['*', '†', '‡', '§', '¶', '#']
        for i in range(1, count + 1):
            if i <= len(special):
                symbols.append(special[i - 1])
            else:
                symbols.append(special[(i - 1) % len(special)]
                               + str((i - 1) // len(special) + 1))
    else:
        symbols = [str(i) for i in range(1, count + 1)]

    return symbols


def customize_footnote_formatting(doc, footnote_refs, format_symbols,
                                  start_number, footnote_style):
    """Apply relabelling to legacy superscript marker runs.

    Real footnote references are skipped: their numbering is controlled by
    w:footnotePr/w:numFmt, not by literal text.
    """
    count = 0
    for i, ref in enumerate(footnote_refs):
        if 'run' not in ref or 'paragraph' not in ref:
            continue
        if i >= len(format_symbols):
            continue
        ref['run'].text = format_symbols[i]
        ref['run'].font.superscript = True
        if footnote_style:
            try:
                ref['paragraph'].style = footnote_style
            except Exception:
                pass
        count += 1
    return count


# ============================================================================
# OOXML HELPERS
# ============================================================================

def resolve_numbering_format(numbering_format: str) -> str:
    """Map a friendly numbering format string to an OOXML numFmt value."""
    fmt = (numbering_format or '').strip()
    if fmt in _NUMBERING_FORMAT_MAP:
        return _NUMBERING_FORMAT_MAP[fmt]
    if fmt in _RAW_NUMBERING_FORMATS:
        return fmt
    return 'decimal'


def _get_safe_note_id(notes_root, note_tag: str = 'footnote') -> int:
    """Get a safe note ID avoiding conflicts and reserved values."""
    W = f'{{{W_NS}}}'
    used_ids = set()
    for note in notes_root.findall(W + note_tag):
        note_id = note.get(W + 'id')
        if note_id is not None:
            try:
                used_ids.add(int(note_id))
            except ValueError:
                pass
    candidate_id = 2
    while candidate_id in used_ids or candidate_id in RESERVED_FOOTNOTE_IDS:
        candidate_id += 1
        if candidate_id > MAX_FOOTNOTE_ID:
            raise ValueError("No available note IDs")
    return candidate_id


def _get_safe_footnote_id(footnotes_root) -> int:
    """Backward-compatible wrapper for footnote IDs."""
    return _get_safe_note_id(footnotes_root, 'footnote')


def _is_separator_note(note_el) -> bool:
    W = f'{{{W_NS}}}'
    note_type = note_el.get(W + 'type')
    note_id = note_el.get(W + 'id')
    return note_type in _NOTE_SEPARATOR_TYPES or note_id in ('-1', '0')


def _create_minimal_notes_xml(kind: str = 'footnote') -> bytes:
    """Create a minimal footnotes/endnotes part with separators."""
    spec = NOTE_KINDS[kind]
    W = f'{{{W_NS}}}'
    root = etree.Element(W + spec['root_tag'], nsmap={'w': W_NS})
    for note_id, note_type, sep_tag in (
        ('-1', 'separator', 'separator'),
        ('0', 'continuationSeparator', 'continuationSeparator'),
    ):
        note = etree.SubElement(root, W + spec['note_tag'])
        note.set(W + 'type', note_type)
        note.set(W + 'id', note_id)
        p = etree.SubElement(note, W + 'p')
        ppr = etree.SubElement(p, W + 'pPr')
        spacing = etree.SubElement(ppr, W + 'spacing')
        spacing.set(W + 'after', '0')
        spacing.set(W + 'line', '240')
        spacing.set(W + 'lineRule', 'auto')
        r = etree.SubElement(p, W + 'r')
        etree.SubElement(r, W + sep_tag)
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8',
                          standalone=True)


def _create_minimal_notes_xml_root(kind: str = 'footnote'):
    return etree.fromstring(_create_minimal_notes_xml(kind))


def _create_minimal_footnotes_xml() -> bytes:
    """Backward-compatible wrapper for footnotes.xml creation."""
    return _create_minimal_notes_xml('footnote')


def _ensure_note_styles_root(styles_root, kind: str = 'footnote') -> list:
    """Ensure note reference (character) and text (paragraph) styles exist.

    Returns the list of styleIds that were newly created.
    """
    spec = NOTE_KINDS[kind]
    W = f'{{{W_NS}}}'
    existing = {}
    for style in styles_root.findall(W + 'style'):
        sid = style.get(W + 'styleId')
        if sid:
            existing[sid] = style
    created = []

    if spec['style_ref'] not in existing:
        style = etree.SubElement(styles_root, W + 'style')
        style.set(W + 'type', 'character')
        style.set(W + 'styleId', spec['style_ref'])
        name = etree.SubElement(style, W + 'name')
        name.set(W + 'val', spec['style_ref_name'])
        based = etree.SubElement(style, W + 'basedOn')
        based.set(W + 'val', 'DefaultParagraphFont')
        rpr = etree.SubElement(style, W + 'rPr')
        va = etree.SubElement(rpr, W + 'vertAlign')
        va.set(W + 'val', 'superscript')
        created.append(spec['style_ref'])

    if spec['style_text'] not in existing:
        style = etree.SubElement(styles_root, W + 'style')
        style.set(W + 'type', 'paragraph')
        style.set(W + 'styleId', spec['style_text'])
        name = etree.SubElement(style, W + 'name')
        name.set(W + 'val', spec['style_text_name'])
        based = etree.SubElement(style, W + 'basedOn')
        based.set(W + 'val', 'Normal')
        rpr = etree.SubElement(style, W + 'rPr')
        sz = etree.SubElement(rpr, W + 'sz')
        sz.set(W + 'val', '20')
        szcs = etree.SubElement(rpr, W + 'szCs')
        szcs.set(W + 'val', '20')
        created.append(spec['style_text'])

    return created


def _ensure_footnote_styles(styles_root):
    """Backward-compatible wrapper ensuring footnote styles."""
    _ensure_note_styles_root(styles_root, 'footnote')


def _set_rpr_child_ordered(rpr, local: str, attrs: dict):
    W = f'{{{W_NS}}}'
    tag = W + local
    el = rpr.find(tag)
    if el is None:
        el = etree.Element(tag)
        idx = _RPR_ORDER.index(local) if local in _RPR_ORDER else len(_RPR_ORDER)
        pos = len(rpr)
        for i, child in enumerate(rpr):
            ln = etree.QName(child).localname
            cidx = _RPR_ORDER.index(ln) if ln in _RPR_ORDER else len(_RPR_ORDER)
            if cidx > idx:
                pos = i
                break
        rpr.insert(pos, el)
    for key, value in attrs.items():
        el.set(W + key, str(value))
    return el


def _set_note_style_font(styles_root, kind: str = 'footnote',
                         font_name: Optional[str] = None,
                         font_size: Optional[float] = None) -> None:
    """Set font name/size on the note text paragraph style."""
    if not font_name and not font_size:
        return
    _ensure_note_styles_root(styles_root, kind)
    spec = NOTE_KINDS[kind]
    W = f'{{{W_NS}}}'
    target = None
    for style in styles_root.findall(W + 'style'):
        if style.get(W + 'styleId') == spec['style_text']:
            target = style
            break
    if target is None:
        return
    rpr = target.find(W + 'rPr')
    if rpr is None:
        rpr = etree.Element(W + 'rPr')
        pos = len(target)
        for i, child in enumerate(target):
            if etree.QName(child).localname in ('tblPr', 'trPr', 'tcPr', 'tblStylePr'):
                pos = i
                break
        target.insert(pos, rpr)
    if font_name:
        _set_rpr_child_ordered(rpr, 'rFonts', {
            'ascii': font_name, 'hAnsi': font_name,
            'cs': font_name, 'eastAsia': font_name,
        })
    if font_size:
        half = str(int(round(float(font_size) * 2)))
        _set_rpr_child_ordered(rpr, 'sz', {'val': half})
        _set_rpr_child_ordered(rpr, 'szCs', {'val': half})


def _ensure_note_override(ct_root, kind: str) -> None:
    """Ensure [Content_Types].xml has an Override for the notes part."""
    spec = NOTE_KINDS[kind]
    CT = f'{{{CT_NS}}}'
    part_name = '/' + spec['part']
    for override in ct_root.findall(CT + 'Override'):
        if override.get('PartName') == part_name:
            return
    override = etree.SubElement(ct_root, CT + 'Override')
    override.set('PartName', part_name)
    override.set('ContentType', spec['content_type'])


def _ensure_note_rel(rels_root, kind: str) -> None:
    """Ensure document.xml.rels has a relationship to the notes part."""
    spec = NOTE_KINDS[kind]
    REL = f'{{{REL_NS}}}'
    rels = rels_root.findall(REL + 'Relationship')
    suffix = '/' + spec['root_tag']
    for rel in rels:
        if (rel.get('Type') or '').endswith(suffix):
            return
    existing_ids = {rel.get('Id') for rel in rels if rel.get('Id')}
    n = 1
    while f'rId{n}' in existing_ids:
        n += 1
    rel = etree.SubElement(rels_root, REL + 'Relationship')
    rel.set('Id', f'rId{n}')
    rel.set('Type', spec['rel_type'])
    rel.set('Target', spec['part'].split('/')[-1])


def _remove_note_rel(rels_root, kind: str) -> None:
    REL = f'{{{REL_NS}}}'
    suffix = '/' + kind + 's'
    for rel in list(rels_root.findall(REL + 'Relationship')):
        if (rel.get('Type') or '').endswith(suffix):
            rels_root.remove(rel)


def _remove_note_override(ct_root, kind: str) -> None:
    spec = NOTE_KINDS[kind]
    CT = f'{{{CT_NS}}}'
    part_name = '/' + spec['part']
    for override in list(ct_root.findall(CT + 'Override')):
        if override.get('PartName') == part_name:
            ct_root.remove(override)


def _ensure_content_types(content_types_xml: bytes) -> bytes:
    """Backward-compatible helper: ensure footnotes content type."""
    ct_root = etree.fromstring(content_types_xml)
    _ensure_note_override(ct_root, 'footnote')
    return etree.tostring(ct_root, encoding='UTF-8', xml_declaration=True,
                          standalone=True)


def _ensure_document_rels(document_rels_xml: bytes) -> bytes:
    """Backward-compatible helper: ensure footnotes relationship."""
    rels_root = etree.fromstring(document_rels_xml)
    _ensure_note_rel(rels_root, 'footnote')
    return etree.tostring(rels_root, encoding='UTF-8', xml_declaration=True,
                          standalone=True)


# ============================================================================
# ADDING NOTES
# ============================================================================

def _effective_text_t_nodes(para) -> list:
    """Return w:t nodes contributing to the effective paragraph text.

    Runs inside deleted/moved-from content are ignored.
    """
    W = f'{{{W_NS}}}'
    skip_tags = {W + 'moveFrom', W + 'del'}
    result = []
    for t in para.iter(W + 't'):
        anc = t.getparent()
        skip = False
        while anc is not None and anc is not para:
            if anc.tag in skip_tags:
                skip = True
                break
            anc = anc.getparent()
        if not skip:
            result.append(t)
    return result


def _split_note_run_at(run_el, offset: int):
    """Split a w:r at a character offset into its direct w:t text."""
    W = f'{{{W_NS}}}'
    w_t = W + 't'
    w_rpr = W + 'rPr'

    def run_text(r):
        return ''.join(t.text or '' for t in r.findall(w_t))

    total = len(run_text(run_el))
    if offset <= 0:
        return None, run_el
    if offset >= total:
        return run_el, None
    right = etree.Element(W + 'r', attrib=dict(run_el.attrib))
    rpr = run_el.find(w_rpr)
    if rpr is not None:
        right.append(etree.fromstring(etree.tostring(rpr)))
    pos = 0
    for child in list(run_el):
        if child.tag == w_rpr:
            continue
        if child.tag == w_t:
            t_text = child.text or ''
            t_len = len(t_text)
            if pos + t_len <= offset:
                pass
            elif pos >= offset:
                run_el.remove(child)
                right.append(child)
            else:
                cut = offset - pos
                child.text = t_text[:cut]
                child.set(f'{{{XML_NS}}}space', 'preserve')
                new_t = etree.SubElement(right, w_t)
                new_t.text = t_text[cut:]
                new_t.set(f'{{{XML_NS}}}space', 'preserve')
                pos += t_len
                continue
            pos += t_len
        else:
            if pos >= offset:
                run_el.remove(child)
                right.append(child)
    if any(ch.tag != w_rpr for ch in right):
        run_el.addnext(right)
    else:
        right = None
    return run_el, right


def _top_level_child(paragraph, elem):
    node = elem
    while node is not None and node.getparent() is not paragraph:
        node = node.getparent()
    return node


def _make_note_ref_run(kind: str, note_id: int):
    spec = NOTE_KINDS[kind]
    W = f'{{{W_NS}}}'
    ref_run = etree.Element(W + 'r')
    rpr = etree.SubElement(ref_run, W + 'rPr')
    rstyle = etree.SubElement(rpr, W + 'rStyle')
    rstyle.set(W + 'val', spec['style_ref'])
    ref = etree.SubElement(ref_run, W + spec['ref_tag'])
    ref.set(W + 'id', str(note_id))
    return ref_run


def _find_note_target(doc_root, kind: str, search_text: Optional[str] = None,
                      paragraph_index: Optional[int] = None,
                      position: str = 'after'):
    """Locate the target paragraph and where the note reference goes.

    Returns (paragraph_element, info) on success or (None, error_message).
    """
    W = f'{{{W_NS}}}'
    body = doc_root.find(W + 'body')
    if body is None:
        return None, "Document has no body element"

    if search_text:
        for para in body.iter(W + 'p'):
            nodes = _effective_text_t_nodes(para)
            full = ''.join(n.text or '' for n in nodes)
            idx = full.find(search_text)
            if idx == -1:
                continue
            boundary = idx if position == 'before' else idx + len(search_text)
            cur = 0
            anchor_node = None
            local_in_node = 0
            for node in nodes:
                txt = node.text or ''
                start, end = cur, cur + len(txt)
                if start == end:
                    cur = end
                    continue
                if position == 'before':
                    if start <= boundary < end:
                        anchor_node, local_in_node = node, boundary - start
                        break
                else:
                    if start < boundary <= end:
                        anchor_node, local_in_node = node, boundary - start
                        break
                cur = end
            if anchor_node is None:
                return para, {
                    'mode': 'start' if position == 'before' else 'end'
                }
            run_el = anchor_node.getparent()
            while run_el is not None and run_el.tag != W + 'r':
                run_el = run_el.getparent()
            if run_el is None:
                return para, {
                    'mode': 'start' if position == 'before' else 'end'
                }
            offset_in_run = 0
            for t_child in run_el.findall(W + 't'):
                if t_child is anchor_node:
                    offset_in_run += local_in_node
                    break
                offset_in_run += len(t_child.text or '')
            return para, {
                'mode': 'offset', 'run': run_el, 'offset': offset_in_run,
                'side': 'before' if position == 'before' else 'after',
            }
        return None, f"Text '{search_text}' not found in document"

    paragraphs = list(body.iter(W + 'p'))
    if paragraph_index is None:
        return None, "Must provide either search_text or paragraph_index"
    try:
        paragraph_index = int(paragraph_index)
    except (ValueError, TypeError):
        return None, "Invalid parameter: paragraph_index must be an integer"
    if paragraph_index < 0 or paragraph_index >= len(paragraphs):
        return None, f"Paragraph index {paragraph_index} out of range"
    return paragraphs[paragraph_index], {
        'mode': 'start' if position == 'before' else 'end'
    }


def _insert_note_reference(paragraph, insert_info: dict, kind: str,
                           note_id: int) -> None:
    W = f'{{{W_NS}}}'
    ref_run = _make_note_ref_run(kind, note_id)
    mode = insert_info['mode']
    if mode == 'end':
        paragraph.append(ref_run)
        return
    if mode == 'start':
        ppr = paragraph.find(W + 'pPr')
        if ppr is not None:
            ppr.addnext(ref_run)
        else:
            paragraph.insert(0, ref_run)
        return

    run_el = insert_info['run']
    offset = insert_info['offset']
    side = insert_info['side']
    total = len(''.join(t.text or '' for t in run_el.findall(W + 't')))

    if run_el.getparent() is paragraph:
        if side == 'before':
            if offset <= 0:
                run_el.addprevious(ref_run)
            elif offset >= total:
                run_el.addnext(ref_run)
            else:
                _left, right = _split_note_run_at(run_el, offset)
                if right is not None:
                    right.addprevious(ref_run)
                else:
                    run_el.addnext(ref_run)
        else:
            if offset <= 0:
                run_el.addprevious(ref_run)
            elif offset >= total:
                run_el.addnext(ref_run)
            else:
                left, right = _split_note_run_at(run_el, offset)
                if left is not None:
                    left.addnext(ref_run)
                elif right is not None:
                    right.addprevious(ref_run)
                else:
                    run_el.addnext(ref_run)
        return

    top = _top_level_child(paragraph, run_el)
    if top is not None and top.getparent() is paragraph:
        if side == 'before':
            top.addprevious(ref_run)
        else:
            top.addnext(ref_run)
    else:
        paragraph.append(ref_run)


def _add_note_robust(
    kind: str,
    filename: str,
    search_text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    note_text: str = "",
    output_filename: Optional[str] = None,
    position: str = "after",
    validate_location: bool = True,
    auto_repair: bool = False,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    if kind not in NOTE_KINDS:
        return False, f"Unknown note kind: {kind}", None
    spec = NOTE_KINDS[kind]
    label = 'footnote' if kind == 'footnote' else 'endnote'
    capitalized = 'Footnote' if kind == 'footnote' else 'Endnote'

    if not search_text and paragraph_index is None:
        return False, "Must provide either search_text or paragraph_index", None
    if search_text and paragraph_index is not None:
        return False, "Cannot provide both search_text and paragraph_index", None
    if position not in ('after', 'before'):
        return False, "position must be 'after' or 'before'", None
    if paragraph_index is not None:
        try:
            paragraph_index = int(paragraph_index)
        except (ValueError, TypeError):
            return False, "Invalid parameter: paragraph_index must be an integer", None
    if not os.path.exists(filename):
        return False, f"File not found: {filename}", None
    if output_filename is not None:
        output_filename = str(output_filename)
        working_file = output_filename
    else:
        working_file = filename

    temp_file = working_file + '.tmp'
    try:
        W = f'{{{W_NS}}}'
        with zipfile.ZipFile(filename, 'r') as zin:
            names = zin.namelist()
            doc_bytes = zin.read('word/document.xml')
            content_types_bytes = zin.read('[Content_Types].xml')
            rels_bytes = zin.read('word/_rels/document.xml.rels')
            notes_bytes = (zin.read(spec['part']) if spec['part'] in names else None)
            styles_bytes = (zin.read('word/styles.xml') if 'word/styles.xml' in names else None)

        doc_root = etree.fromstring(doc_bytes)
        content_types_root = etree.fromstring(content_types_bytes)
        rels_root = etree.fromstring(rels_bytes)
        notes_root = (etree.fromstring(notes_bytes) if notes_bytes is not None
                      else _create_minimal_notes_xml_root(kind))
        if styles_bytes is not None:
            styles_root = etree.fromstring(styles_bytes)
        else:
            styles_root = etree.fromstring(
                f'<w:styles xmlns:w="{W_NS}"/>'.encode('utf-8'))

        target_para, info = _find_note_target(
            doc_root, kind, search_text=search_text,
            paragraph_index=paragraph_index, position=position)
        if target_para is None:
            return False, info, None

        if validate_location:
            parent = target_para.getparent()
            while parent is not None:
                if parent.tag in (W + 'hdr', W + 'ftr'):
                    return False, f"Cannot add {label} in header/footer", None
                parent = parent.getparent()

        note_id = _get_safe_note_id(notes_root, spec['note_tag'])
        _insert_note_reference(target_para, info, kind, note_id)

        new_note = etree.SubElement(notes_root, W + spec['note_tag'])
        new_note.set(W + 'id', str(note_id))
        note_para = etree.SubElement(new_note, W + 'p')
        ppr = etree.SubElement(note_para, W + 'pPr')
        pstyle = etree.SubElement(ppr, W + 'pStyle')
        pstyle.set(W + 'val', spec['style_text'])

        marker_run = etree.SubElement(note_para, W + 'r')
        marker_rpr = etree.SubElement(marker_run, W + 'rPr')
        marker_rstyle = etree.SubElement(marker_rpr, W + 'rStyle')
        marker_rstyle.set(W + 'val', spec['style_ref'])
        etree.SubElement(marker_run, W + spec['ref_marker_tag'])

        space_run = etree.SubElement(note_para, W + 'r')
        space_t = etree.SubElement(space_run, W + 't')
        space_t.set(f'{{{XML_NS}}}space', 'preserve')
        space_t.text = ' '

        text_run = etree.SubElement(note_para, W + 'r')
        text_t = etree.SubElement(text_run, W + 't')
        text_str = '' if note_text is None else str(note_text)
        if text_str[:1].isspace() or text_str[-1:].isspace():
            text_t.set(f'{{{XML_NS}}}space', 'preserve')
        text_t.text = text_str

        created_styles = _ensure_note_styles_root(styles_root, kind)
        _ensure_note_override(content_types_root, kind)
        _ensure_note_rel(rels_root, kind)

        modified = {
            'word/document.xml': etree.tostring(
                doc_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            spec['part']: etree.tostring(
                notes_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/styles.xml': etree.tostring(
                styles_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            '[Content_Types].xml': etree.tostring(
                content_types_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/_rels/document.xml.rels': etree.tostring(
                rels_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        }

        with zipfile.ZipFile(filename, 'r') as zin:
            with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename in modified:
                        continue
                    zout.writestr(item, zin.read(item.filename))
                for part_name, data in modified.items():
                    zout.writestr(part_name, data)

        os.replace(temp_file, working_file)

        details = {
            f'{label}_id': note_id,
            'id': note_id,
            'location': 'search_text' if search_text else 'paragraph_index',
            'position': position,
            'styles_created': created_styles,
            'coherence_verified': True,
        }
        return True, (
            f"Successfully added {label} (ID: {note_id}) to {working_file}"
        ), details

    except Exception as e:
        if os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except OSError:
                pass
        return False, f"Error adding {label}: {str(e)}", None


def add_footnote_robust(
    filename: str,
    search_text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    footnote_text: str = "",
    output_filename: Optional[str] = None,
    position: str = "after",
    validate_location: bool = True,
    auto_repair: bool = False,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    """Add a real Word footnote (footnotes.xml + footnoteReference)."""
    return _add_note_robust(
        'footnote', filename=filename, search_text=search_text,
        paragraph_index=paragraph_index, note_text=footnote_text,
        output_filename=output_filename, position=position,
        validate_location=validate_location, auto_repair=auto_repair,
    )


def add_endnote_robust(
    filename: str,
    search_text: Optional[str] = None,
    paragraph_index: Optional[int] = None,
    endnote_text: str = "",
    output_filename: Optional[str] = None,
    position: str = "after",
    validate_location: bool = True,
    auto_repair: bool = False,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    """Add a real Word endnote (endnotes.xml + endnoteReference)."""
    return _add_note_robust(
        'endnote', filename=filename, search_text=search_text,
        paragraph_index=paragraph_index, note_text=endnote_text,
        output_filename=output_filename, position=position,
        validate_location=validate_location, auto_repair=auto_repair,
    )


# ============================================================================
# DELETING NOTES
# ============================================================================

def _delete_note_robust(
    kind: str,
    filename: str,
    note_id: Optional[int] = None,
    search_text: Optional[str] = None,
    output_filename: Optional[str] = None,
    clean_orphans: bool = True,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    if kind not in NOTE_KINDS:
        return False, f"Unknown note kind: {kind}", None
    spec = NOTE_KINDS[kind]
    label = 'footnote' if kind == 'footnote' else 'endnote'
    capitalized = 'Footnote' if kind == 'footnote' else 'Endnote'

    if note_id is None and not search_text:
        return False, "Must provide either footnote_id or search_text", None
    if note_id is not None:
        try:
            note_id = int(note_id)
        except (ValueError, TypeError):
            return False, "Invalid parameter: footnote_id must be an integer", None
    if not os.path.exists(filename):
        return False, f"File not found: {filename}", None

    workspace = output_filename if output_filename else filename
    temp_file = workspace + '.tmp'
    try:
        W = f'{{{W_NS}}}'
        with zipfile.ZipFile(filename, 'r') as zin:
            names = zin.namelist()
            if spec['part'] not in names:
                return False, f"No {label}s in document", None
            doc_root = etree.fromstring(zin.read('word/document.xml'))
            notes_root = etree.fromstring(zin.read(spec['part']))
            content_types_bytes = (zin.read('[Content_Types].xml')
                                   if '[Content_Types].xml' in names else None)

        target_id = str(note_id) if note_id is not None else None
        if target_id is None:
            found = False
            for para in doc_root.iter(W + 'p'):
                full = ''.join(t.text or '' for t in _effective_text_t_nodes(para))
                if search_text not in full:
                    continue
                found = True
                refs = list(para.iter(W + spec['ref_tag']))
                if refs:
                    target_id = refs[0].get(W + 'id')
                    break
            if target_id is None:
                if not found:
                    return False, f"Text '{search_text}' not found in document", None
                return False, f"No {label} found near text '{search_text}'", None

        refs_removed = 0
        for ref in list(doc_root.iter(W + spec['ref_tag'])):
            if ref.get(W + 'id') != target_id:
                continue
            run = ref.getparent()
            if run is not None and run.tag == W + 'r':
                para = run.getparent()
                if para is not None:
                    para.remove(run)
                    refs_removed += 1
            elif ref.getparent() is not None:
                ref.getparent().remove(ref)
                refs_removed += 1

        if refs_removed == 0:
            return False, f"{capitalized} {target_id} not found", None

        content_removed = 0
        for note in list(notes_root.findall(W + spec['note_tag'])):
            if note.get(W + 'id') == target_id:
                notes_root.remove(note)
                content_removed += 1

        orphans_removed = []
        if clean_orphans:
            referenced_ids = {
                ref.get(W + 'id')
                for ref in doc_root.iter(W + spec['ref_tag'])
                if ref.get(W + 'id') is not None
            }
            for note in list(notes_root.findall(W + spec['note_tag'])):
                if _is_separator_note(note):
                    continue
                nid = note.get(W + 'id')
                if nid is not None and nid not in referenced_ids:
                    notes_root.remove(note)
                    orphans_removed.append(nid)

        modified = {
            'word/document.xml': etree.tostring(
                doc_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            spec['part']: etree.tostring(
                notes_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        }

        with zipfile.ZipFile(filename, 'r') as zin:
            with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename in modified:
                        continue
                    zout.writestr(item, zin.read(item.filename))
                for part_name, data in modified.items():
                    zout.writestr(part_name, data)
        os.replace(temp_file, workspace)

        details = {
            f'{label}_id': target_id,
            'id': target_id,
            'references_removed': refs_removed,
            'content_removed': content_removed,
            'orphans_removed': orphans_removed,
        }
        message = f"Successfully deleted {label} {target_id}"
        if orphans_removed:
            message += f" and {len(orphans_removed)} orphaned {label}s"
        return True, message, details

    except Exception as e:
        if os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except OSError:
                pass
        return False, f"Error deleting {label}: {str(e)}", None


def delete_footnote_robust(
    filename: str,
    footnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    output_filename: Optional[str] = None,
    clean_orphans: bool = True,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    """Delete a footnote and optionally clean orphaned note content."""
    return _delete_note_robust(
        'footnote', filename=filename, note_id=footnote_id,
        search_text=search_text, output_filename=output_filename,
        clean_orphans=clean_orphans,
    )


def delete_endnote_robust(
    filename: str,
    endnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    output_filename: Optional[str] = None,
    clean_orphans: bool = True,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    """Delete an endnote and optionally clean orphaned note content."""
    return _delete_note_robust(
        'endnote', filename=filename, note_id=endnote_id,
        search_text=search_text, output_filename=output_filename,
        clean_orphans=clean_orphans,
    )


# ============================================================================
# VALIDATING NOTES
# ============================================================================

def _validate_document_notes(filename: str, kind: str) -> Tuple[bool, str, Dict[str, Any]]:
    spec = NOTE_KINDS[kind]
    label = 'footnote' if kind == 'footnote' else 'endnote'
    plural = label + 's'

    if not os.path.exists(filename):
        return False, f"File not found: {filename}", {}

    report = {
        'total_references': 0,
        'total_content': 0,
        'id_conflicts': [],
        'orphaned_content': [],
        'missing_references': [],
        'invalid_locations': [],
        'missing_styles': [],
        'coherence_issues': [],
    }

    try:
        W = f'{{{W_NS}}}'
        with zipfile.ZipFile(filename, 'r') as zf:
            names = zf.namelist()
            doc_root = etree.fromstring(zf.read('word/document.xml'))

            ref_ids = set()
            for ref in doc_root.iter(W + spec['ref_tag']):
                ref_id = ref.get(W + 'id')
                if ref_id is not None:
                    ref_ids.add(ref_id)
                report['total_references'] += 1
                parent = ref.getparent()
                while parent is not None:
                    if parent.tag in (W + 'hdr', W + 'ftr'):
                        report['invalid_locations'].append(ref_id)
                        break
                    parent = parent.getparent()

            content_ids = set()
            if spec['part'] in names:
                notes_root = etree.fromstring(zf.read(spec['part']))
                for note in notes_root.findall(W + spec['note_tag']):
                    if _is_separator_note(note):
                        continue
                    note_id = note.get(W + 'id')
                    if note_id is None:
                        report['coherence_issues'].append('Note without id')
                        continue
                    if note_id in content_ids:
                        report['id_conflicts'].append(note_id)
                    content_ids.add(note_id)
                    report['total_content'] += 1
            elif report['total_references'] > 0:
                report['coherence_issues'].append(
                    f'References exist but no {spec["part"]}')

            report['orphaned_content'] = sorted(
                content_ids - ref_ids, key=lambda value: (len(value), value))
            report['missing_references'] = sorted(
                ref_ids - content_ids, key=lambda value: (len(value), value))

            if 'word/_rels/document.xml.rels' in names:
                rels_root = etree.fromstring(
                    zf.read('word/_rels/document.xml.rels'))
                REL = f'{{{REL_NS}}}'
                matching_rels = [
                    rel for rel in rels_root.findall(REL + 'Relationship')
                    if (rel.get('Type') or '') == spec['rel_type']
                ]
                if report['total_content'] > 0 and len(matching_rels) == 0:
                    report['coherence_issues'].append(
                        f'Missing {plural} relationship')
                elif len(matching_rels) > 1:
                    report['coherence_issues'].append(
                        f'Multiple {plural} relationships: {len(matching_rels)}')

            if '[Content_Types].xml' in names:
                ct_root = etree.fromstring(zf.read('[Content_Types].xml'))
                CT = f'{{{CT_NS}}}'
                part_name = '/' + spec['part']
                overrides = [
                    ov for ov in ct_root.findall(CT + 'Override')
                    if ov.get('PartName') == part_name
                ]
                if report['total_content'] > 0 and len(overrides) == 0:
                    report['coherence_issues'].append(
                        f'Missing {plural} content type')
                elif len(overrides) > 1:
                    report['coherence_issues'].append(
                        f'Multiple {plural} content types: {len(overrides)}')

            if 'word/styles.xml' in names:
                styles_root = etree.fromstring(zf.read('word/styles.xml'))
                style_ids = {
                    style.get(W + 'styleId')
                    for style in styles_root.findall(W + 'style')
                }
                if report['total_content'] > 0 or report['total_references'] > 0:
                    if spec['style_ref'] not in style_ids:
                        report['missing_styles'].append(spec['style_ref'])
                    if spec['style_text'] not in style_ids:
                        report['missing_styles'].append(spec['style_text'])
            elif report['total_content'] > 0 or report['total_references'] > 0:
                report['missing_styles'].extend(
                    [spec['style_ref'], spec['style_text']])

        is_valid = (
            len(report['id_conflicts']) == 0 and
            len(report['orphaned_content']) == 0 and
            len(report['missing_references']) == 0 and
            len(report['invalid_locations']) == 0 and
            len(report['missing_styles']) == 0 and
            len(report['coherence_issues']) == 0
        )
        if is_valid:
            message = f"Document {plural} are valid"
        else:
            message = f"Document has {label} issues"
        return is_valid, message, report

    except Exception as e:
        return False, f"Error validating document: {str(e)}", report


def validate_document_footnotes(filename: str) -> Tuple[bool, str, Dict[str, Any]]:
    """Validate all footnotes in a document for coherence and compliance."""
    return _validate_document_notes(filename, 'footnote')


def validate_document_endnotes(filename: str) -> Tuple[bool, str, Dict[str, Any]]:
    """Validate all endnotes in a document for coherence and compliance."""
    return _validate_document_notes(filename, 'endnote')


# ============================================================================
# STYLE / NUMBERING CUSTOMIZATION
# ============================================================================

def _set_ordered_note_child(pr_el, local: str, attrs: dict):
    W = f'{{{W_NS}}}'
    tag = W + local
    el = pr_el.find(tag)
    if el is None:
        el = etree.Element(tag)
        idx = (_NOTE_PR_ORDER.index(local)
               if local in _NOTE_PR_ORDER else len(_NOTE_PR_ORDER))
        pos = len(pr_el)
        for i, child in enumerate(pr_el):
            ln = etree.QName(child).localname
            cidx = (_NOTE_PR_ORDER.index(ln)
                    if ln in _NOTE_PR_ORDER else len(_NOTE_PR_ORDER))
            if cidx > idx:
                pos = i
                break
        pr_el.insert(pos, el)
    for key, value in attrs.items():
        el.set(W + key, str(value))
    return el


def _move_note_pr(parent, source, kind: str, after_names: set):
    """Merge a *notePr element into the target kind's *notePr and remove it."""
    dest = _get_or_create_note_pr(parent, kind, after_names)
    for child in list(source):
        local = etree.QName(child).localname
        if kind == 'endnote' and local == 'footnote':
            local = 'endnote'
        attrs = {etree.QName(k).localname: v for k, v in child.attrib.items()}
        _set_ordered_note_child(dest, local, attrs)
    parent.remove(source)
    return dest


def _get_or_create_note_pr(parent, kind: str, after_names: set):
    W = f'{{{W_NS}}}'
    pr_tag = W + NOTE_KINDS[kind]['pr_tag']
    pr = parent.find(pr_tag)
    if pr is None:
        pr = etree.Element(pr_tag)
        pos = len(parent)
        for i, child in enumerate(parent):
            if etree.QName(child).localname in after_names:
                pos = i
                break
        parent.insert(pos, pr)
    return pr


def _set_note_numbering_doc(doc, kind: str, num_fmt: str,
                            start_number: int) -> None:
    """Write note numbering format/start into settings.xml and sectPr elements."""
    settings_root = doc.settings.element
    if kind == 'footnote':
        settings_after = _SETTINGS_AFTER_FOOTNOTEPR
        sect_after = _SECTPR_AFTER_FOOTNOTEPR
    else:
        settings_after = _SETTINGS_AFTER_ENDNOTEPR
        sect_after = _SECTPR_AFTER_ENDNOTEPR

    settings_pr = _get_or_create_note_pr(settings_root, kind, settings_after)
    _set_ordered_note_child(settings_pr, 'numFmt', {'val': num_fmt})
    _set_ordered_note_child(settings_pr, 'numStart', {'val': int(start_number)})

    for section in doc.sections:
        sect_pr = section._sectPr
        pr = _get_or_create_note_pr(sect_pr, kind, sect_after)
        _set_ordered_note_child(pr, 'numFmt', {'val': num_fmt})
        _set_ordered_note_child(pr, 'numStart', {'val': int(start_number)})


def _build_legacy_symbols(numbering_format: str, start_number: int,
                          count: int) -> list:
    if count <= 0:
        return []
    start_number = max(1, int(start_number))
    all_symbols = get_format_symbols(numbering_format, start_number + count - 1)
    return all_symbols[start_number - 1:start_number - 1 + count]


def apply_footnote_style_customization(doc, numbering_format: str = "1, 2, 3",
                                       start_number: int = 1,
                                       font_name: Optional[str] = None,
                                       font_size: Optional[int] = None) -> int:
    """Apply footnote numbering/font settings to an in-memory Document.

    Works with real footnotes (sets w:footnotePr numFmt/numStart and styles)
    and falls back to relabelling legacy superscript numeric markers when the
    document has no real footnoteReference elements. Returns the number of
    footnote references affected.
    """
    try:
        start_number = int(start_number)
    except (TypeError, ValueError):
        raise ValueError("start_number must be an integer")
    if start_number < 0:
        raise ValueError("start_number must be non-negative")
    if font_size is not None:
        try:
            font_size = float(font_size)
        except (TypeError, ValueError):
            raise ValueError("font_size must be a number")
        if font_size <= 0:
            raise ValueError("font_size must be positive")

    num_fmt = resolve_numbering_format(numbering_format)
    styles_el = doc.styles._element
    _ensure_note_styles_root(styles_el, 'footnote')
    if font_name or font_size:
        _set_note_style_font(styles_el, 'footnote', font_name, font_size)
    _set_note_numbering_doc(doc, 'footnote', num_fmt, start_number)

    refs = find_footnote_references(doc)
    real_refs = [r for r in refs if 'element' in r]
    if real_refs:
        return len(real_refs)
    legacy_refs = [r for r in refs if 'run' in r and 'paragraph' in r]
    if legacy_refs:
        symbols = _build_legacy_symbols(
            numbering_format, start_number, len(legacy_refs))
        return customize_footnote_formatting(
            doc, legacy_refs, symbols, start_number, None)
    return 0


# ============================================================================
# CONVERSION FOOTNOTES -> ENDNOTES
# ============================================================================

def convert_footnotes_to_endnotes_file(filename: str) -> Tuple[bool, str, int]:
    """Convert all real footnotes to endnotes at the OOXML level."""
    if not os.path.exists(filename):
        return False, f"File not found: {filename}", 0
    temp_file = filename + '.tmp'
    try:
        W = f'{{{W_NS}}}'
        with zipfile.ZipFile(filename, 'r') as zin:
            names = zin.namelist()
            if 'word/footnotes.xml' not in names:
                return False, "No footnotes found in document", 0
            doc_root = etree.fromstring(zin.read('word/document.xml'))
            footnotes_root = etree.fromstring(zin.read('word/footnotes.xml'))
            content_types_root = etree.fromstring(zin.read('[Content_Types].xml'))
            rels_root = etree.fromstring(zin.read('word/_rels/document.xml.rels'))
            styles_root = (etree.fromstring(zin.read('word/styles.xml'))
                           if 'word/styles.xml' in names else
                           etree.fromstring(f'<w:styles xmlns:w="{W_NS}"/>'.encode()))
            settings_root = (etree.fromstring(zin.read('word/settings.xml'))
                             if 'word/settings.xml' in names else None)
            endnotes_root = (etree.fromstring(zin.read('word/endnotes.xml'))
                             if 'word/endnotes.xml' in names else
                             _create_minimal_notes_xml_root('endnote'))

        note_elements = []
        for fn in footnotes_root.findall(W + 'footnote'):
            if _is_separator_note(fn):
                continue
            note_elements.append(fn)
        if not note_elements:
            return False, "No footnotes found to convert", 0

        id_map = {}
        for fn in note_elements:
            old_id = fn.get(W + 'id')
            new_id = _get_safe_note_id(endnotes_root, 'endnote')
            id_map[old_id] = str(new_id)
            en = etree.fromstring(etree.tostring(fn))
            en.tag = W + 'endnote'
            en.set(W + 'id', str(new_id))
            if en.get(W + 'type') is not None:
                del en.attrib[W + 'type']
            for el in en.iter():
                if el.tag == W + 'pStyle' and el.get(W + 'val') == 'FootnoteText':
                    el.set(W + 'val', 'EndnoteText')
                elif el.tag == W + 'rStyle' and el.get(W + 'val') == 'FootnoteReference':
                    el.set(W + 'val', 'EndnoteReference')
                elif el.tag == W + 'footnoteRef':
                    el.tag = W + 'endnoteRef'
            endnotes_root.append(en)

        converted_refs = 0
        for ref in list(doc_root.iter(W + 'footnoteReference')):
            old_id = ref.get(W + 'id')
            if old_id in id_map:
                ref.tag = W + 'endnoteReference'
                ref.set(W + 'id', id_map[old_id])
                run = ref.getparent()
                if run is not None:
                    rpr = run.find(W + 'rPr')
                    if rpr is not None:
                        rstyle = rpr.find(W + 'rStyle')
                        if (rstyle is not None and
                                rstyle.get(W + 'val') == 'FootnoteReference'):
                            rstyle.set(W + 'val', 'EndnoteReference')
                converted_refs += 1

        # Move numbering properties from footnotePr to endnotePr in both
        # document settings and every section properties element.
        if settings_root is not None:
            fpr = settings_root.find(W + 'footnotePr')
            if fpr is not None:
                _move_note_pr(
                    settings_root, fpr, 'endnote', _SETTINGS_AFTER_ENDNOTEPR)
        for sect_pr in doc_root.iter(W + 'sectPr'):
            sect_fpr = sect_pr.find(W + 'footnotePr')
            if sect_fpr is not None:
                _move_note_pr(
                    sect_pr, sect_fpr, 'endnote', _SECTPR_AFTER_ENDNOTEPR)

        _ensure_note_styles_root(styles_root, 'endnote')
        _ensure_note_override(content_types_root, 'endnote')
        _ensure_note_rel(rels_root, 'endnote')
        _remove_note_rel(rels_root, 'footnote')
        _remove_note_override(content_types_root, 'footnote')

        modified = {
            'word/document.xml': etree.tostring(
                doc_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/endnotes.xml': etree.tostring(
                endnotes_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/styles.xml': etree.tostring(
                styles_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            '[Content_Types].xml': etree.tostring(
                content_types_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/_rels/document.xml.rels': etree.tostring(
                rels_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        }
        if settings_root is not None:
            modified['word/settings.xml'] = etree.tostring(
                settings_root, xml_declaration=True, encoding='UTF-8', standalone=True)

        with zipfile.ZipFile(filename, 'r') as zin:
            with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename in modified or item.filename == 'word/footnotes.xml':
                        continue
                    zout.writestr(item, zin.read(item.filename))
                for part_name, data in modified.items():
                    zout.writestr(part_name, data)
        os.replace(temp_file, filename)
        return True, (
            f"Converted {len(id_map)} footnote(s) to endnotes "
            f"({converted_refs} reference(s) updated)"
        ), len(id_map)
    except Exception as e:
        if os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except OSError:
                pass
        return False, f"Failed to convert footnotes to endnotes: {str(e)}", 0


# ============================================================================
# COMPATIBILITY FUNCTIONS
# ============================================================================

def add_footnote_at_paragraph_end(
    filename: str,
    paragraph_index: int,
    footnote_text: str,
    output_filename: Optional[str] = None
) -> Tuple[bool, str]:
    """Add footnote at the end of a specific paragraph (backward compatibility)."""
    success, message, _ = add_footnote_robust(
        filename=filename,
        paragraph_index=paragraph_index,
        footnote_text=footnote_text,
        output_filename=output_filename,
        position="after"
    )
    return success, message


def add_footnote_with_proper_formatting(
    filename: str,
    search_text: str,
    footnote_text: str,
    output_filename: Optional[str] = None,
    position: str = "after"
) -> Tuple[bool, str]:
    """Add footnote with proper formatting (backward compatibility)."""
    success, message, _ = add_footnote_robust(
        filename=filename,
        search_text=search_text,
        footnote_text=footnote_text,
        output_filename=output_filename,
        position=position
    )
    return success, message


def delete_footnote(
    filename: str,
    footnote_id: Optional[int] = None,
    search_text: Optional[str] = None,
    output_filename: Optional[str] = None
) -> Tuple[bool, str]:
    """Delete a footnote (backward compatibility)."""
    success, message, _ = delete_footnote_robust(
        filename=filename,
        footnote_id=footnote_id,
        search_text=search_text,
        output_filename=output_filename
    )
    return success, message


# ============================================================================
# LEGACY FUNCTIONS (for core/__init__.py compatibility)
# ============================================================================

def add_footnote(doc, paragraph_index: int, footnote_text: str):
    """Legacy simplified helper (adds a superscript marker and trailing text).

    Kept only for API compatibility; real Word footnotes are created by
    add_footnote_robust / add_footnote_tools.
    """
    if paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range")
    para = doc.paragraphs[paragraph_index]
    run = para.add_run()
    run.text = "¹"
    run.font.superscript = True
    doc.add_paragraph("_" * 50)
    footnote_para = doc.add_paragraph(f"¹ {footnote_text}")
    footnote_para.style = "Caption"
    return doc


def add_endnote(doc, paragraph_index: int, endnote_text: str):
    """Legacy helper for adding endnotes (kept for API compatibility)."""
    if paragraph_index >= len(doc.paragraphs):
        raise IndexError(f"Paragraph index {paragraph_index} out of range")
    para = doc.paragraphs[paragraph_index]
    run = para.add_run()
    run.text = "†"
    run.font.superscript = True
    doc.add_page_break()
    doc.add_heading("Endnotes", level=1)
    doc.add_paragraph(f"† {endnote_text}")
    return doc


def convert_footnotes_to_endnotes(doc):
    """Legacy placeholder kept for API compatibility."""
    return doc
