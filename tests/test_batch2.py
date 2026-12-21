"""Tests for the batch-2 fixes in word-mcp-live.

Covers real OOXML footnotes/endnotes, document protection/signature and
header/footer + document merging.

Run with the pipx venv python and PYTHONPATH pointing at the repository:

    PYTHONPATH=. /home/f4l1x/.local/share/pipx/venvs/word-mcp-live/bin/python \
        -m unittest tests.test_batch2 -v
"""
import asyncio
import base64
import copy
import json
import os
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Inches, Pt, RGBColor

from word_document_server.core import protection as protection_core
from word_document_server.core.footnotes import (
    add_footnote_robust as core_add_footnote_robust,
)
from word_document_server.tools import (
    document_tools,
    footnote_tools,
    layout_tools,
    protection_tools,
)

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
W = f'{{{W_NS}}}'
REL = f'{{{REL_NS}}}'
CT = f'{{{CT_NS}}}'

PNG_1X1 = base64.b64decode(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8'
    'AAusB9Wl2nWQAAAAASUVORK5CYII='
)


def _read_parts(path):
    with zipfile.ZipFile(path) as zf:
        return {name: zf.read(name) for name in zf.namelist()}


def _rewrite_zip(path, replacements=None, deletions=None):
    replacements = replacements or {}
    deletions = set(deletions or ())
    tmp = path + '.rewrite'
    with zipfile.ZipFile(path) as zin, \
            zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename in deletions:
                continue
            data = replacements.get(item.filename, zin.read(item.filename))
            zout.writestr(item, data)
    os.replace(tmp, path)


def _direct_run_texts(run_el):
    return ''.join(t.text or '' for t in run_el.findall(W + 't'))


def _run_has_child(run_el, local_name):
    return run_el.find(W + 'rPr/' + W + local_name) is not None


def _rel_map(path):
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read('word/_rels/document.xml.rels'))
    return {
        rel.get('Id'): (rel.get('Type'), rel.get('Target'),
                        rel.get('TargetMode'))
        for rel in root.findall(REL + 'Relationship')
    }


def _style_ids(path):
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read('word/styles.xml'))
    return {
        style.get(W + 'styleId')
        for style in root.findall(W + 'style')
    }


def _style_names(path):
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read('word/styles.xml'))
    names = {}
    for style in root.findall(W + 'style'):
        name = style.find(W + 'name')
        names[style.get(W + 'styleId')] = (
            name.get(W + 'val') if name is not None else None)
    return names


def _footnote_texts(path, kind='footnote'):
    part = 'word/footnotes.xml' if kind == 'footnote' else 'word/endnotes.xml'
    with zipfile.ZipFile(path) as zf:
        root = etree.fromstring(zf.read(part))
    result = {}
    tag = W + kind
    for note in root.findall(tag):
        nid = note.get(W + 'id')
        result[nid] = ''.join(
            t.text or '' for t in note.iter(W + 't'))
    return result


def _body_blocks(path):
    """Return [(kind, text)] in body order (paragraphs, tables, breaks)."""
    doc = Document(path)
    blocks = []
    for child in doc.element.body:
        local = etree.QName(child).localname
        if local == 'p':
            text = ''.join(t.text or '' for t in child.iter(W + 't'))
            if text:
                blocks.append(('p', text))
            elif child.findall('.//' + W + 'br'):
                blocks.append(('br', ''))
        elif local == 'tbl':
            text = '|'.join(
                t.text or '' for t in child.iter(W + 't'))
            blocks.append(('tbl', text))
    return blocks


class TempDirMixin:
    def setUp(self):
        os.makedirs('/tmp/opencode', exist_ok=True)
        self.tmpdir = tempfile.mkdtemp(prefix='word_batch2_', dir='/tmp/opencode')

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def path(self, name='test.docx'):
        return os.path.join(self.tmpdir, name)


# ===========================================================================
# Footnotes / endnotes
# ===========================================================================

class TestFootnotesEndnotes(TempDirMixin, unittest.IsolatedAsyncioTestCase):

    def _make_doc(self, name='doc.docx', paragraphs=('Hello world', 'Second paragraph'),
                  with_table=False):
        fn = self.path(name)
        doc = Document()
        for text in paragraphs:
            doc.add_paragraph(text)
        if with_table:
            table = doc.add_table(rows=1, cols=2)
            table.cell(0, 0).text = 'Cell one'
            table.cell(0, 1).text = 'Cell two'
        doc.save(fn)
        return fn

    async def test_real_footnote_parts_metadata_and_validate(self):
        fn = self._make_doc()

        res = await footnote_tools.add_footnote_to_document(
            fn, 0, 'First note')
        self.assertIn('Successfully added footnote', res)
        self.assertIn('ID: 2', res)

        parts = _read_parts(fn)
        self.assertIn('word/footnotes.xml', parts)
        fn_root = etree.fromstring(parts['word/footnotes.xml'])
        notes = fn_root.findall(W + 'footnote')
        by_id = {n.get(W + 'id'): n for n in notes}
        self.assertIn('-1', by_id)
        self.assertIn('0', by_id)
        self.assertIn('2', by_id)
        self.assertEqual(by_id['-1'].get(W + 'type'), 'separator')
        self.assertEqual(by_id['0'].get(W + 'type'), 'continuationSeparator')

        note = by_id['2']
        pstyle = note.find('.//' + W + 'pStyle')
        self.assertEqual(pstyle.get(W + 'val'), 'FootnoteText')
        rstyle = note.find('.//' + W + 'rStyle')
        self.assertEqual(rstyle.get(W + 'val'), 'FootnoteReference')
        self.assertIsNotNone(note.find('.//' + W + 'footnoteRef'))
        self.assertIn('First note', ''.join(
            t.text or '' for t in note.iter(W + 't')))

        doc_root = etree.fromstring(parts['word/document.xml'])
        refs = list(doc_root.iter(W + 'footnoteReference'))
        self.assertEqual(len(refs), 1)
        self.assertEqual(refs[0].get(W + 'id'), '2')
        # Reference is in the first paragraph, after its text run.
        first_p = doc_root.find(W + 'body').find(W + 'p')
        self.assertIsNotNone(first_p.find('.//' + W + 'footnoteReference'))
        self.assertEqual(
            ''.join(t.text or '' for t in first_p.iter(W + 't')),
            'Hello world')

        ct_root = etree.fromstring(parts['[Content_Types].xml'])
        overrides = {
            ov.get('PartName'): ov.get('ContentType')
            for ov in ct_root.findall(CT + 'Override')
        }
        self.assertEqual(
            overrides.get('/word/footnotes.xml'),
            'application/vnd.openxmlformats-officedocument.wordprocessingml.'
            'footnotes+xml')
        rels = _rel_map(fn)
        self.assertTrue(any(
            typ and typ.endswith('/footnotes') and target == 'footnotes.xml'
            for typ, target, _mode in rels.values()))
        styles = _style_ids(fn)
        self.assertIn('FootnoteReference', styles)
        self.assertIn('FootnoteText', styles)

        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 1)
        self.assertEqual(validation['report']['total_content'], 1)
        self.assertEqual(validation['report']['missing_styles'], [])

        # Document still opens in python-docx and text is unchanged.
        reopened = Document(fn)
        self.assertEqual([p.text for p in reopened.paragraphs],
                         ['Hello world', 'Second paragraph'])

    async def test_note_after_and_before_text_split_runs(self):
        fn = self.path()
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('Hello ').bold = True
        p.add_run('wonderful').italic = True
        p.add_run(' world').underline = True
        p2 = doc.add_paragraph()
        p2.add_run('Абв ').bold = True
        p2.add_run('где').italic = True
        p2.add_run(' ёж')
        doc.save(fn)

        res = await footnote_tools.add_footnote_after_text(
            fn, 'wonderful', 'After wonderful')
        self.assertIn('Successfully added footnote', res)
        res = await footnote_tools.add_footnote_before_text(
            fn, 'где', 'Before gde')
        self.assertIn('Successfully added footnote', res)

        doc = Document(fn)
        runs = doc.paragraphs[0]._p.findall(W + 'r')
        self.assertEqual([_direct_run_texts(r) for r in runs],
                         ['Hello ', 'wonderful', '', ' world'])
        self.assertTrue(_run_has_child(runs[0], 'b'))
        self.assertTrue(_run_has_child(runs[1], 'i'))
        self.assertIsNotNone(runs[2].find(W + 'footnoteReference'))
        self.assertTrue(_run_has_child(runs[3], 'u'))

        runs2 = doc.paragraphs[1]._p.findall(W + 'r')
        self.assertEqual([_direct_run_texts(r) for r in runs2],
                         ['Абв ', '', 'где', ' ёж'])
        self.assertIsNotNone(runs2[1].find(W + 'footnoteReference'))
        self.assertEqual(runs2[1].find(W + 'footnoteReference').get(W + 'id'), '3')

        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 2)

    async def test_note_splits_single_run_preserving_formatting(self):
        fn = self.path()
        doc = Document()
        p = doc.add_paragraph()
        r = p.add_run('Hello wonderful world')
        r.bold = True
        r.font.size = Pt(14)
        doc.save(fn)

        res = await footnote_tools.add_footnote_after_text(
            fn, 'wonderful', 'Split note')
        self.assertIn('Successfully added footnote', res)

        doc = Document(fn)
        runs = doc.paragraphs[0]._p.findall(W + 'r')
        self.assertEqual([_direct_run_texts(r) for r in runs],
                         ['Hello wonderful', '', ' world'])
        self.assertIsNotNone(runs[1].find(W + 'footnoteReference'))
        for run_el in (runs[0], runs[2]):
            self.assertTrue(_run_has_child(run_el, 'b'))
            sz = run_el.find('.//' + W + 'sz')
            self.assertEqual(sz.get(W + 'val'), '28')

        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)

    async def test_note_text_unicode_and_xml_escaping(self):
        fn = self._make_doc()
        text = 'Сноска & <тест> "кавычки" 100%'
        res = await footnote_tools.add_footnote_after_text(
            fn, 'world', text)
        self.assertIn('Successfully added footnote', res)

        parts = _read_parts(fn)
        raw = parts['word/footnotes.xml'].decode('utf-8')
        self.assertIn('&amp;', raw)
        self.assertIn('&lt;тест&gt;', raw)
        self.assertIn('"кавычки"', raw)
        texts = _footnote_texts(fn)
        self.assertIn(text, texts['2'])
        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)

    async def test_output_filename_leaves_source_untouched(self):
        fn = self._make_doc()
        original = Path(fn).read_bytes()

        out1 = self.path('copy1.docx')
        res = await footnote_tools.add_footnote_after_text(
            fn, 'world', 'Copy note', output_filename=out1)
        self.assertIn('Successfully added footnote', res)
        self.assertTrue(os.path.exists(out1))
        self.assertEqual(Path(fn).read_bytes(), original)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(out1))['valid'])
        self.assertIn('Copy note', _footnote_texts(out1)['2'])
        self.assertNotIn('word/footnotes.xml', _read_parts(fn))

        out2 = self.path('copy2.docx')
        res = await footnote_tools.add_footnote_enhanced(
            fn, 1, 'Enhanced copy', output_filename=out2)
        self.assertIn('Successfully added footnote', res)
        self.assertEqual(Path(fn).read_bytes(), original)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(out2))['valid'])

        out3 = self.path('copy3.docx')
        res = await footnote_tools.add_endnote_to_document(
            fn, 0, 'Endnote copy', out3)
        self.assertIn('Successfully added endnote', res)
        self.assertEqual(Path(fn).read_bytes(), original)
        self.assertTrue((await footnote_tools.validate_endnotes_tool(out3))['valid'])

    async def test_add_footnote_robust_tool_and_errors(self):
        fn = self._make_doc()
        original = Path(fn).read_bytes()

        out = self.path('robust_copy.docx')
        res = await footnote_tools.add_footnote_robust_tool(
            fn, search_text='Second', footnote_text='Robust note',
            output_filename=out)
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['footnote_id'], 2)
        self.assertEqual(res['details']['location'], 'search_text')
        self.assertEqual(Path(fn).read_bytes(), original)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(out))['valid'])

        res = await footnote_tools.add_footnote_robust_tool(
            fn, paragraph_index=1, footnote_text='Second note')
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['footnote_id'], 2)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(fn))['valid'])

        for kwargs, fragment in [
            ({}, 'Must provide either'),
            ({'search_text': 'x', 'paragraph_index': 0}, 'Cannot provide both'),
            ({'search_text': 'Does not exist', 'footnote_text': 'n'}, 'not found'),
            ({'paragraph_index': 99, 'footnote_text': 'n'}, 'out of range'),
            ({'paragraph_index': 'abc', 'footnote_text': 'n'}, 'must be an integer'),
        ]:
            res = await footnote_tools.add_footnote_robust_tool(fn, **kwargs)
            self.assertFalse(res['success'])
            self.assertIn(fragment, res['message'])

        # Failed call on missing file.
        res = await footnote_tools.add_footnote_robust_tool(
            self.path('missing.docx'), paragraph_index=0, footnote_text='x')
        self.assertFalse(res['success'])
        self.assertIn('not found', res['message'].lower())

    async def test_paragraph_index_counts_table_paragraphs(self):
        fn = self._make_doc(with_table=True)
        # body order: p[0]='Hello world', p[1]='Second paragraph',
        # table cell p[2]='Cell one', cell p[3]='Cell two'
        res = await footnote_tools.add_footnote_robust_tool(
            fn, paragraph_index=2, footnote_text='Table cell note')
        self.assertTrue(res['success'], res)
        doc = Document(fn)
        cell_p = doc.tables[0].cell(0, 0).paragraphs[0]
        ref = cell_p._p.find('.//' + W + 'footnoteReference')
        self.assertIsNotNone(ref)
        self.assertEqual(ref.get(W + 'id'), '2')
        self.assertEqual(
            ''.join(t.text or '' for t in cell_p._p.iter(W + 't')),
            'Cell one')
        self.assertTrue((await footnote_tools.validate_footnotes_tool(fn))['valid'])

        res = await footnote_tools.add_footnote_robust_tool(
            fn, paragraph_index=4, footnote_text='x')
        self.assertFalse(res['success'])
        self.assertIn('out of range', res['message'])

    async def test_add_note_recreates_missing_styles(self):
        fn = self._make_doc()
        parts = _read_parts(fn)
        styles_root = etree.fromstring(parts['word/styles.xml'])
        for style in list(styles_root.findall(W + 'style')):
            if style.get(W + 'styleId') in ('FootnoteReference', 'FootnoteText'):
                styles_root.remove(style)
        _rewrite_zip(fn, {'word/styles.xml': etree.tostring(
            styles_root, xml_declaration=True, encoding='UTF-8', standalone=True)})

        success, message, details = core_add_footnote_robust(
            fn, paragraph_index=0, footnote_text='Style recreation')
        self.assertTrue(success, message)
        self.assertEqual(set(details['styles_created']),
                         {'FootnoteReference', 'FootnoteText'})
        styles = _style_ids(fn)
        self.assertIn('FootnoteReference', styles)
        self.assertIn('FootnoteText', styles)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(fn))['valid'])

    async def test_endnotes_add_validate_and_delete(self):
        fn = self._make_doc()

        res = await footnote_tools.add_endnote_to_document(
            fn, 0, 'Endnote one')
        self.assertIn('Successfully added endnote', res)
        self.assertIn('ID: 2', res)
        res = await footnote_tools.add_endnote_robust_tool(
            fn, search_text='Second', endnote_text='Endnote two')
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['endnote_id'], 3)

        parts = _read_parts(fn)
        self.assertIn('word/endnotes.xml', parts)
        self.assertNotIn('word/footnotes.xml', parts)
        end_root = etree.fromstring(parts['word/endnotes.xml'])
        note_ids = {n.get(W + 'id') for n in end_root.findall(W + 'endnote')}
        self.assertTrue({'2', '3', '-1', '0'}.issubset(note_ids))
        self.assertIn('EndnoteReference', _style_ids(fn))
        self.assertIn('EndnoteText', _style_ids(fn))
        self.assertTrue(any(
            typ and typ.endswith('/endnotes') and target == 'endnotes.xml'
            for typ, target, _mode in _rel_map(fn).values()))

        validation = await footnote_tools.validate_endnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 2)
        self.assertEqual(validation['report']['total_content'], 2)
        fn_validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(fn_validation['valid'], fn_validation)
        self.assertEqual(fn_validation['report']['total_references'], 0)

        # Delete by search text (first endnote in paragraph 0).
        res = await footnote_tools.delete_endnote_from_document(
            fn, search_text='Hello world')
        self.assertIn('Successfully deleted endnote 2', res)
        validation = await footnote_tools.validate_endnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 1)

        # Delete remaining endnote by id through robust tool.
        res = await footnote_tools.delete_endnote_robust_tool(
            fn, endnote_id=3)
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['endnote_id'], '3')
        validation = await footnote_tools.validate_endnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 0)

        res = await footnote_tools.delete_endnote_from_document(
            fn, endnote_id=99)
        self.assertIn('Endnote 99 not found', res)

    async def test_delete_footnotes_and_orphan_cleanup(self):
        fn = self._make_doc()

        await footnote_tools.add_footnote_to_document(fn, 0, 'Note one')
        await footnote_tools.add_footnote_to_document(fn, 1, 'Note two')

        # Inject an orphaned note definition with id 99.
        parts = _read_parts(fn)
        fn_root = etree.fromstring(parts['word/footnotes.xml'])
        orphan = etree.SubElement(fn_root, W + 'footnote')
        orphan.set(W + 'id', '99')
        op = etree.SubElement(orphan, W + 'p')
        orun = etree.SubElement(op, W + 'r')
        ot = etree.SubElement(orun, W + 't')
        ot.text = 'Orphan text'
        _rewrite_zip(fn, {'word/footnotes.xml': etree.tostring(
            fn_root, xml_declaration=True, encoding='UTF-8', standalone=True)})

        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertFalse(validation['valid'])
        self.assertIn('99', validation['report']['orphaned_content'])

        # clean_orphans=False keeps the orphan.
        res = await footnote_tools.delete_footnote_robust_tool(
            fn, footnote_id=2, clean_orphans=False)
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['orphans_removed'], [])
        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertFalse(validation['valid'])
        self.assertIn('99', validation['report']['orphaned_content'])

        # clean_orphans=True removes the orphan together with footnote 3.
        res = await footnote_tools.delete_footnote_robust_tool(
            fn, footnote_id=3, clean_orphans=True)
        self.assertTrue(res['success'], res)
        self.assertEqual(res['details']['orphans_removed'], ['99'])
        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)
        self.assertEqual(validation['report']['total_references'], 0)
        self.assertEqual(validation['report']['total_content'], 0)

        # Delete via search_text on a copy, source untouched.
        await footnote_tools.add_footnote_to_document(fn, 0, 'Keep?')
        original = Path(fn).read_bytes()
        out = self.path('deleted_copy.docx')
        res = await footnote_tools.delete_footnote_from_document(
            fn, search_text='Hello world', output_filename=out)
        self.assertIn('Successfully deleted footnote 2', res)
        self.assertEqual(Path(fn).read_bytes(), original)
        self.assertTrue((await footnote_tools.validate_footnotes_tool(fn))['valid'])
        out_val = await footnote_tools.validate_footnotes_tool(out)
        self.assertTrue(out_val['valid'], out_val)
        self.assertEqual(out_val['report']['total_references'], 0)

        res = await footnote_tools.delete_footnote_robust_tool(fn)
        self.assertFalse(res['success'])
        self.assertIn('Must provide either', res['message'])
        res = await footnote_tools.delete_footnote_from_document(fn, footnote_id=88)
        self.assertIn('Footnote 88 not found', res)

    async def test_validate_reports_missing_style_part_and_relations(self):
        fn = self._make_doc()
        await footnote_tools.add_footnote_to_document(fn, 0, 'Note')

        # 1. Missing FootnoteText style.
        parts = _read_parts(fn)
        styles_root = etree.fromstring(parts['word/styles.xml'])
        for style in list(styles_root.findall(W + 'style')):
            if style.get(W + 'styleId') == 'FootnoteText':
                styles_root.remove(style)
        _rewrite_zip(fn, {'word/styles.xml': etree.tostring(
            styles_root, xml_declaration=True, encoding='UTF-8', standalone=True)})
        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertFalse(validation['valid'])
        self.assertIn('FootnoteText', validation['report']['missing_styles'])

        # 2. Missing footnotes part while references remain.
        fn2 = self._make_doc('missing_part.docx')
        await footnote_tools.add_footnote_to_document(fn2, 0, 'Note')
        _rewrite_zip(fn2, deletions=['word/footnotes.xml'])
        validation = await footnote_tools.validate_footnotes_tool(fn2)
        self.assertFalse(validation['valid'])
        self.assertEqual(validation['report']['missing_references'], ['2'])
        self.assertTrue(any(
            'no word/footnotes.xml' in issue
            for issue in validation['report']['coherence_issues']))

        # 3. Missing content type override and relationship.
        fn3 = self._make_doc('missing_meta.docx')
        await footnote_tools.add_footnote_to_document(fn3, 0, 'Note')
        parts = _read_parts(fn3)
        ct_root = etree.fromstring(parts['[Content_Types].xml'])
        for ov in list(ct_root.findall(CT + 'Override')):
            if ov.get('PartName') == '/word/footnotes.xml':
                ct_root.remove(ov)
        rels_root = etree.fromstring(parts['word/_rels/document.xml.rels'])
        for rel in list(rels_root.findall(REL + 'Relationship')):
            if (rel.get('Type') or '').endswith('/footnotes'):
                rels_root.remove(rel)
        _rewrite_zip(fn3, {
            '[Content_Types].xml': etree.tostring(
                ct_root, xml_declaration=True, encoding='UTF-8', standalone=True),
            'word/_rels/document.xml.rels': etree.tostring(
                rels_root, xml_declaration=True, encoding='UTF-8', standalone=True),
        })
        validation = await footnote_tools.validate_footnotes_tool(fn3)
        self.assertFalse(validation['valid'])
        issues = ' '.join(validation['report']['coherence_issues'])
        self.assertIn('relationship', issues)
        self.assertIn('content type', issues)

        # Missing file is reported gracefully.
        validation = await footnote_tools.validate_footnotes_tool(
            self.path('missing.docx'))
        self.assertFalse(validation['valid'])

    async def test_customize_footnote_style_real_and_legacy(self):
        fn = self._make_doc()
        await footnote_tools.add_footnote_to_document(fn, 0, 'One')
        await footnote_tools.add_footnote_to_document(fn, 1, 'Two')

        res = await footnote_tools.customize_footnote_style(
            fn, numbering_format='i, ii, iii', start_number=3,
            font_name='Arial', font_size=9)
        self.assertIn('2 footnote reference(s) affected', res)

        parts = _read_parts(fn)
        settings = etree.fromstring(parts['word/settings.xml'])
        fn_pr = settings.find(W + 'footnotePr')
        self.assertIsNotNone(fn_pr)
        self.assertEqual(fn_pr.find(W + 'numFmt').get(W + 'val'), 'lowerRoman')
        self.assertEqual(fn_pr.find(W + 'numStart').get(W + 'val'), '3')
        doc_root = etree.fromstring(parts['word/document.xml'])
        sect_pr = doc_root.find('.//' + W + 'sectPr')
        sect_fn_pr = sect_pr.find(W + 'footnotePr')
        self.assertIsNotNone(sect_fn_pr)
        self.assertEqual(
            sect_fn_pr.find(W + 'numFmt').get(W + 'val'), 'lowerRoman')
        self.assertEqual(sect_fn_pr.find(W + 'numStart').get(W + 'val'), '3')

        styles = etree.fromstring(parts['word/styles.xml'])
        footnote_text = None
        for style in styles.findall(W + 'style'):
            if style.get(W + 'styleId') == 'FootnoteText':
                footnote_text = style
        self.assertIsNotNone(footnote_text)
        rpr = footnote_text.find(W + 'rPr')
        fonts = rpr.find(W + 'rFonts')
        self.assertEqual(fonts.get(W + 'ascii'), 'Arial')
        self.assertEqual(fonts.get(W + 'hAnsi'), 'Arial')
        self.assertEqual(rpr.find(W + 'sz').get(W + 'val'), '18')
        self.assertEqual(rpr.find(W + 'szCs').get(W + 'val'), '18')

        validation = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(validation['valid'], validation)

        # Invalid parameters are rejected without touching content.
        res = await footnote_tools.customize_footnote_style(
            fn, start_number=-1)
        self.assertIn('Failed to customize footnote style', res)
        res = await footnote_tools.customize_footnote_style(fn, font_size=0)
        self.assertIn('positive', res)
        res = await footnote_tools.customize_footnote_style(
            fn, start_number='abc')
        self.assertIn('Failed to customize footnote style', res)

        # Legacy superscript markers are still relabelled (fallback).
        fn2 = self._make_doc('legacy.docx', paragraphs=('Text with marker',))
        doc = Document(fn2)
        p = doc.paragraphs[0]
        p.runs[0].text = 'Text with marker '
        marker = p.add_run('1')
        marker.font.superscript = True
        doc.save(fn2)
        res = await footnote_tools.customize_footnote_style(
            fn2, numbering_format='a, b, c', start_number=2)
        self.assertIn('1 footnote reference(s) affected', res)
        doc = Document(fn2)
        self.assertEqual(doc.paragraphs[0].runs[-1].text, 'b')
        self.assertTrue(doc.paragraphs[0].runs[-1].font.superscript)

    async def test_convert_footnotes_to_endnotes(self):
        fn = self._make_doc()
        await footnote_tools.add_footnote_to_document(fn, 0, 'Note one')
        await footnote_tools.add_footnote_after_text(fn, 'Second', 'Note two')
        await footnote_tools.add_endnote_to_document(fn, 0, 'Existing endnote')
        await footnote_tools.customize_footnote_style(
            fn, numbering_format='i, ii, iii', start_number=3)

        res = await footnote_tools.convert_footnotes_to_endnotes_in_document(fn)
        self.assertIn(
            'Converted 2 footnote(s) to endnotes (2 reference(s) updated)', res)

        parts = _read_parts(fn)
        self.assertNotIn('word/footnotes.xml', parts)
        self.assertIn('word/endnotes.xml', parts)
        ct_root = etree.fromstring(parts['[Content_Types].xml'])
        part_names = {ov.get('PartName') for ov in ct_root.findall(CT + 'Override')}
        self.assertNotIn('/word/footnotes.xml', part_names)
        self.assertIn('/word/endnotes.xml', part_names)

        rels = _rel_map(fn)
        rel_types = [typ or '' for typ, _t, _m in rels.values()]
        self.assertFalse(any(t.endswith('/footnotes') for t in rel_types))
        self.assertTrue(any(t.endswith('/endnotes') for t in rel_types))

        doc_root = etree.fromstring(parts['word/document.xml'])
        self.assertEqual(len(list(doc_root.iter(W + 'footnoteReference'))), 0)
        end_refs = list(doc_root.iter(W + 'endnoteReference'))
        self.assertEqual(len(end_refs), 3)
        ref_ids = [r.get(W + 'id') for r in end_refs]
        self.assertEqual(len(set(ref_ids)), 3)
        self.assertIn('2', ref_ids)  # existing endnote kept its id
        self.assertTrue(all(
            r.getparent().find(W + 'rPr/' + W + 'rStyle') is not None and
            r.getparent().find(W + 'rPr/' + W + 'rStyle').get(W + 'val')
            == 'EndnoteReference'
            for r in end_refs))

        end_root = etree.fromstring(parts['word/endnotes.xml'])
        new_notes = [n for n in end_root.findall(W + 'endnote')
                     if n.get(W + 'id') not in ('-1', '0')]
        self.assertEqual(len(new_notes), 3)
        for note in new_notes:
            self.assertEqual(
                note.find('.//' + W + 'pStyle').get(W + 'val'), 'EndnoteText')
            self.assertIsNotNone(note.find('.//' + W + 'endnoteRef'))

        styles = _style_ids(fn)
        self.assertIn('EndnoteReference', styles)
        self.assertIn('EndnoteText', styles)

        settings = etree.fromstring(parts['word/settings.xml'])
        self.assertIsNone(settings.find(W + 'footnotePr'))
        end_pr = settings.find(W + 'endnotePr')
        self.assertIsNotNone(end_pr)
        self.assertEqual(end_pr.find(W + 'numFmt').get(W + 'val'), 'lowerRoman')
        self.assertEqual(end_pr.find(W + 'numStart').get(W + 'val'), '3')

        sect_pr = doc_root.find('.//' + W + 'sectPr')
        self.assertIsNone(sect_pr.find(W + 'footnotePr'))
        sect_end_pr = sect_pr.find(W + 'endnotePr')
        self.assertIsNotNone(sect_end_pr)
        self.assertEqual(
            sect_end_pr.find(W + 'numFmt').get(W + 'val'), 'lowerRoman')
        self.assertEqual(sect_end_pr.find(W + 'numStart').get(W + 'val'), '3')

        end_val = await footnote_tools.validate_endnotes_tool(fn)
        self.assertTrue(end_val['valid'], end_val)
        self.assertEqual(end_val['report']['total_references'], 3)
        self.assertEqual(end_val['report']['total_content'], 3)
        fn_val = await footnote_tools.validate_footnotes_tool(fn)
        self.assertTrue(fn_val['valid'], fn_val)
        self.assertEqual(fn_val['report']['total_references'], 0)

        before = Path(fn).read_bytes()
        res = await footnote_tools.convert_footnotes_to_endnotes_in_document(fn)
        self.assertIn('No footnotes found', res)
        self.assertEqual(Path(fn).read_bytes(), before)

    async def test_convert_without_footnotes_is_noop(self):
        fn = self._make_doc()
        before = Path(fn).read_bytes()
        res = await footnote_tools.convert_footnotes_to_endnotes_in_document(fn)
        self.assertIn('No footnotes found', res)
        self.assertEqual(Path(fn).read_bytes(), before)


# ===========================================================================
# Protection / signature
# ===========================================================================

class TestProtection(TempDirMixin, unittest.IsolatedAsyncioTestCase):

    def _make_doc(self, text='Secret text'):
        fn = self.path('protected.docx')
        doc = Document()
        doc.add_paragraph(text)
        doc.save(fn)
        return fn

    async def test_restricted_editing_real_ooxml_verify_unprotect(self):
        fn = self._make_doc()
        sidecar = os.path.splitext(fn)[0] + '.protection'

        self.assertIn('not protected', await protection_tools.verify_document(fn))
        res = await protection_tools.unprotect_document(fn, 'x')
        self.assertIn('is not protected', res)

        res = await protection_tools.add_restricted_editing(
            fn, 'pw123', ['Section 1'])
        self.assertIn('protected with restricted editing', res)
        self.assertIn('Section 1', res)

        parts = _read_parts(fn)
        settings = etree.fromstring(parts['word/settings.xml'])
        prot = settings.find(W + 'documentProtection')
        self.assertIsNotNone(prot)
        self.assertEqual(prot.get(W + 'edit'), 'readOnly')
        self.assertEqual(prot.get(W + 'enforcement'), '1')
        self.assertTrue(prot.get(W + 'hash'))
        self.assertTrue(prot.get(W + 'salt'))
        self.assertEqual(prot.get(W + 'cryptAlgorithmSid'), '14')
        self.assertEqual(prot.get(W + 'cryptSpinCount'), '100000')
        # documentProtection must precede defaultTabStop in settings.xml.
        tags = [etree.QName(c).localname for c in settings]
        self.assertLess(tags.index('documentProtection'), tags.index('defaultTabStop'))

        self.assertTrue(os.path.exists(sidecar))
        with open(sidecar, encoding='utf-8') as f:
            metadata = json.load(f)
        self.assertEqual(metadata['type'], 'restricted')
        self.assertEqual(metadata['editable_sections'], ['Section 1'])

        self.assertTrue(protection_core.is_section_editable(fn, 'Section 1'))
        self.assertFalse(protection_core.is_section_editable(fn, 'Section 2'))

        msg = await protection_tools.verify_document(fn)
        self.assertEqual(msg, 'Document is protected with readOnly protection')
        msg = await protection_tools.verify_document(fn, 'pw123')
        self.assertIn('password verified', msg)
        self.assertIn('readOnly', msg)
        msg = await protection_tools.verify_document(fn, 'wrong')
        self.assertIn('Document verification failed', msg)
        self.assertIn('Incorrect password', msg)

        msg = await protection_tools.unprotect_document(fn, 'wrong')
        self.assertIn('Incorrect password', msg)
        self.assertIn('documentProtection', _read_parts(fn)['word/settings.xml'].decode())
        msg = await protection_tools.unprotect_document(fn, '')
        self.assertIn('Password is required', msg)

        msg = await protection_tools.unprotect_document(fn, 'pw123')
        self.assertIn('protection removed successfully', msg)
        self.assertNotIn('documentProtection',
                         _read_parts(fn)['word/settings.xml'].decode())
        self.assertFalse(os.path.exists(sidecar))
        self.assertIn('not protected', await protection_tools.verify_document(fn))
        self.assertTrue(protection_core.is_section_editable(fn, 'Anything'))
        self.assertEqual(Document(fn).paragraphs[0].text, 'Secret text')

    async def test_encrypted_document_protect_verify_unprotect(self):
        fn = self._make_doc('Encrypted secret')
        sidecar = os.path.splitext(fn)[0] + '.protection'

        res = await protection_tools.protect_document(fn, 'encpw')
        self.assertIn('encrypted successfully', res)
        self.assertEqual(Path(fn).read_bytes()[:8].hex(), 'd0cf11e0a1b11ae1')
        self.assertFalse(os.path.exists(sidecar))
        self.assertTrue(protection_core.is_encrypted_document(fn))

        msg = await protection_tools.verify_document(fn)
        self.assertIn('password encryption', msg)
        self.assertIn('password required', msg)
        msg = await protection_tools.verify_document(fn, 'encpw')
        self.assertIn('password encryption', msg)
        self.assertIn('password verified', msg)
        msg = await protection_tools.verify_document(fn, 'wrong')
        self.assertIn('Document verification failed', msg)
        self.assertIn('Incorrect password', msg)

        # Restricted editing / signing must reject encrypted files cleanly.
        msg = await protection_tools.add_restricted_editing(fn, 'pw', ['S'])
        self.assertIn('encrypted', msg)
        msg = await protection_tools.add_digital_signature(fn, 'Bob')
        self.assertIn('encrypted', msg)

        encrypted_bytes = Path(fn).read_bytes()
        msg = await protection_tools.unprotect_document(fn, 'wrong')
        self.assertIn('Incorrect password', msg)
        self.assertEqual(Path(fn).read_bytes(), encrypted_bytes)

        msg = await protection_tools.unprotect_document(fn, 'encpw')
        self.assertIn('decrypted successfully', msg)
        self.assertEqual(Document(fn).paragraphs[0].text, 'Encrypted secret')
        self.assertIn('not protected', await protection_tools.verify_document(fn))

    async def test_digital_signature_real_hash_and_tamper(self):
        fn = self._make_doc('Unsigned text')
        sidecar = os.path.splitext(fn)[0] + '.protection'

        self.assertIn('not protected', await protection_tools.verify_document(fn))

        res = await protection_tools.add_digital_signature(
            fn, 'Alice', 'Approval')
        self.assertIn('Digital signature added', res)
        self.assertTrue(os.path.exists(sidecar))
        with open(sidecar, encoding='utf-8') as f:
            metadata = json.load(f)
        self.assertEqual(metadata['type'], 'signature')
        sig = metadata['signature']
        self.assertEqual(sig['signer'], 'Alice')
        self.assertEqual(sig['reason'], 'Approval')
        self.assertEqual(sig['hash_version'], 'package-v1')
        self.assertEqual(len(sig['content_hash']), 64)
        self.assertIn('signature_id', sig)

        doc = Document(fn)
        texts = [p.text for p in doc.paragraphs]
        joined = '\n'.join(texts)
        self.assertIn('Digitally signed by: Alice', joined)
        self.assertIn('Reason: Approval', joined)
        self.assertIn('Signature ID: ', joined)

        msg = await protection_tools.verify_document(fn)
        self.assertIn('Document signature is valid', msg)
        self.assertIn('Alice', msg)
        valid, _ = protection_core.verify_signature(fn)
        self.assertTrue(valid)

        # Saving without content changes must not invalidate (core.xml skipped).
        Document(fn).save(fn)
        valid, msg = protection_core.verify_signature(fn)
        self.assertTrue(valid, msg)

        # Content tampering invalidates the signature.
        doc = Document(fn)
        doc.add_paragraph('Tampered content')
        doc.save(fn)
        valid, msg = protection_core.verify_signature(fn)
        self.assertFalse(valid)
        self.assertIn('has been modified since it was signed by Alice', msg)
        msg = await protection_tools.verify_document(fn)
        self.assertIn('has been modified since it was signed by Alice', msg)


# ===========================================================================
# Header/footer and merging
# ===========================================================================

class TestLayoutAndMerge(TempDirMixin, unittest.IsolatedAsyncioTestCase):

    async def test_add_header_footer_preserves_page_number_fields(self):
        fn = self.path('hf.docx')
        doc = Document()
        doc.add_paragraph('Body')
        doc.save(fn)

        res = json.loads(await layout_tools.add_page_numbers(
            fn, position='footer', alignment='center', prefix='Page ',
            include_total=True))
        self.assertTrue(res['success'], res)

        res = json.loads(await layout_tools.add_header_footer(
            fn, header_text='My Header', footer_text='Confidential',
            header_alignment='right'))
        self.assertTrue(res['success'], res)
        self.assertEqual(res['added'], ['header', 'footer'])

        doc = Document(fn)
        header = doc.sections[0].header
        self.assertEqual([p.text for p in header.paragraphs], ['My Header'])
        self.assertEqual(
            header.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)

        footer = doc.sections[0].footer
        footer_texts = [p.text for p in footer.paragraphs]
        self.assertIn('Confidential', footer_texts)
        footer_xml = etree.tostring(footer._element, encoding='unicode')
        self.assertIn('PAGE', footer_xml)
        self.assertIn('NUMPAGES', footer_xml)
        self.assertIn('Page ', footer_xml)

        # Second header update reuses its plain paragraph (no duplicate).
        res = json.loads(await layout_tools.add_header_footer(
            fn, header_text='Updated Header'))
        self.assertTrue(res['success'], res)
        doc = Document(fn)
        header = doc.sections[0].header
        self.assertEqual([p.text for p in header.paragraphs], ['Updated Header'])

        # Footer update replaces 'Confidential' but keeps the field paragraph.
        res = json.loads(await layout_tools.add_header_footer(
            fn, footer_text='New Footer', footer_alignment='left'))
        self.assertTrue(res['success'], res)
        doc = Document(fn)
        footer = doc.sections[0].footer
        footer_texts = [p.text for p in footer.paragraphs]
        self.assertIn('New Footer', footer_texts)
        self.assertNotIn('Confidential', footer_texts)
        footer_xml = etree.tostring(footer._element, encoding='unicode')
        self.assertIn('PAGE', footer_xml)
        self.assertIn('NUMPAGES', footer_xml)
        plain = [p for p in footer.paragraphs if p.text == 'New Footer'][0]
        self.assertEqual(plain.alignment, WD_ALIGN_PARAGRAPH.LEFT)

        # Adding header/footer first, page numbers later also preserves both.
        fn2 = self.path('hf2.docx')
        doc = Document()
        doc.add_paragraph('Body')
        doc.save(fn2)
        await layout_tools.add_header_footer(fn2, footer_text='Bottom')
        await layout_tools.add_page_numbers(fn2, position='footer')
        doc = Document(fn2)
        footer = doc.sections[0].footer
        self.assertEqual([p.text for p in footer.paragraphs], ['Bottom', ''])
        footer_xml = etree.tostring(footer._element, encoding='unicode')
        self.assertIn('PAGE', footer_xml)

    def _make_rich_doc(self, path, label, style_name, color_hex):
        doc = Document()
        doc.add_paragraph(f'{label} title')

        style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        style.font.color.rgb = RGBColor.from_string(color_hex)

        p = doc.add_paragraph(style=style_name)
        run = p.add_run(f'{label} styled')
        run.bold = True
        run.italic = True
        run.font.size = Pt(13)
        run.font.color.rgb = RGBColor.from_string(color_hex)

        doc.add_paragraph(f'{label} item 1', style='List Bullet')
        doc.add_paragraph(f'{label} item 2', style='List Bullet')

        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        table.cell(0, 0).text = f'{label} cell 1'
        table.cell(0, 1).text = f'{label} cell 2'
        doc.add_paragraph(f'After {label} table')

        # External hyperlink.
        hp = doc.add_paragraph()
        rid = doc.part.relate_to(
            f'https://example.com/{label}', RT.HYPERLINK, is_external=True)
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('r:id'), rid)
        hrun = OxmlElement('w:r')
        htext = OxmlElement('w:t')
        htext.text = f'{label} link'
        hrun.append(htext)
        hyperlink.append(hrun)
        hp._p.append(hyperlink)

        # Inline image.
        img_path = os.path.join(self.tmpdir, 'tiny.png')
        if not os.path.exists(img_path):
            Path(img_path).write_bytes(PNG_1X1)
        doc.add_picture(img_path, width=Inches(0.2))

        # Bookmark (same id in both docs to exercise ID remapping).
        bp = doc.add_paragraph(f'{label} bookmarked text')
        bs = OxmlElement('w:bookmarkStart')
        bs.set(qn('w:id'), '1')
        bs.set(qn('w:name'), f'Bookmark{label}')
        be = OxmlElement('w:bookmarkEnd')
        be.set(qn('w:id'), '1')
        if bp._p.pPr is not None:
            bp._p.pPr.addnext(bs)
        else:
            bp._p.insert(0, bs)
        bp._p.append(be)

        doc.save(path)

    async def test_merge_documents_preserves_ooxml_structure(self):
        src_a = self.path('merge_a.docx')
        src_b = self.path('merge_b.docx')
        target = self.path('merged.docx')
        self._make_rich_doc(src_a, 'A', 'MergeStyleA', '123456')
        self._make_rich_doc(src_b, 'B', 'MergeStyleB', 'ABCDEF')

        await layout_tools.add_header_footer(
            src_a, header_text='Merge Header A', footer_text='Merge Footer A')
        await footnote_tools.add_footnote_after_text(
            src_a, 'A bookmarked text', 'Note A')
        await footnote_tools.add_footnote_after_text(
            src_b, 'B bookmarked text', 'Note B')
        await footnote_tools.add_endnote_to_document(
            src_b, 0, 'Endnote B')

        res = await document_tools.merge_documents(target, [src_a, src_b])
        self.assertIn('Successfully merged 2 documents', res)
        self.assertTrue(os.path.exists(target))

        # Body order: both titles, both tables, and paragraphs after them are
        # interleaved in source order.
        blocks = _body_blocks(target)
        texts = [text for _kind, text in blocks]
        index_a_table = blocks.index(
            ('tbl', 'A cell 1|A cell 2'))
        index_b_table = blocks.index(
            ('tbl', 'B cell 1|B cell 2'))
        self.assertLess(texts.index('A title'), index_a_table)
        self.assertLess(index_a_table, texts.index('After A table'))
        self.assertLess(texts.index('After A table'), texts.index('B title'))
        self.assertLess(texts.index('B title'), index_b_table)
        self.assertLess(index_b_table, texts.index('After B table'))
        self.assertGreaterEqual(blocks.count(('br', '')), 1)

        # Styles and inline formatting survive.
        reopened = Document(target)
        style_names = _style_names(target)
        self.assertIn('MergeStyleA', style_names.values())
        self.assertIn('MergeStyleB', style_names.values())
        styled_a = [p for p in reopened.paragraphs
                    if p.text == 'A styled'][0]
        self.assertEqual(styled_a.style.name, 'MergeStyleA')
        run = styled_a.runs[0]
        self.assertTrue(run.bold)
        self.assertTrue(run.italic)
        self.assertAlmostEqual(run.font.size.pt, 13)
        self.assertEqual(str(run.font.color.rgb), '123456')
        self.assertEqual(
            str(reopened.styles['MergeStyleA'].font.color.rgb), '123456')

        # Lists reference valid numbering definitions in the target.
        parts = _read_parts(target)
        num_root = etree.fromstring(parts['word/numbering.xml'])
        available_num_ids = {
            n.get(W + 'numId') for n in num_root.findall(W + 'num')
        }
        doc_root = etree.fromstring(parts['word/document.xml'])
        styles_root = etree.fromstring(parts['word/styles.xml'])
        used_num_ids = {
            n.get(W + 'val')
            for root in (doc_root, styles_root)
            for n in root.iter(W + 'numId')
            if n.get(W + 'val') not in (None, '0')
        }
        self.assertTrue(used_num_ids)
        self.assertTrue(used_num_ids.issubset(available_num_ids),
                        (used_num_ids, available_num_ids))
        bullet_texts = [p.text for p in reopened.paragraphs
                        if p.style.name == 'List Bullet']
        self.assertEqual(bullet_texts, ['A item 1', 'A item 2',
                                        'B item 1', 'B item 2'])

        # Images, hyperlinks and bookmarks.
        rels = _rel_map(target)
        blips = [el.get(f'{{{R_NS}}}embed')
                 for el in doc_root.iter()
                 if el.tag.endswith('}blip')]
        self.assertEqual(len(blips), 2)
        media_parts = [name for name in parts if name.startswith('word/media/')]
        for rid in blips:
            self.assertIn(rid, rels)
            rel_type, rel_target, _mode = rels[rid]
            self.assertTrue(rel_type.endswith('/image'))
            self.assertIn('word/' + rel_target, parts)
        self.assertTrue(media_parts)

        hyperlinks = list(doc_root.iter(W + 'hyperlink'))
        self.assertEqual(len(hyperlinks), 2)
        targets = set()
        for link in hyperlinks:
            rid = link.get(f'{{{R_NS}}}id')
            self.assertIn(rid, rels)
            rel_type, rel_target, mode = rels[rid]
            self.assertTrue(rel_type.endswith('/hyperlink'))
            self.assertEqual(mode, 'External')
            targets.add(rel_target)
        self.assertEqual(targets, {'https://example.com/A',
                                   'https://example.com/B'})

        bookmark_starts = list(doc_root.iter(W + 'bookmarkStart'))
        self.assertEqual(len(bookmark_starts), 2)
        bookmark_ids = [el.get(W + 'id') for el in bookmark_starts]
        self.assertEqual(len(set(bookmark_ids)), 2)
        self.assertEqual({el.get(W + 'name') for el in bookmark_starts},
                         {'BookmarkA', 'BookmarkB'})

        # Footnotes and endnotes from both documents merge with unique IDs.
        foot_val = await footnote_tools.validate_footnotes_tool(target)
        self.assertTrue(foot_val['valid'], foot_val)
        self.assertEqual(foot_val['report']['total_references'], 2)
        self.assertEqual(foot_val['report']['total_content'], 2)
        notes = _footnote_texts(target, 'footnote')
        joined_notes = ' '.join(notes.values())
        self.assertIn('Note A', joined_notes)
        self.assertIn('Note B', joined_notes)
        end_val = await footnote_tools.validate_endnotes_tool(target)
        self.assertTrue(end_val['valid'], end_val)
        self.assertEqual(end_val['report']['total_references'], 1)
        self.assertIn('Endnote B',
                      ' '.join(_footnote_texts(target, 'endnote').values()))

        # First document's headers/footers and page layout are kept.
        merged = Document(target)
        self.assertIn('Merge Header A',
                      [p.text for p in merged.sections[0].header.paragraphs])
        self.assertIn('Merge Footer A',
                      [p.text for p in merged.sections[0].footer.paragraphs])

    async def test_merge_errors_and_target_equal_to_source(self):
        src_a = self.path('m_a.docx')
        src_b = self.path('m_b.docx')
        self._make_rich_doc(src_a, 'A', 'MergeStyleX', '112233')
        self._make_rich_doc(src_b, 'B', 'MergeStyleY', '445566')

        # Missing source leaves an existing target untouched.
        target = self.path('existing.docx')
        doc = Document()
        doc.add_paragraph('sentinel')
        doc.save(target)
        before = Path(target).read_bytes()
        res = await document_tools.merge_documents(
            target, [self.path('does_not_exist.docx')])
        self.assertIn('do not exist', res)
        self.assertEqual(Path(target).read_bytes(), before)

        res = await document_tools.merge_documents(target, [])
        self.assertIn('no source files provided', res)
        self.assertEqual(Path(target).read_bytes(), before)

        # In-place merge (target is also the first source) works because all
        # sources are opened before saving.
        copy_a = self.path('inplace_a.docx')
        shutil.copyfile(src_a, copy_a)
        res = await document_tools.merge_documents(
            copy_a, [copy_a, src_b], add_page_breaks=False)
        self.assertIn('Successfully merged 2 documents', res)
        reopened = Document(copy_a)
        texts = [p.text for p in reopened.paragraphs]
        self.assertIn('A title', texts)
        self.assertIn('B title', texts)
        doc_root = etree.fromstring(_read_parts(copy_a)['word/document.xml'])
        breaks = [el for el in doc_root.iter(W + 'br')
                  if el.get(W + 'type') == 'page']
        self.assertEqual(len(breaks), 0)


if __name__ == '__main__':
    unittest.main()
