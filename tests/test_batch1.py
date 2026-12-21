"""Tests for the batch-1 fixes in word-mcp-live.

Self-contained (unittest) so they run in the pipx venv without pytest:

    PYTHONPATH=/path/to/word-mcp-live \
        /home/f4l1x/.local/share/pipx/venvs/word-mcp-live/bin/python \
        -m unittest discover -s tests -v
"""
import asyncio
import json
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from word_document_server.core.comments import (
    extract_all_comments,
    get_comments_for_paragraph,
)
from word_document_server.core.comment_writer import add_comment_to_doc
from word_document_server.core.styles import get_style_by_name
from word_document_server.core.tables import set_cell_shading
from word_document_server.core.tracked_changes import (
    accept_tracked_changes_in_doc,
    list_tracked_changes_in_doc,
    reject_tracked_changes_in_doc,
    track_replace_in_doc,
)
from word_document_server.tools import (
    comment_tools,
    content_tools,
    format_tools,
    layout_tools,
)
from word_document_server.utils.document_utils import (
    find_and_replace_text,
    get_effective_text,
    replace_block_between_manual_anchors,
)

VML_NS = "urn:schemas-microsoft-com:vml"
W10_NS = "urn:schemas-microsoft-com:office:word"


def _run_props(paragraph):
    """Return list of (text, dict_of_props) for every w:r in the paragraph."""
    result = []
    for r_el in paragraph._p.iter(qn('w:r')):
        run = Run(r_el, paragraph)
        font = run.font
        rgb = font.color.rgb if font.color is not None else None
        result.append((run.text, {
            'bold': run.bold,
            'italic': run.italic,
            'underline': run.underline,
            'strike': font.strike,
            'highlight': font.highlight_color,
            'superscript': font.superscript,
            'subscript': font.subscript,
            'color': str(rgb) if rgb is not None else None,
            'size': font.size.pt if font.size is not None else None,
            'name': font.name,
        }))
    return result


class TempDirMixin:
    def setUp(self):
        os.makedirs('/tmp/opencode', exist_ok=True)
        self.tmpdir = tempfile.mkdtemp(prefix='word_batch1_', dir='/tmp/opencode')

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def path(self, name='test.docx'):
        return os.path.join(self.tmpdir, name)


class TestCreateCustomStyle(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_create_and_update_style(self):
        fn = self.path()
        Document().save(fn)

        res = await format_tools.create_custom_style(
            fn, 'MyStyle', bold=True, italic=True, font_size=14,
            font_name='Arial', color='red', base_style='Normal')
        self.assertIn('created successfully', res)

        doc = Document(fn)
        style = get_style_by_name(doc, 'MyStyle')
        self.assertIsNotNone(style)
        self.assertTrue(style.font.bold)
        self.assertTrue(style.font.italic)
        self.assertAlmostEqual(style.font.size.pt, 14)
        self.assertEqual(style.font.name, 'Arial')
        self.assertEqual(str(style.font.color.rgb), 'FF0000')
        self.assertEqual(style.base_style.name, 'Normal')

        # Second call updates in place (no duplicate style) and accepts hex.
        res = await format_tools.create_custom_style(
            fn, 'MyStyle', italic=False, color='#00ff00')
        self.assertIn('created successfully', res)
        doc = Document(fn)
        same_named = [s for s in doc.styles if s.name == 'MyStyle']
        self.assertEqual(len(same_named), 1)
        style = same_named[0]
        self.assertTrue(style.font.bold)       # untouched
        self.assertFalse(style.font.italic)    # updated
        self.assertEqual(str(style.font.color.rgb), '00FF00')
        self.assertAlmostEqual(style.font.size.pt, 14)


class TestFormatText(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_format_across_runs_preserves_structure(self):
        fn = self.path()
        doc = Document()
        p = doc.add_paragraph()
        r1 = p.add_run('Hello ')
        r1.bold = True
        r2 = p.add_run('world')
        r2.italic = True
        p.add_run('!')
        # A hyperlink after the paragraph text must survive untouched.
        p._p.append(parse_xml(
            f'<w:hyperlink {nsdecls("w")} w:anchor="target">'
            f'<w:r><w:t>link</w:t></w:r></w:hyperlink>'
        ))
        doc.save(fn)

        # Effective text: "Hello world!link". Format "lo wor" (3..9).
        res = await format_tools.format_text(
            fn, 0, 3, 9, bold=True, color='blue', highlight='yellow',
            strike=True, underline=True)
        self.assertIn('formatted successfully', res)

        doc = Document(fn)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'Hello world!link')
        props = _run_props(p)
        texts = [t for t, _ in props]
        self.assertEqual(texts, ['Hel', 'lo ', 'wor', 'ld', '!', 'link'])

        d = dict(props)
        self.assertEqual(d['Hel']['bold'], True)
        self.assertIsNone(d['Hel']['highlight'])
        # Target pieces keep original bold/italic AND get new props.
        self.assertEqual(d['lo ']['bold'], True)
        self.assertEqual(d['lo ']['highlight'].name, 'YELLOW')
        self.assertTrue(d['lo ']['strike'])
        self.assertEqual(d['lo ']['color'], '0000FF')
        self.assertTrue(d['lo ']['underline'])
        self.assertEqual(d['wor']['italic'], True)
        self.assertEqual(d['wor']['highlight'].name, 'YELLOW')
        self.assertTrue(d['wor']['strike'])
        # After text keeps italic but is not highlighted.
        self.assertEqual(d['ld']['italic'], True)
        self.assertIsNone(d['ld']['highlight'])
        self.assertIsNone(d['ld']['strike'])
        # Hyperlink wrapper and run are intact.
        hyperlink = p._p.find(qn('w:hyperlink'))
        self.assertIsNotNone(hyperlink)
        self.assertEqual(hyperlink.find(qn('w:r')).find(qn('w:t')).text, 'link')
        self.assertIsNone(hyperlink.find(qn('w:r')).find(qn('w:rPr')))

    async def test_clear_props_superscript_subscript(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('abcdef')
        doc.save(fn)

        self.assertIn('formatted', await format_tools.format_text(
            fn, 0, 1, 3, subscript=True))
        self.assertIn('formatted', await format_tools.format_text(
            fn, 0, 3, 5, superscript=True))

        doc = Document(fn)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'abcdef')
        d = dict(_run_props(p))
        self.assertTrue(d['bc']['subscript'])
        self.assertTrue(d['de']['superscript'])
        self.assertEqual([t for t, _ in _run_props(p)], ['a', 'bc', 'de', 'f'])

        # False clears vertAlign (both orders), bold=False clears bold.
        self.assertIn('formatted', await format_tools.format_text(
            fn, 0, 0, 6, superscript=False, subscript=False))
        doc = Document(fn)
        d = dict(_run_props(doc.paragraphs[0]))
        self.assertFalse(d['bc']['subscript'])
        self.assertFalse(d['de']['superscript'])

        # Validation errors do not modify the file.
        res = await format_tools.format_text(fn, 0, 0, 2, highlight='sparkly')
        self.assertIn('Invalid highlight', res)
        res = await format_tools.format_text(fn, 0, 0, 2, color='notacolor')
        self.assertIn('Invalid color', res)

    async def test_format_text_with_tracked_changes_and_movefrom(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('The quick brown fox')
        doc.save(fn)
        r = track_replace_in_doc(fn, 'quick', 'slow')
        self.assertTrue(r['success'], r)

        # Effective text: "The slow brown fox"; format "ow bro" (6..12).
        res = await format_tools.format_text(
            fn, 0, 6, 12, bold=True, highlight='green')
        self.assertIn('formatted successfully', res)

        doc = Document(fn)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'The slow brown fox')
        del_texts = [e.text for e in p._p.iter(qn('w:delText'))]
        self.assertEqual(del_texts, ['quick'])
        self.assertEqual(len(list(p._p.iter(qn('w:ins')))), 1)

        highlighted = ''
        for r_el in p._p.iter(qn('w:r')):
            run = Run(r_el, p)
            if run.font.highlight_color is not None:
                # OOXML highlight val="green" is read back as BRIGHT_GREEN.
                self.assertEqual(run.font.highlight_color.name, 'BRIGHT_GREEN')
                self.assertTrue(run.bold)
                highlighted += run.text
        self.assertEqual(highlighted, 'ow bro')
        # Non-target text did not get bold/highlight.
        first_run = Run(next(p._p.iter(qn('w:r'))), p)
        self.assertEqual(first_run.text, 'The ')
        self.assertIsNone(first_run.font.highlight_color)

        # Text inside w:moveFrom is skipped by format_text.
        fn2 = self.path('moved.docx')
        doc = Document()
        p = doc.add_paragraph()
        p._p.append(parse_xml(
            f'<w:moveFrom {nsdecls("w")} w:id="1" w:author="A" '
            f'w:date="2020-01-01T00:00:00Z"><w:r><w:t>moved</w:t></w:r></w:moveFrom>'
        ))
        p._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:t xml:space="preserve">keep</w:t></w:r>'))
        doc.save(fn2)
        res = await format_tools.format_text(fn2, 0, 0, 4, bold=True)
        self.assertIn('formatted successfully', res)
        doc = Document(fn2)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'keep')
        moved_run = next(p._p.find(qn('w:moveFrom')).iter(qn('w:r')))
        self.assertIsNone(moved_run.find(qn('w:rPr')))
        keep_run = [r for r in p._p.findall(qn('w:r'))][-1]
        self.assertIsNotNone(keep_run.find(qn('w:rPr')).find(qn('w:b')))


class TestSearchAndReplace(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_replace_across_runs_and_preserve_formatting(self):
        fn = self.path()
        doc = Document()
        p = doc.add_paragraph()
        r1 = p.add_run('Hel')
        r1.bold = True
        p.add_run('lo world')
        doc.save(fn)

        res = await content_tools.search_and_replace(fn, 'Hello', 'Hi')
        self.assertIn('Replaced 1 occurrence', res)
        doc = Document(fn)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'Hi world')
        runs = p.runs
        self.assertEqual([r.text for r in runs], ['Hi', ' world'])
        self.assertTrue(runs[0].bold)
        self.assertIsNone(runs[1].bold)

    def test_multiple_occurrences_and_growing_replacement(self):
        doc = Document()
        p = doc.add_paragraph()
        for chunk in ('a', 'bc', 'ab', 'c'):
            p.add_run(chunk)
        count = find_and_replace_text(doc, 'abc', 'X')
        self.assertEqual(count, 2)
        self.assertEqual(get_effective_text(p), 'XX')

        doc2 = Document()
        p2 = doc2.add_paragraph('aaa')
        # Replacement contains old text: never re-replaced, no loop.
        count = find_and_replace_text(doc2, 'a', 'aa')
        self.assertEqual(count, 3)
        self.assertEqual(get_effective_text(p2), 'aaaaaa')

    async def test_toc_skipped_and_tables_and_tracked_deleted_text(self):
        fn = self.path()
        doc = Document()
        toc_style = doc.styles.add_style('TOC 1', WD_STYLE_TYPE.PARAGRAPH)
        p_toc = doc.add_paragraph('Entry text', style=toc_style)
        p_body = doc.add_paragraph('Entry text')
        table = doc.add_table(rows=1, cols=2)
        cell_p = table.cell(0, 0).paragraphs[0]
        cell_p.add_run('Ent')
        cell_p.add_run('ry text')
        table.cell(0, 1).text = 'untouched'
        doc.save(fn)

        res = await content_tools.search_and_replace(fn, 'Entry text', 'New text')
        self.assertIn('Replaced 2 occurrence', res)
        doc = Document(fn)
        self.assertEqual(doc.paragraphs[0].text, 'Entry text')  # TOC skipped
        self.assertEqual(doc.paragraphs[1].text, 'New text')
        self.assertEqual(doc.tables[0].cell(0, 0).text, 'New text')

        # Tracked deletion text must not be matched.
        fn2 = self.path('tracked.docx')
        doc = Document()
        doc.add_paragraph('quick slow')
        doc.save(fn2)
        self.assertTrue(track_replace_in_doc(fn2, 'quick', 'slow')['success'])
        res = await content_tools.search_and_replace(fn2, 'quick', 'QUICK')
        self.assertIn('No occurrences', res)
        res = await content_tools.search_and_replace(fn2, 'slow', 'fast')
        self.assertIn('Replaced 2 occurrence', res)
        doc = Document(fn2)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'fast fast')
        self.assertEqual([e.text for e in p._p.iter(qn('w:delText'))], ['quick'])

    async def test_empty_search_rejected(self):
        fn = self.path()
        Document().save(fn)
        res = await content_tools.search_and_replace(fn, '', 'x')
        self.assertIn('cannot be empty', res)


class TestTrackedChanges(TempDirMixin, unittest.TestCase):
    def _make_doc(self, text='foo bar foo'):
        fn = self.path()
        doc = Document()
        doc.add_paragraph(text)
        doc.save(fn)
        return fn

    def test_replace_terminates_and_handles_all_occurrences(self):
        for new_text in ('foofoo', 'foo'):
            fn = self._make_doc()
            res = track_replace_in_doc(fn, 'foo', new_text)
            self.assertTrue(res['success'], res)
            self.assertEqual(res['replacements'], 2)

            doc = Document(fn)
            p = doc.paragraphs[0]
            expected = f'{new_text} bar {new_text}'
            self.assertEqual(get_effective_text(p), expected)
            self.assertEqual([e.text for e in p._p.iter(qn('w:delText'))],
                             ['foo', 'foo'])
            listed = list_tracked_changes_in_doc(fn)
            self.assertEqual(listed['total_deletions'], 2)
            self.assertEqual(listed['total_insertions'], 2)

            # Accept -> only new text; reject -> original restored.
            fn_accept = self.path(f'accept_{len(new_text)}.docx')
            fn_reject = self.path(f'reject_{len(new_text)}.docx')
            shutil.copy(fn, fn_accept)
            shutil.copy(fn, fn_reject)
            accept_tracked_changes_in_doc(fn_accept)
            self.assertEqual(get_effective_text(Document(fn_accept).paragraphs[0]),
                             expected)
            reject_tracked_changes_in_doc(fn_reject)
            self.assertEqual(get_effective_text(Document(fn_reject).paragraphs[0]),
                             'foo bar foo')

    def test_accept_then_reject_on_copies(self):
        fn = self._make_doc('one two one')
        self.assertTrue(track_replace_in_doc(fn, 'one', '1')['success'])
        fn_accept = self.path('accept.docx')
        fn_reject = self.path('reject.docx')
        shutil.copy(fn, fn_accept)
        shutil.copy(fn, fn_reject)
        accept_tracked_changes_in_doc(fn_accept)
        reject_tracked_changes_in_doc(fn_reject)
        self.assertEqual(get_effective_text(Document(fn_accept).paragraphs[0]),
                         '1 two 1')
        self.assertEqual(get_effective_text(Document(fn_reject).paragraphs[0]),
                         'one two one')

    def test_formatting_preserved_across_runs(self):
        fn = self.path()
        doc = Document()
        p = doc.add_paragraph()
        r1 = p.add_run('AB')
        r1.bold = True
        r2 = p.add_run('C tail')
        r2.italic = True
        doc.save(fn)
        res = track_replace_in_doc(fn, 'ABC', 'NEW')
        self.assertTrue(res['success'], res)
        doc = Document(fn)
        p = doc.paragraphs[0]
        self.assertEqual(get_effective_text(p), 'NEW tail')
        del_el = p._p.find(qn('w:del'))
        self.assertIsNotNone(del_el)
        self.assertEqual(''.join(t.text for t in del_el.iter(qn('w:delText'))), 'ABC')
        ins_run = p._p.find(qn('w:ins')).find(qn('w:r'))
        self.assertEqual(ins_run.find(qn('w:t')).text, 'NEW')
        self.assertIsNotNone(ins_run.find(qn('w:rPr')).find(qn('w:b')))
        # " tail" stays italic and outside tracked changes.
        tail_run = [r for r in p.runs if r.text == ' tail'][0]
        self.assertTrue(tail_run.italic)

    def test_missing_text_and_delete_ignore_deleted_runs(self):
        fn = self._make_doc('hello world')
        res = track_replace_in_doc(fn, 'missing', 'x')
        self.assertFalse(res['success'])
        self.assertIn('Text not found', res['error'])
        self.assertTrue(track_replace_in_doc(fn, 'hello', 'hi')['success'])
        # The old word now lives only in w:delText, so a second replace fails.
        res = track_replace_in_doc(fn, 'hello', 'x')
        self.assertFalse(res['success'])
        self.assertEqual(get_effective_text(Document(fn).paragraphs[0]),
                         'hi world')


class TestComments(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_comment_locations_and_tools(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('Intro paragraph')
        doc.add_paragraph('This is important text here')
        doc.add_paragraph('End paragraph')
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = 'Cell target words'
        doc.save(fn)

        r = add_comment_to_doc(fn, 'important', 'Check this', 'Reviewer', 'RV')
        self.assertTrue(r['success'], r)
        r = add_comment_to_doc(fn, 'Cell target', 'Table note', 'Reviewer', 'RV')
        self.assertTrue(r['success'], r)

        doc = Document(fn)
        comments = extract_all_comments(doc)
        self.assertEqual(len(comments), 2)
        by_text = {c['text']: c for c in comments}

        c1 = by_text['Check this']
        self.assertEqual(c1['paragraph_index'], 1)
        self.assertFalse(c1['in_table'])
        self.assertEqual(c1['reference_text'], 'important')
        self.assertEqual(c1['author'], 'Reviewer')

        c2 = by_text['Table note']
        self.assertIsNone(c2['paragraph_index'])
        self.assertTrue(c2['in_table'])
        self.assertEqual(c2.get('table_index'), 0)
        self.assertEqual(c2['reference_text'], 'Cell target')

        self.assertEqual(len(get_comments_for_paragraph(comments, 1)), 1)
        self.assertEqual(len(get_comments_for_paragraph(comments, 0)), 0)

        payload = json.loads(await comment_tools.get_comments_for_paragraph(fn, 1))
        self.assertTrue(payload['success'])
        self.assertEqual(payload['total_comments'], 1)
        self.assertEqual(payload['comments'][0]['text'], 'Check this')
        self.assertEqual(payload['comments'][0]['reference_text'], 'important')

        payload = json.loads(await comment_tools.get_all_comments(fn))
        self.assertTrue(payload['success'])
        self.assertEqual(payload['total_comments'], 2)

        payload = json.loads(await comment_tools.get_comments_by_author(fn, 'Reviewer'))
        self.assertEqual(payload['total_comments'], 2)


class TestTables(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_format_table_shading(self):
        fn = self.path()
        doc = Document()
        table = doc.add_table(rows=2, cols=2)
        for i in range(2):
            for j in range(2):
                table.cell(i, j).text = f'r{i}c{j}'
        doc.save(fn)

        res = await format_tools.format_table(
            fn, 0, has_header_row=True, border_style='single',
            shading=[['yellow', '#00ff00'], ['FF0000', 'blue']])
        self.assertIn('formatted successfully', res)

        doc = Document(fn)
        table = doc.tables[0]
        expected = [['FFFF00', '00FF00'], ['FF0000', '0000FF']]
        for i in range(2):
            for j in range(2):
                tcPr = table.cell(i, j)._tc.tcPr
                shds = tcPr.findall(qn('w:shd'))
                self.assertEqual(len(shds), 1)
                self.assertEqual(shds[0].get(qn('w:fill')), expected[i][j])
        # Header row bolded.
        self.assertTrue(all(r.bold for r in table.cell(0, 0).paragraphs[0].runs))
        # Border applied.
        borders = table.cell(0, 0)._tc.tcPr.find(qn('w:tcBorders'))
        self.assertIsNotNone(borders)

        # Backward-compatible flat list: colors for the first row only.
        res = await format_tools.format_table(fn, 0, shading=['red', 'red'])
        self.assertIn('formatted successfully', res)
        doc = Document(fn)
        table = doc.tables[0]
        for j in range(2):
            self.assertEqual(
                table.cell(0, j)._tc.tcPr.find(qn('w:shd')).get(qn('w:fill')),
                'FF0000')

        # Invalid color yields a clear error and leaves the file untouched.
        res = await format_tools.format_table(fn, 0, shading=[['notacolor']])
        self.assertIn('Invalid cell shading color', res)

    def test_set_cell_shading_rgbcolor_and_invalid(self):
        doc = Document()
        table = doc.add_table(rows=1, cols=1)
        cell = table.cell(0, 0)
        self.assertTrue(set_cell_shading(cell, RGBColor(0x12, 0x34, 0x56)))
        shd = cell._tc.tcPr.find(qn('w:shd'))
        self.assertEqual(shd.get(qn('w:fill')), '123456')
        self.assertFalse(set_cell_shading(cell, 'notacolor'))
        self.assertFalse(set_cell_shading(cell, '#12'))
        self.assertTrue(set_cell_shading(cell, 'yellow', pattern='solid'))
        shd = cell._tc.tcPr.find(qn('w:shd'))
        self.assertEqual(shd.get(qn('w:fill')), 'FFFF00')
        self.assertEqual(shd.get(qn('w:val')), 'solid')


class TestAnchors(TempDirMixin, unittest.TestCase):
    def test_replace_between_explicit_anchors_removes_tables(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('START')
        doc.add_paragraph('old one')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'old table'
        doc.add_paragraph('old two')
        doc.add_paragraph('END')
        doc.add_paragraph('tail')
        doc.save(fn)

        res = replace_block_between_manual_anchors(
            fn, 'START', ['new 1', 'new 2'], end_anchor_text='END')
        self.assertIn('Replaced content', res)
        doc = Document(fn)
        self.assertEqual([p.text for p in doc.paragraphs],
                         ['START', 'new 1', 'new 2', 'END', 'tail'])
        self.assertEqual(len(doc.tables), 0)
        self.assertEqual(len(doc.sections), 1)

    def test_heuristic_end_at_heading_or_bold(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('START')
        doc.add_paragraph('old')
        doc.add_heading('Next Chapter', level=1)
        doc.add_paragraph('keep')
        doc.save(fn)
        res = replace_block_between_manual_anchors(
            fn, 'START', ['new'], new_paragraph_style='Normal')
        self.assertIn('Replaced content', res)
        doc = Document(fn)
        self.assertEqual([p.text for p in doc.paragraphs],
                         ['START', 'new', 'Next Chapter', 'keep'])

        fn2 = self.path('bold.docx')
        doc = Document()
        doc.add_paragraph('START')
        doc.add_paragraph('old')
        p = doc.add_paragraph()
        r = p.add_run('Bold stop')
        r.bold = True
        doc.add_paragraph('keep')
        doc.save(fn2)
        res = replace_block_between_manual_anchors(fn2, 'START', ['new'])
        self.assertIn('Replaced content', res)
        doc = Document(fn2)
        self.assertEqual([p.text for p in doc.paragraphs],
                         ['START', 'new', 'Bold stop', 'keep'])

    def test_remove_until_end_keeps_sectpr_and_match_fn(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('START')
        doc.add_paragraph('old1')
        doc.add_paragraph('old2')
        doc.save(fn)
        res = replace_block_between_manual_anchors(fn, 'START', ['only'])
        self.assertIn('Replaced content', res)
        doc = Document(fn)
        self.assertEqual([p.text for p in doc.paragraphs], ['START', 'only'])
        self.assertEqual(len(doc.sections), 1)
        self.assertEqual(doc.sections[0].page_width, Document().sections[0].page_width)

        # Regex match_fn applies to both anchors.
        fn2 = self.path('regex.docx')
        doc = Document()
        doc.add_paragraph('Chapter 1: Intro')
        doc.add_paragraph('old')
        doc.add_paragraph('Chapter 2: Next')
        doc.add_paragraph('tail')
        doc.save(fn2)
        res = replace_block_between_manual_anchors(
            fn2, 'unused', ['new'], end_anchor_text='also-unused',
            match_fn=r'^Chapter [12]:')
        self.assertIn('Replaced content', res)
        doc = Document(fn2)
        self.assertEqual([p.text for p in doc.paragraphs],
                         ['Chapter 1: Intro', 'new', 'Chapter 2: Next', 'tail'])

        # Callable match_fn with is_end flag.
        fn3 = self.path('callable.docx')
        doc = Document()
        doc.add_paragraph('Begin')
        doc.add_paragraph('old')
        doc.add_paragraph('Finish')
        doc.add_paragraph('tail')
        doc.save(fn3)

        def matcher(text, el, is_end=False):
            return text == ('Finish' if is_end else 'Begin')

        res = replace_block_between_manual_anchors(
            fn3, 'Begin', ['new'], end_anchor_text='Finish', match_fn=matcher)
        self.assertIn('Replaced content', res)
        doc = Document(fn3)
        self.assertEqual([p.text for p in doc.paragraphs],
                         ['Begin', 'new', 'Finish', 'tail'])

        # Errors.
        self.assertIn('not found', replace_block_between_manual_anchors(
            fn3, 'NOPE', ['x']))
        self.assertIn('Invalid match_fn regex', replace_block_between_manual_anchors(
            fn3, 'Begin', ['x'], match_fn='(['))
        self.assertIn('not found', replace_block_between_manual_anchors(
            fn3, 'Begin', ['x'], new_paragraph_style='NoSuchStyle'))


class TestTOC(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_real_toc_field_inserted_non_destructively(self):
        fn = self.path()
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = 'Header text'
        doc.add_heading('Chapter One', level=1)
        doc.add_paragraph('Body text')
        doc.add_heading('Section A', level=2)
        doc.add_paragraph('More body')
        doc.add_table(rows=1, cols=1).cell(0, 0).text = 'Cell'
        doc.save(fn)

        res = await content_tools.add_table_of_contents(
            fn, title='Contents', max_level=2)
        self.assertIn('Table of contents field added', res)
        self.assertIn('2 heading(s)', res)

        doc = Document(fn)
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(texts[0], 'Contents')
        # Original content preserved after the TOC + page break.
        self.assertIn('Chapter One', texts)
        self.assertIn('Body text', texts)
        self.assertIn('Section A', texts)
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'Header text')
        self.assertEqual(doc.sections[0].header.paragraphs[0].text, 'Header text')

        toc_p = doc.paragraphs[1]._p
        fld_types = [el.get(qn('w:fldCharType'))
                     for el in toc_p.iter(qn('w:fldChar'))]
        self.assertEqual(fld_types, ['begin', 'separate', 'end'])
        instr = ''.join(el.text or '' for el in toc_p.iter(qn('w:instrText')))
        self.assertRegex(instr, r'TOC\s+\\o\s+"1-2"\s+\\h\s+\\z\s+\\u')

        break_p = doc.paragraphs[2]._p
        br = break_p.find('.//' + qn('w:br'))
        self.assertIsNotNone(br)
        self.assertEqual(br.get(qn('w:type')), 'page')

        settings_el = doc.settings.element
        uf = settings_el.find(qn('w:updateFields'))
        self.assertIsNotNone(uf)
        self.assertEqual(uf.get(qn('w:val')), 'true')

        # Second call does not duplicate the field.
        res = await content_tools.add_table_of_contents(fn)
        self.assertIn('already contains', res)

        # No headings -> nothing created.
        fn2 = self.path('noheads.docx')
        doc = Document()
        doc.add_paragraph('just text')
        doc.save(fn2)
        res = await content_tools.add_table_of_contents(fn2)
        self.assertIn('No headings found', res)
        self.assertEqual(len(Document(fn2).paragraphs), 1)


class TestWatermark(TempDirMixin, unittest.IsolatedAsyncioTestCase):
    async def test_watermark_xml_escaping_and_replacement(self):
        fn = self.path()
        doc = Document()
        doc.add_paragraph('Hello')
        doc.save(fn)

        text = 'DRAFT & "Test" <x>'
        res = json.loads(await layout_tools.add_watermark(
            fn, text=text, font_size=60, font_color='#ff0000',
            rotation=-30, section_index=0))
        self.assertTrue(res['success'], res)
        self.assertEqual(res['color'], 'FF0000')

        doc = Document(fn)
        header = doc.sections[0].header
        shape = header._element.find(f'.//{{{VML_NS}}}shape')
        self.assertIsNotNone(shape)
        self.assertTrue(shape.get('id').startswith('PowerPlusWaterMarkObject'))
        self.assertEqual(shape.get('fillcolor'), '#FF0000')
        self.assertIn('rotation:-30', shape.get('style'))
        textpath = shape.find(f'{{{VML_NS}}}textpath')
        self.assertEqual(textpath.get('string'), text)
        self.assertIn('font-size:60pt', textpath.get('style'))
        wrap = shape.find(f'{{{W10_NS}}}wrap')
        self.assertIsNotNone(wrap)
        self.assertEqual(wrap.get('anchorx'), 'margin')

        # The saved header part is well-formed and declares the VML prefixes.
        with zipfile.ZipFile(fn) as zf:
            header_xml = zf.read('word/header1.xml').decode('utf-8')
        self.assertIn('xmlns:v="urn:schemas-microsoft-com:vml"', header_xml)
        self.assertIn('DRAFT &amp; &quot;Test&quot; &lt;x&gt;', header_xml)

        # Re-adding replaces the previous watermark instead of stacking.
        res = json.loads(await layout_tools.add_watermark(fn, text='SECOND'))
        self.assertTrue(res['success'], res)
        doc = Document(fn)
        shapes = doc.sections[0].header._element.findall(
            f'.//{{{VML_NS}}}shape')
        self.assertEqual(len(shapes), 1)
        self.assertEqual(shapes[0].find(f'{{{VML_NS}}}textpath').get('string'),
                         'SECOND')

        # Validation errors.
        res = json.loads(await layout_tools.add_watermark(fn, text='X', font_color='zzz'))
        self.assertIn('error', res)
        res = json.loads(await layout_tools.add_watermark(fn, text='   '))
        self.assertIn('error', res)
        res = await layout_tools.add_watermark(fn, text='X', section_index=5)
        self.assertIn('does not exist', res)


if __name__ == '__main__':
    unittest.main()
