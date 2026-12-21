# Local patches

This fork is based on [ykarapazar/word-mcp-live](https://github.com/ykarapazar/word-mcp-live)
`1.6.22` (packaged locally as `1.6.22.post1`). The first four fixes are kept
deliberately small; the later batches extend unreliable tools in place while
keeping the existing MCP tool names and signatures compatible.

## 1. UTF-8 tool output (`ensure_ascii=False`)

`json.dumps()` was called without `ensure_ascii=False` in every tool that
returns JSON. Cyrillic text was serialised as `\uXXXX` escapes, which roughly
doubled the token cost of `get_document_outline`.

* `word_document_server/tools/document_tools.py`
* `word_document_server/tools/extended_document_tools.py`
* `word_document_server/tools/comment_tools.py`
* `word_document_server/tools/comment_write_tools.py`
* `word_document_server/tools/layout_tools.py`
* `word_document_server/tools/hyperlink_tools.py`
* `word_document_server/tools/tracked_changes_tools.py`

Measured on a 2 259-word Russian document:

| tool | before | after |
|---|---:|---:|
| `get_document_outline` | 24 432 tokens | 13 971 tokens (**-43 %**) |
| `get_document_text` | 8 631 tokens | 8 631 tokens |
| `get_document_info` | 116 tokens | 116 tokens |

## 2. No duplicate heading styles

`ensure_heading_style()` used `doc.styles["Heading 1"]`. python-docx maps that
UI name to the internal name `heading 1`, so documents that store the style as
`Heading 1` (LibreOffice, older Word) raised `KeyError`. The fallback then
created a second, conflicting style: 202 styles became 211 after a single
`add_heading` call.

`core/styles.py` now resolves styles by their raw `w:name` through
`get_style_by_name()` and reuses the existing style. `content_tools.py` applies
the paragraph style directly instead of calling `doc.add_heading()`.

Result: styles stay at 202, only `Heading 1` exists.

## 3. Hide `word_live_*` tools on unsupported platforms

The 45 `word_live_*` / `word_screen_capture` tools drive Microsoft Word via COM
(Windows) or JXA (macOS). On Linux they cannot work, but they were still
advertised, costing schema tokens and inviting failed calls.

`run_server()` now removes them from the catalog when `sys.platform` is neither
`win32` nor `darwin`.

Result on Linux: 125 registered tools -> 80 available tools (75 before the
footnote/endnote additions in section 6).

## 4. `FutureWarning` in tracked changes

`after_rpr or rpr` truth-tests an lxml element, which lxml deprecates. Replaced
with an explicit `is not None` check in `core/tracked_changes.py`.

## 5. Formatting, text and structure tools

* **`create_custom_style`** now really creates or updates a paragraph style.
  It resolves existing styles by raw `w:name` instead of the broken
  `get_by_id()` call, applies bold/italic/size/name/color, base style and
  paragraph alignment/spacing, and updates the existing style on repeat calls
  instead of silently falling back to `Normal`.
* **`format_text`** now works on paragraph runs at the OOXML level. It splits
  only the runs overlapping `[start_pos, end_pos)` and leaves the rest of the
  paragraph intact, including mixed run formatting, hyperlinks, tracked-change
  wrappers and other inline elements. Text inside `w:moveFrom` is ignored.
  Added `highlight`, `strike`, `superscript` and `subscript`; color accepts
  named colors, 6-digit hex and `#`/3-digit hex. `False` clears the
  corresponding boolean property. Run properties are kept in schema order.
* **`search_and_replace`** matches across run boundaries and inside tables,
  replaces all occurrences on a snapshot (so replacements containing the
  search text cannot loop or be re-replaced), preserves surrounding run
  formatting/wrappers, skips TOC styles, and rejects empty search text.
* **Tracked changes:** `track_replace` uses the same snapshot/right-to-left
  strategy and preserves per-run formatting. It no longer hangs when
  `new_text` contains `old_text` or equals it, handles all occurrences, and
  ignores runs already inside `w:del`/`w:moveFrom`. `track_delete` and
  `track_insert` use the same effective-text rules. `old_text` must be
  non-empty.
* **Comments:** read tools now populate comment anchor metadata from
  `commentRangeStart`/`commentRangeEnd`/`commentReference`: top-level
  `paragraph_index`, `in_table`, `table_index` and `reference_text`.
  `get_comments_for_paragraph` therefore works for server-added comments too.
* **Tables:** `format_table(shading=...)` accepts a real 2D row/column color
  matrix (named colors and hex), with a flat list kept as a backward-compatible
  first-row shorthand. `set_cell_shading` accepts named/hex colors and
  `RGBColor` objects and inserts `w:shd` in schema order. Invalid colors
  return a clear error without saving partial changes.
* **`replace_block_between_manual_anchors`** compares OOXML tags correctly,
  removes paragraphs and tables between anchors, preserves `sectPr` when
  clearing to the end, supports explicit end anchors, `match_fn` as a regex
  string or callable, and `new_paragraph_style` validation. Without an explicit
  end anchor it stops at the next heading or visually distinct/bold paragraph.
* **`add_table_of_contents`** inserts a real Word `TOC \o "1-N" \h \z \u`
  complex field at the top of the document plus an optional title and page
  break. It no longer rebuilds the file from plain paragraph text, so existing
  content, tables, images, headers and footers survive. `w:updateFields` is
  set to `true`; a second call is a no-op. (Word refreshes the field on open
  or with F9.)
* **`add_watermark`** writes a well-formed VML watermark shape into the section
  header with local namespace declarations instead of failing on an unknown
  `v` prefix. Text is XML-escaped, colors are validated/normalized, and a
  second call replaces the previous watermark instead of stacking shapes.

## 6. Real footnotes and endnotes

`core/footnotes.py` now edits OOXML note parts directly instead of appending
visible superscript lookalikes:

* Real `word/footnotes.xml` and `word/endnotes.xml` parts, content-type
  overrides, document relationships, separator/continuation notes (IDs `-1`
  and `0`), `FootnoteReference`/`FootnoteText` and
  `EndnoteReference`/`EndnoteText` styles, and `w:footnoteRef`/`w:endnoteRef`
  markers. Content IDs start at 2.
* `add_footnote_after_text` / `add_footnote_before_text` insert the reference
  at the exact substring position, splitting runs when necessary and keeping
  formatting. `add_footnote_enhanced`, `add_footnote_to_document`,
  `add_footnote_robust` (and the corresponding endnote tools) place notes at
  paragraph end; paragraph indices count all body/table paragraphs. Cyrillic
  and XML-special characters are preserved as valid XML.
* All add/delete variants support `output_filename` where exposed (copy then
  modify; source untouched). `add_footnote_robust`/`add_endnote_robust` also
  accept `output_filename`.
* New real-endnote MCP tools: `add_endnote_robust`,
  `validate_document_endnotes`, `delete_endnote_from_document`,
  `delete_endnote_robust`; `add_endnote_to_document` now adds a real endnote
  and accepts optional `output_filename`.
* `delete_footnote_robust`/`delete_endnote_robust` remove references and note
  definitions by ID or nearby text and optionally clean orphaned definitions;
  `delete_*_from_document` are the plain-text variants with `output_filename`.
* `validate_document_footnotes`/`validate_document_endnotes` check reference
  vs content counts, duplicate IDs, orphans, missing references/styles, note
  part presence, content-type overrides and relationships.
* `customize_footnote_style` now changes real numbering (`numFmt`/`numStart`
  in `settings.xml` and each `sectPr`'s `footnotePr`) and applies font
  name/size to the `FootnoteText` style. Legacy visible superscript markers
  are still handled as a fallback.
* New `convert_footnotes_to_endnotes_in_document` converts all real footnotes
  to endnotes: renames references/styles/markers, assigns unique endnote IDs,
  keeps existing endnotes, moves numbering properties from `footnotePr` to
  `endnotePr` in settings and section properties, removes the old footnotes
  part, relationship and content-type override, and updates `styles.xml`.

## 7. Protection, encryption and signatures

* `protect_document` performs real Office password encryption via
  `msoffcrypto`; `unprotect_document` decrypts it (restoring the original
  encrypted bytes if decryption fails). Wrong passwords are reported as
  `Incorrect password`.
* `add_restricted_editing` writes a real enforced `w:documentProtection`
  (`edit="readOnly"`, password hash/salt/spin count) into `word/settings.xml`,
  in addition to the editable-section metadata sidecar. It refuses encrypted
  documents.
* `verify_document` handles encrypted files (with or without a password),
  real `w:documentProtection` (verifying password if supplied), and stored
  signatures. For an unprotected document it reports that clearly.
* `unprotect_document` removes a real `w:documentProtection` restriction only
  after verifying the password (and clears restricted metadata), or decrypts
  an encrypted document. Unprotected documents are reported as such.
* `add_digital_signature` adds the visible signature block first, saves, then
  records a SHA-256 hash of the final package contents in the
  `<base>.protection` sidecar (`hash_version: package-v1`; volatile
  `docProps/core.xml` is excluded so an unchanged re-save does not invalidate
  it). `verify_document`/`verify_signature` detect any content modification
  since signing. This is an integrity hash, not an X.509/PKI signature.

## 8. Header/footer preservation and OOXML merging

* `add_header_footer` no longer clears every paragraph in the header/footer.
  It reuses the first plain text paragraph or adds a new one, leaving
  paragraphs containing fields (`PAGE`, `NUMPAGES`, `fldChar`, `fldSimple`)
  and drawings intact. Page numbers added before or after header/footer text
  both survive.
* `merge_documents` delegates to the new `core/merge.py`, which copies body
  elements in document order instead of rebuilding from `paragraph.text` and
  appending tables at the end. It preserves paragraph/run formatting, custom
  styles (imported and conflict-free), numbering/lists (IDs remapped),
  images (stored in the package with relationships remapped), external
  hyperlinks, real footnotes/endnotes (with ID remapping), bookmarks (unique
  IDs) and the first document's section layout, theme and headers/footers.
  Optional page breaks between documents are supported. All source files are
  opened and validated before the target is overwritten, so a missing source
  leaves an existing target untouched and in-place merging works.
* Merge limitations: headers/footers, page size/margins and theme of later
  documents are not merged; comments from later documents are not imported;
  relationships inside footnotes are not remapped.

## Verification

Automated tests are self-contained `unittest` modules (no pytest needed in
the pipx venv):

```bash
PYTHONPATH=. /home/f4l1x/.local/share/pipx/venvs/word-mcp-live/bin/python \
    -m unittest tests.test_batch1 tests.test_batch2
```

* `tests/test_batch1.py` covers formatting/custom styles, cross-run replace,
  tracked changes, comments, tables, anchors, TOC and watermark.
* `tests/test_batch2.py` covers real footnotes/endnotes, conversion/custom
  numbering/validation, protection/encryption/signature, header/footer fields
  and OOXML merge.
* Both modules pass: 40 tests.

Earlier verification against `ББД_24ИС_Фадеев_Дмитрий_Сергеевич_ЛР5.docx`
(338 paragraphs, 15 tables) through the real MCP stdio protocol covered the
base fixes: server starts with live tools removed, reading tools work,
`add_heading` does not duplicate styles, `add_footnote_enhanced` writes
`word/footnotes.xml`, `add_comment` writes `word/comments.xml`, `track_replace`
writes `w:ins`/`w:del` and accept cleans them, and `add_page_numbers` writes a
`PAGE` field.
