# Local patches

This fork is based on [ykarapazar/word-mcp-live](https://github.com/ykarapazar/word-mcp-live)
`1.6.22` and carries four small fixes on top of it. They are intentionally
kept minimal so the branch can be rebased onto upstream releases.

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

Result on Linux: 120 -> 75 tools.

## 4. `FutureWarning` in tracked changes

`after_rpr or rpr` truth-tests an lxml element, which lxml deprecates. Replaced
with an explicit `is not None` check in `core/tracked_changes.py`.

## Verification

Tested against `ББД_24ИС_Фадеев_Дмитрий_Сергеевич_ЛР5.docx` (338 paragraphs,
15 tables) through the real MCP stdio protocol:

* server starts, 75 tools, no live tools
* `get_document_info` / `get_document_outline` / `get_document_text` OK
* `add_heading` — no duplicate style, document reopens
* `add_footnote_enhanced` — `word/footnotes.xml` valid
* `add_comment` — `word/comments.xml` valid
* `track_replace` — `w:ins` / `w:del` written, `accept_tracked_changes` cleans them
* `add_page_numbers` — `PAGE` field in `footer1.xml`
