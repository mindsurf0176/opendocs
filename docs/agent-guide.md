# OpenDocs AI Agent Guide

OpenDocs exposes three agent-native surfaces backed by the exact same offline format engines (`src/formats/*`):

1. **CLI**: `node dist-cli/opendocs.mjs <command>`
2. **MCP Stdio Server**: `node dist-cli/opendocs.mjs mcp`
3. **Live Browser/Tauri Automation Bridge**: `window.__OPENDOCS_AGENT__`

## MCP Tools (14)

| Tool | Purpose |
| --- | --- |
| `opendocs_inspect` | Compact addressable outline (`blocks`, `tables`, `sheets`, `slides`, `pages`) and preserved original features |
| `opendocs_read` | Targeted slice (`markdown` / `json` / `text`, optional `sheet`, `slide`, `page`, `blockIndex`) including PDF body text |
| `opendocs_search` | Search across any format (including PDF body text) and return exact locations (`b:3`, `Sheet1!D5`, `slide:2#1`, `page:1`) |
| `opendocs_edit` | Atomic declarative patch ops (`ops[]`), optional `dryRun`, `outputPath`, `backup`, and `allowLossyOverwrite`; uses `in-place-xml` for surgical DOCX/HWPX/PPTX/XLSX edits and guards against accidental lossy `model-rebuild` overwrites |
| `opendocs_create` | Create a new document (`.docx`, `.hwpx`, `.xlsx`, `.csv`, `.pptx`, `.pdf`, `.md`, `.json`, `.txt`) locally |
| `opendocs_convert` | Universal offline conversion across rich docs (`.docx`/`.hwpx`/`.hwp` -> `.docx`/`.hwpx`/`.pdf`/`.md`/`.html`/`.txt`), spreadsheets (`.xlsx`/`.ods`/`.csv` -> `.xlsx`/`.csv`/`.pdf`/`.md`/`.html`/`.json`/`.docx`/`.hwpx`), presentations (`.pptx` -> `.pdf`/`.md`/`.html`/`.docx`/`.hwpx`), PDF (`.pdf` -> `.md`/`.txt`/`.docx`/`.hwpx` text extraction), and Markdown/Text/JSON (`json` row arrays -> `.xlsx`/`.csv`) |
| `opendocs_diff` | Semantic diff between two document files (including PDF text) |
| `opendocs_validate` | Package/archive integrity (DOCX/HWPX/XLSX) + XLSX formula error check + PDF loadability + JSON syntax check |
| `opendocs_pdf_merge` | Merge multiple PDF files (or mixed Office/Hangul/Markdown/PDF documents when `allowMixed` is `true`) into a single PDF |
| `opendocs_pdf_compress` | Compress a PDF locally using `lossless`, `balanced`, or `compact` presets |
| `opendocs_batch_convert` | Sequentially convert multiple documents to PDF in an output directory |
| `opendocs_pdf_split` | Extract specific 1-based pages (e.g. `"1-2,4"`) into a new PDF |
| `opendocs_pdf_redact` | Detect PII (`rrn`, `phone`, `email`, `card`, `bizno`, `account`, custom terms) and permanently redact matching pages (`dryRun` supported) |
| `opendocs_rollback` | Restore a document from its automatic `.opendocs-history` backup snapshot |

## Declarative Patch Operations (`AgentPatchOp`)

### Rich Documents (DOCX, HWPX, HWP)

For an existing form, start with `inspect`. Copy `summary.revision` and the exact `target` of an unlocked entry in `summary.anchors`. The preview can be truncated. Read the block to confirm the text. An empty paragraph accepts an insertion with `start = end = 0` and `expectedText = ""`.

For a paragraph containing `성명 홍길동 (서명)`, a batch can replace only the name and underline the replacement. Substitute the revision and address returned by the actual file.

```json
[
  {"op":"replace_range","revision":"REV","target":"word/document.xml#0.0","start":3,"end":6,"expectedText":"홍길동","text":"김민수"},
  {"op":"format_range","revision":"REV","target":"word/document.xml#0.0","start":3,"end":6,"expectedText":"김민수","style":{"underline":true}}
]
```

Offsets are zero-based UTF-16 code units. The end is exclusive. Use the same inspected revision throughout a batch and count each range against the preceding operations’ result. A revision mismatch, locked paragraph, invalid boundary or unexpected source text rejects the request. Inspect again after a successful edit. The optional style keys are `bold`, `italic`, `strike`, `underline`, `highlight` (yellow), `color` (#RRGGBB) and `fontSize` (points). Use `false` to clear a flag or `null` to clear an explicit color or size.

Use `edit --dry-run` and review `patchMode`, `diff`, and `validation` first. A formatting-only difference has a location like `block:0:format`. A source XML patch preserves untouched package parts. For an unsupported edit, choose a distinct `--out` path for a rebuilt copy. Supported HWP 5 files save in their original binary format with `patchMode: "native-hwp"`. Use `convert` to export HWPX. Before editing older HWP files, confirm that inspection reports editable anchors.

The app, CLI and MCP lock existing layouts by default. Check `summary.layoutLocked`. The editor verifies changes against the original and fits new text where supported. Read the log for adjustments. Use `--unlock-layout` or `unlockLayout: true` to allow reflow. Overwrite protection for rebuilds still applies. For external verification see [Office and Hancom PDF checks](layout-qa.md).

Existing operations remain available.

- `{ "op": "replace_text", "find": "old", "replace": "new", "all": true }`
- `{ "op": "set_block", "blockIndex": 1, "markdown": "**Updated** paragraph" }`
- `{ "op": "insert_block", "afterIndex": 2, "markdown": "## New Section" }`
- `{ "op": "delete_block", "blockIndex": 4 }`
- `{ "op": "set_table_cell", "tableIndex": 0, "row": 1, "col": 2, "text": "완료" }`
- `{ "op": "add_table_row", "tableIndex": 0, "cells": ["항목3", "개발팀", "완료"] }`
- `{ "op": "set_header", "text": "대외비" }`
- `{ "op": "set_footer", "text": "2026 OpenDocs" }`

### Spreadsheets (XLSX, CSV, XLS -> XLSX)

For an existing XLSX cell, guard its raw value, including any leading formula `=`. Omit `style` for a source patch. Use the top-left address of a merged cell.

- `{"op":"set_cell","sheet":"월별 예산","cell":"B2","expectedValue":"4","value":"5"}`
- `{ "op": "set_cell", "sheet": "월별 예산", "cell": "B2", "value": "5", "style": { "bold": true } }`
- `{ "op": "set_range", "start": "A6", "values": [["신규항목", "2", "50000", "=B6*C6"]] }`
- `{ "op": "merge_cells", "range": "A1:D1" }`
- `{ "op": "add_sheet", "name": "요약" }`

### Presentations (PPTX)

Use the displayed slide number (one-based) and `shapeId` from inspection. A range checks the selected substring. Omitting it checks the entire text. Table row and column indices start at zero.

- `{"op":"set_slide_element","slide":1,"shapeId":"7","range":{"start":3,"end":6},"expectedText":"홍길동","text":"김민수"}`
- `{"op":"set_slide_table_cell","slide":2,"shapeId":"11","row":1,"col":0,"expectedText":"미정","text":"확정"}`
- `{ "op": "replace_text", "slide": 1, "find": "초안", "replace": "최종안" }`
- `{ "op": "set_slide_element", "slide": 1, "elementIndex": 1, "text": "새 제목", "fontSize": 34 }`
- `{ "op": "add_slide", "title": "결론", "body": "• 항목 1\n• 항목 2", "notes": "마무리 멘트" }`
- `{ "op": "set_slide_notes", "slide": 1, "notes": "수정된 발표자 메모" }`
- `{ "op": "set_slide_table_cell", "slide": 2, "elementIndex": 0, "row": 1, "col": 1, "text": "완료" }`
- `{ "op": "delete_slide", "slide": 3 }`

### PDF

Read `summary.editable` and `summary.revision`. Use the exact target and current value. A checked state uses the string `"true"` or `"false"`, a fill takes `#RRGGBB`, and a text field takes one line. The output reports `native-pdf` for direct edits. Unsupported encodings and scanned pages do not expose editable text. Annotation commands add a layer and leave the underlying text searchable.

- `{"op":"pdf_edit_original","target":"p1/6/0","revision":"REV","expectedValue":"Pending","value":"Done"}`
- `{ "op": "pdf_add_text", "page": 1, "x": 0.1, "y": 0.2, "text": "승인 완료", "color": "#DC2626" }`
- `{ "op": "pdf_add_whiteout", "page": 1, "x": 0.1, "y": 0.3, "w": 0.3, "h": 0.04, "text": "수정값" }`
- `{ "op": "pdf_add_highlight", "page": 1, "x": 0.1, "y": 0.25, "w": 0.4, "h": 0.03 }`
- `{ "op": "pdf_add_note", "page": 1, "x": 0.65, "y": 0.15, "text": "검토 필요" }`
- `{ "op": "pdf_rotate_page", "page": 1, "degrees": 90 }`
- `{ "op": "pdf_insert_blank_page", "afterPage": 1 }`
- `{ "op": "pdf_delete_page", "page": 2 }`

Batch, compression, and permanent PII redaction CLI commands:

```bash
node dist-cli/opendocs.mjs pdf-merge out.pdf report.docx notice.hwpx appendix.pdf --mixed
node dist-cli/opendocs.mjs pdf-compress in.pdf --out small.pdf --preset balanced
node dist-cli/opendocs.mjs batch-convert --out-dir ./pdf-out a.docx b.hwpx c.xlsx
node dist-cli/opendocs.mjs pdf-redact in.pdf --out clean.pdf --categories rrn,phone,email --match "홍길동" --dry-run
```

### Text / Markdown / JSON / Code
- `{ "op": "replace_text", "find": "foo", "replace": "bar" }`
- `{ "op": "set_json_path", "path": "offlineFirst", "value": true }`
- `{ "op": "append_text", "text": "\n## Appendix\n" }`
- `{ "op": "set_content", "content": "..." }`

## Live Browser Bridge (`window.__OPENDOCS_AGENT__`)

When OpenDocs is open in a browser or Tauri WebView, automation agents can call:
- `window.__OPENDOCS_AGENT__.listTabs()`
- `window.__OPENDOCS_AGENT__.inspect()`
- `window.__OPENDOCS_AGENT__.read('markdown' | 'json')`
- `window.__OPENDOCS_AGENT__.search('query')`
- `window.__OPENDOCS_AGENT__.applyOps([...])`
- `window.__OPENDOCS_AGENT__.validate()`
