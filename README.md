<div align="center">
  <a href="https://mindsurf0176.github.io/opendocs/en/">
    <img src="docs/assets/banner.svg" alt="OpenDocs — offline editor for Hangul, Word, Excel, PowerPoint and PDF files" width="100%">
  </a>
  <p><strong>Edit Hangul, Office and PDF files on your device. No uploads, no ads.</strong></p>
  <p>
    <strong>Downloads · v0.5.0</strong> &nbsp; <a href="https://github.com/mindsurf0176/opendocs/releases/tag/v0.5.0">All files</a><br>
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_universal.dmg">macOS (DMG)</a> &nbsp;·&nbsp;
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_x64-setup.exe" title="Windows x64 · Unsigned">Windows (EXE)</a> &nbsp;·&nbsp;
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_amd64.AppImage" title="Linux x86-64 AppImage">Linux</a> &nbsp;·&nbsp;
    <a href="https://apps.apple.com/app/id6845835702">iPhone &amp; iPad (App Store)</a>
  </p>
  <p>
    <a href="README.ko.md">한국어</a> &nbsp;·&nbsp;
    <a href="https://mindsurf0176.github.io/opendocs/en/#features">Explore the editor</a> &nbsp;·&nbsp;
    <a href="#quick-start">Quick start</a> &nbsp;·&nbsp;
    <a href="docs/agent-guide.md">CLI &amp; MCP</a> &nbsp;·&nbsp;
    <a href="https://mindsurf0176.github.io/opendocs/llms.txt">llms.txt</a> &nbsp;·&nbsp;
    <a href="PRIVACY.md">Privacy</a> &nbsp;·&nbsp;
    <a href="LICENSE">MIT License</a>
  </p>
</div>

OpenDocs lets you edit a paragraph on a page, update a spreadsheet, present slides and sign PDFs. The editor, CLI and MCP server share the same document engine.

[![OpenDocs showing a garden walk presentation on desktop and the Word event guide on mobile](docs/assets/workspace.webp)](https://mindsurf0176.github.io/opendocs/en/#features)

## Supported Formats

| Category | Formats | Notes |
| --- | --- | --- |
| Word / Hangul | `.docx`, `.hwpx` (KS X 6101), `.hwp` (5.x) | Edit in the original layout using @silurus/ooxml or @rhwp/core. Fill table cells, work with mixed text styles, and print with the original paper size. Supported HWP files save directly as HWP. Unsupported binary documents open read-only. |
| Spreadsheets | `.xlsx`, `.ods` (read → `.xlsx`), `.csv`, `.tsv` | Opens directly in **Original layout** (`원본 양식`) live cell/formula editing (`XlsxWysiwygOverlay`) with undo/redo, cross-sheet formulas (`SUMIFS`, `COUNTIFS`, `INDEX`/`MATCH`, `IFNA`, etc.), source-preserving XML saves, and an optional structural/formatting editor (`서식·구조 편집`) for styling, merges, row/col insert & delete, and top-row freeze; legacy `.xls` is not supported |
| Presentations | `.pptx` | Opens directly in **Original layout** (`원본 양식`) live slide/table/speaker-note editing powered by `@silurus/ooxml` (MIT, Rust/WASM) with targeted XML patching, undo/redo sync, fullscreen slideshow presentation mode, and optional structural editing (`구조 편집`) |
| PDF | `.pdf` | HiDPI viewing, glyph-metric & rotated/vertical/RTL search highlights, permanent PII redaction (`RRN`/phone/email/card/bizno/account + custom terms), lossless/balanced/compact compression, sidebar page thumbnails, draggable/selectable/resizable annotations (`signature`, `whiteout`, `highlight`, text/pen/note, signature pad & stamp upload), rotate/reorder/blank page/merge/page-range extract |
| Text / Code | `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML | CodeMirror 6 editor with Markdown split preview; JSON object arrays convert to `.xlsx`/`.csv` |

For DOCX, HWPX, XLSX, and PPTX, files open directly in **Original layout** live WYSIWYG editing so text, table cells, formulas, headers/footers, and speaker notes are edited right over the authored layout while preserving untouched styles, masters, drawings, and XML parts on save. Missing local fonts or unsupported complex objects can still render differently from desktop Office or Hancom Office.

## Cross-Format Conversion & Print Preview

- **Unified Format Conversion (GUI `변환` menu · CLI `convert` · MCP `opendocs_convert`)**:
  - **Rich docs (`.docx` / `.hwpx` / `.hwp`)** → `.docx`, `.hwpx`, `.pdf`, `.md`, `.html`, `.txt`
  - **Spreadsheets (`.xlsx` / `.ods` / `.csv`)** → `.xlsx`, `.csv`, `.pdf`, `.md`, `.html`, `.json`, `.docx`, `.hwpx`
  - **Presentations (`.pptx`)** → `.pdf` (positioned slide shapes/text/tables/images + speaker notes), `.md`, `.html`, `.docx`, `.hwpx`
  - **PDF (`.pdf`)** → `.md`, `.txt`, `.docx`, `.hwpx` (structured extraction preserving headings, lists, and aligned tables)
  - **Markdown / Text / JSON** → `.docx`, `.hwpx`, `.pdf`, `.html`, `.md`, `.txt`, plus `.xlsx`/`.csv` for JSON object arrays
  - PDF export embeds local Unicode/Korean TTF/OTF fonts in CLI/MCP via `@pdf-lib/fontkit` (or renders HiDPI pages in browsers) so CJK text exports without encoding failures.
- **Print Preview & Settings (`Cmd/Ctrl+P`)**:
  - **Compare layouts** (`양식 비교`) renders your pending changes and the last saved HWP, HWPX, DOCX, XLSX, PPTX or PDF on this device, classifying per-glyph position shifts, table boundary deltas, and object moves. Inspect pages with the interactive curtain slider, synchronized side-by-side panes, opacity/diff overlay, and continuous zoom. To compare with a reference PDF, choose **Original app output** in the print dialog and select **Compare with OpenDocs**. [Comparison limits](docs/layout-qa.md#기기에서-양식-비교)
  - **Original app output** (`원본 앱 출력`) previews a PDF from Word, Excel, PowerPoint or Hancom Hangul. The standard Mac build can use installed Microsoft Office apps or LibreOffice. Windows can invoke desktop Office or Hangul. On iPhone and hosts without automation, open a PDF or a ZIP containing the PDF and document hashes. [Setup and limits](docs/layout-qa.md#원본-앱-출력)
  - **Pin full output** keeps the linked PDF beside the editor on Mac. On iPhone switch between the editor and the output. Editing invalidates the link until the bytes match or a new output is provided. In **Compare outputs**, draw rectangles around intentional changes to count differences outside them.
  - **Original layout** (`원본 양식`) prints the last saved file. DOCX keeps its page sizes, margins, and page breaks; PPTX prints one slide per page at the original size, including supported masters and charts. If original rendering fails, review and confirm the editor-content preview before printing.
  - On Mac, **Save PDF and open** works for all supported documents and opens the result in Preview for printing. Choose the current page or enter a range such as `2–5, 8` to limit both the preview and the saved PDF. In the browser, use the system dialog to select pages for flowing documents such as Markdown or plain text.
  - **Save PDF** adds a selectable text layer to the rendered pages for supported file types, including DOCX, PPTX, and XLSX. Some drawing and chart text, text in images, and unsupported characters are not searchable. Saving an entire original PDF keeps its bytes; selecting a range copies its pages without rasterizing them.
  - XLSX prints the current sheet or all visible sheets, using saved print areas, paper, margins, scaling, breaks, and repeating rows or columns. First, odd, and even page headers and footers include fields such as page numbers. Header images and printer-specific settings are not reproduced, and page breaks may differ from Excel. ODS uses saved cell styles, print ranges, and page styles; advanced LibreOffice options are not reproduced.
  - HWP/HWPX keeps the original paper size and uses `@rhwp/core` SVG pages for browser system printing. The original-layout viewer flags fonts that appear unavailable locally. Original PDFs keep their page sizes, crop boxes, and rotation.
  - Choose **Editor content** (`편집 내용`) to include unsaved edits, change paper settings, print PPTX speaker notes, or print updated PDF annotations. CSV/TSV, Markdown, plain text, JSON, YAML, and code do not define source paper sizes; they print the current content with the selected paper settings.

## Recovering local edits

OpenDocs periodically saves drafts during continuous typing. On macOS the window stays open if a pending draft cannot be saved. On iPhone, for files up to 64 MiB opened directly in a writable format, choose **원본 선택 후 저장** and reselect the original in Files. OpenDocs checks its name and SHA-256 against the last known contents before writing. **사본 저장** offers a new name and keeps the current edits in the tab.

Each open document has a draft queue and remembers per-document view state (zoom, view mode, scroll position, and full selection) across sessions. After local writes, OpenDocs performs read-back SHA-256 and `openDocumentFromBytes` validation before clearing the dirty state. Switching tabs and hiding the app request a checkpoint. **임시 저장됨** confirms the local recovery copy. Use **Save** to write a file. A forced shutdown before the transaction commits can still lose the last edits.

Open **Recent documents** on the home screen and choose **복구** to reopen a draft. The history button opens any of up to five earlier versions as a separate copy. Recent settings can hide names or expire closed, saved records after 7, 30 or 90 days. Records stay on the device until deleted by default. Removing a record also removes its recovery data.

## Editing an existing form

On touch screens, use **이전 칸** and **다음 칸** to move between editable fields in Hangul and Word files. **확대 도움** shows text around the caret at a larger size without changing the page zoom. **완료** commits the input. For large DOCX forms, direct entry in blank cells requires an unambiguous address and an identical measurement render. Use **양식 작성** if the page cannot be verified. If an unstyled single-line Word paragraph shrinks and moves surrounding text, OpenDocs can set its original height as a minimum and verify the entire output again.

With layout lock on, choose **Precision edit** (`정밀 편집`). Select a paragraph or a table cell in DOCX, HWP, or HWPX, a non-formula cell in XLSX, or a shape or table cell in PPTX. OpenDocs patches a separate copy in the original format, reads the value back at its source address, and compares every page. It accepts the edit only when visible changes stay inside your selected area. It rejects automatic text fitting. **Save copy** writes the exact bytes that passed inspection.

The all-page comparison runs at up to 144 dpi. A second pass checks the edit and a 3 pt border at 300 dpi. Check any clipping or font warnings before saving. The document fonts panel can export and compare file fingerprints, versions and sample widths across devices.

The default reference is the OpenDocs print layout. Pin a linked full PDF and use **Edit on output** (`출력 위 편집`) to compare two outputs from the same application. Zero changed pixels outside the selection refers to the last edit, renderer and comparison resolution. [Verification steps and limits](docs/layout-qa.md#정밀-편집)

To restore or preview a missing font in an Office or Hangul file, open **Document fonts** (`문서 글꼴`) in the sidebar and add a TTF or OTF file, or compare original vs. substitute fonts side-by-side or overlaid without altering the saved document. OpenDocs stores font files on this device and leaves the original font names in your document.

**Smart form & Submission helper**: Group-based **Smart form** (`스마트 양식`) batch-fills repeated fields (name, contact, address, etc.) in one undo step with optional device memory excluding sensitive IDs/bank numbers, while the non-blocking docked **Submission helper** (`제출 전 검사`) stays open during edits and categorizes blanks, signatures, clipping/layout deltas, and save readiness with one-click jumps. Batch workflows (**Batch** / `일괄 처리`) sequentially run PDF conversion, mixed-format merging, compression presets, and multi-document printing; on macOS, native **Recent documents**, Finder Services, Quick Look previews (including `OpenDocsQuickLook.appex` for `.hwp`/`.hwpx`), and PDFKit batch print are integrated into the menu bar.

**Lock layout** (`원본 고정`) is on by default for existing DOCX, HWPX, HWP, XLSX, PPTX and PDF files. The lock button lets you opt into layout changes. In PDF, choose **Edit original** (`원본 편집`) for supported single-line text in standard fonts, solid color paths and form fields. Supported single-line PDF fields can display Korean using a bundled font subset. Printing an edited PDF keeps its page sizes by default. Scanned images and unsupported font encodings need a different workflow. A PDF overlay leaves the underlying content in the file.

In DOCX, HWP and HWPX, tap before or after a line of text to place the cursor at its start or end. Pinch to zoom or choose **Fit** (`맞춤`) to return to page width.

Click inside a table cell to edit it. Tab and Shift+Tab move between editable cells on the current page. For blank DOCX paragraphs and cells, OpenDocs measures positions in memory and checks that the page count, paper size and visible page pixels are unchanged. If you cannot select a blank cell directly, choose it in **Fill form** (`양식 작성`).

The editor checks page count, surrounding content and cell bounds before saving. The editor tries tighter spacing and a smaller size on new text when needed. If the page still changes, it stops the save. Choose **Edited original layout** (`편집한 원본 양식`) in Print Preview to include pending changes at the original paper size.

- Edits target source paragraphs and text ranges, PPTX shapes, tables and notes, or XLSX sheet and cell addresses. The writer preserves unrelated package parts.
- Unlock before changing the document structure. For supported exports that require reconstruction, the editor offers **Save converted copy**. A rebuilt copy may lose formatting or other unsupported features.
- In the CLI and MCP server, inspect the document first and check the dry run for `patchMode` and the actual diff. Use a separate `--out` path for rebuilt copies. Overwrites create a rollback snapshot in `.opendocs-history/` by default.

See the [agent examples](docs/agent-guide.md) and [Office and Hancom PDF comparison workflow](docs/layout-qa.md). Fonts and application layout engines can affect line and page breaks. Check the final file in the application used for submission.

## Quick Start

Requirements: Node.js 20+ and `pnpm`.

```bash
pnpm install
pnpm dev          # Web workspace (http://localhost:1420)
pnpm test         # Unit & format/MCP regression tests (Vitest)
pnpm test:e2e     # GUI end-to-end tests (Playwright)
pnpm build        # Web production bundle
pnpm build:cli    # CLI & MCP server bundle (dist-cli/opendocs.mjs)
```

### Desktop App (Tauri v2)

`src-tauri/` packages OpenDocs for macOS, Windows, and Linux with strict offline Content-Security-Policy enforcement and native OS file associations (`.docx`, `.hwpx`, `.hwp`, `.xlsx`, `.ods`, `.pptx`, `.pdf`, `.md`, etc.). GitHub Actions workflows (`.github/workflows/ci.yml` and `release.yml`) automate web/CLI tests, Playwright E2E, Rust checks, and tagged cross-platform desktop + CLI releases.

```bash
pnpm tauri dev
pnpm tauri build --bundles app
```

## AI Agent Interface (CLI · MCP · Live Bridge)

### CLI

```bash
pnpm build:cli
node dist-cli/opendocs.mjs inspect report.hwpx
node dist-cli/opendocs.mjs read budget.xlsx --format markdown
node dist-cli/opendocs.mjs search budget.xlsx "cloud"
node dist-cli/opendocs.mjs edit budget.xlsx --ops '[{"op":"set_cell","cell":"B3","value":"20"}]' --dry-run
node dist-cli/opendocs.mjs rollback budget.xlsx
node dist-cli/opendocs.mjs convert legacy.hwp modern.hwpx
node dist-cli/opendocs.mjs pdf-merge merged.pdf doc1.docx sheet.xlsx --mixed
node dist-cli/opendocs.mjs pdf-compress merged.pdf --out compact.pdf --preset balanced
node dist-cli/opendocs.mjs pdf-redact report.pdf --out clean.pdf --categories rrn,phone,email
node dist-cli/opendocs.mjs batch-convert --out-dir ./pdf-out a.hwpx b.docx
node dist-cli/opendocs.mjs diff before.docx after.docx
node dist-cli/opendocs.mjs validate report.hwpx
```

### MCP Server (14 Tools)

Connect OpenDocs to any MCP-compatible AI client (Claude Desktop, Codex, Cursor, etc.):

```json
{
  "mcpServers": {
    "opendocs": {
      "command": "node",
      "args": ["<path-to-opendocs>/dist-cli/opendocs.mjs", "mcp"]
    }
  }
}
```

Tools: `opendocs_inspect`, `opendocs_read`, `opendocs_search`, `opendocs_edit`, `opendocs_create`, `opendocs_convert`, `opendocs_diff`, `opendocs_validate`, `opendocs_pdf_merge`, `opendocs_pdf_compress`, `opendocs_batch_convert`, `opendocs_pdf_split`, `opendocs_pdf_redact`, `opendocs_rollback`. See [docs/agent-guide.md](docs/agent-guide.md) and [AGENTS.md](AGENTS.md) for full operation schemas and the `window.__OPENDOCS_AGENT__` browser bridge.

## Distribution & Open Core Model

- **Open Source (GitHub / Self-build Desktop, Web, CLI, and MCP)**: Permanently free, ad-free open source under the [MIT License](LICENSE) (`edition: 'open-source'` in [src/platform/pro.ts](src/platform/pro.ts)).
- **Mac App Store (`OpenDocs Desktop`)**: Standalone paid macOS app (`app.opendocs.editor.mac`, `$5.99`, zero tracking).
- **iOS App Store (`OpenDocs`)**: Free app (`app.opendocs.editor`) with touch UX (`100dvh` safe-area layout, bottom quick-action bar, PDF pinch-zoom), iOS Files integration, and an optional ad-free `$5.99` one-time Pro unlock (`VITE_OPENDOCS_EDITION=mobile-store`, see [docs/mobile-build.md](docs/mobile-build.md)). Android SAF (`content://`) and build scaffolding are also included.

## Documentation & Security

- Release notes: [CHANGELOG.md](CHANGELOG.md)
- Security & vulnerability reporting: [SECURITY.md](SECURITY.md)
- Mobile builds & Open Core architecture: [docs/mobile-build.md](docs/mobile-build.md)
- License & third-party notices: [MIT License](LICENSE), [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md)
- Contributions: [CONTRIBUTING.md](CONTRIBUTING.md)
