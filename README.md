<div align="center">
  <img src="docs/assets/banner.svg" alt="OpenDocs" width="100%" />
  <h1>OpenDocs</h1>
  <p><strong>Offline-first universal document workspace &amp; AI-agent document toolkit (CLI · MCP · Live Bridge)</strong></p>
  <p>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-2563eb.svg" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Tauri-v2-24C8DB.svg" alt="Tauri v2" />
    <img src="https://img.shields.io/badge/MCP-11%20Tools-10b981.svg" alt="MCP 11 Tools" />
    <img src="https://img.shields.io/badge/Tests-309%20Unit%20%7C%2038%20E2E-16a34a.svg" alt="309 Unit and 38 E2E Tests" />
    <img src="https://img.shields.io/badge/Platforms-macOS%20%7C%20iOS%20%7C%20Web%20%7C%20CLI-0f172a.svg" alt="Platforms" />
  </p>
  <p>
    English | <a href="README.ko.md">한국어</a> ·
    <a href="https://mindsurf0176.github.io/opendocs/">Project Page</a> ·
    <a href="docs/agent-guide.md">Agent Guide</a> ·
    <a href="PRIVACY.md">Privacy</a>
  </p>
</div>

Open, inspect, edit, and save Word (`.docx`), Hangul (`.hwpx`, `.hwp`), Excel (`.xlsx`, `.ods`, `.csv`, `.tsv`), PowerPoint (`.pptx`), PDF (`.pdf`), and developer text formats locally with no cloud upload.

## Screenshots

| Desktop — Workspace | Desktop — Spreadsheet (XLSX) |
| :---: | :---: |
| <img src="docs/assets/mac-home.png" alt="OpenDocs Desktop Workspace" width="380" /> | <img src="docs/assets/mac-xlsx.png" alt="OpenDocs XLSX Editor" width="380" /> |

| iOS — Workspace | iOS — Hangul (HWPX) | iOS — Spreadsheet (XLSX) |
| :---: | :---: | :---: |
| <img src="docs/assets/ios-home.png" alt="OpenDocs iOS Workspace" width="200" /> | <img src="docs/assets/ios-hwpx.png" alt="OpenDocs iOS HWPX" width="200" /> | <img src="docs/assets/ios-xlsx.png" alt="OpenDocs iOS XLSX" width="200" /> |

## Supported Formats

| Category | Formats | Notes |
| --- | --- | --- |
| Word / Hangul | `.docx`, `.hwpx` (KS X 6101), `.hwp` (legacy 5.x read) | Original-layout Hangul (`.hwp`/`.hwpx`) viewing & SVG vector printing powered by [`@rhwp/core`](https://www.npmjs.com/package/@rhwp/core) (Rust + WASM, MIT), paired with TipTap editing mode (font size/line height, code blocks, rules, collapsible heading outline round-tripped in `.docx`/`.hwpx`, hyperlink popover, image width presets, A4 page-view, word/char status bar); legacy `.hwp` saves to `.hwpx`/`.docx` |
| Spreadsheets | `.xlsx`, `.ods` (read → `.xlsx`), `.csv`, `.tsv` | Cross-sheet formulas (`SUMIFS`, `COUNTIFS`, `INDEX`/`MATCH`, `IFNA`, etc.), number formats, top-row freeze, row/col insert & delete, formula-aware copy/paste & drag fill handle (relative/absolute ref shift + numeric/cyclic series), full row/col/sheet selection, memoized formula cache, row virtualization (`>80` rows); legacy `.xls` is not supported |
| Presentations | `.pptx` | Opt-in **Original layout** view (`원본 양식`) powered by `@silurus/ooxml` (MIT, Rust/WASM) for the last saved slides, including slide masters and classic charts. The existing editor and conversion paths remain available. Fonts may fall back to locally installed fonts. |
| PDF | `.pdf` | HiDPI viewing, sidebar page thumbnails, draggable/selectable/resizable annotations (`signature`, `whiteout`, `highlight`, text/pen/note, signature pad & stamp upload), rotate/reorder/blank page/merge/page-range extract |
| Text / Code | `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML | CodeMirror 6 editor with Markdown split preview; JSON object arrays convert to `.xlsx`/`.csv` |

For DOCX, **Original layout** (`원본 양식`) uses `@silurus/ooxml` to display pages, margins, headers, footers, and tables from the last saved file, locally and read-only. **Text editing** (`텍스트 편집`) opens the existing editor. Unsaved edits are not shown in the original view; missing fonts and unsupported elements can render differently from Word.

For XLSX, **Original layout** shows sheets, cell formatting, frozen rows, and classic charts from the last saved workbook. **Cell editing** (`셀 편집`) keeps the existing value/formula editor and source-preserving save path. Open Print Preview to see how sheets are split into pages.

## Cross-Format Conversion & Print Preview

- **Unified Format Conversion (GUI `변환` menu · CLI `convert` · MCP `opendocs_convert`)**:
  - **Rich docs (`.docx` / `.hwpx` / `.hwp`)** → `.docx`, `.hwpx`, `.pdf`, `.md`, `.html`, `.txt`
  - **Spreadsheets (`.xlsx` / `.ods` / `.csv`)** → `.xlsx`, `.csv`, `.pdf`, `.md`, `.html`, `.json`, `.docx`, `.hwpx`
  - **Presentations (`.pptx`)** → `.pdf` (positioned slide shapes/text/tables/images + speaker notes), `.md`, `.html`, `.docx`, `.hwpx`
  - **PDF (`.pdf`)** → `.md`, `.txt`, `.docx`, `.hwpx` (structured extraction preserving headings, lists, and aligned tables)
  - **Markdown / Text / JSON** → `.docx`, `.hwpx`, `.pdf`, `.html`, `.md`, `.txt`, plus `.xlsx`/`.csv` for JSON object arrays
  - PDF export embeds local Unicode/Korean TTF/OTF fonts in CLI/MCP via `@pdf-lib/fontkit` (or renders HiDPI pages in browsers) so CJK text exports without encoding failures.
- **Print Preview & Settings (`Cmd/Ctrl+P`)**:
  - **Original layout** (`원본 양식`) prints the last saved file. DOCX keeps its page sizes, margins, and page breaks; PPTX prints one slide per page at the original size, including supported masters and charts. If original rendering fails, review and confirm the editor-content preview before printing.
  - On Mac, **Save PDF and open** works for all supported documents and opens the result in Preview for printing. Choose the current page or enter a range such as `2–5, 8` to limit both the preview and the saved PDF. In the browser, use the system dialog to select pages for flowing documents such as Markdown or plain text.
  - **Save PDF** adds a selectable text layer to the rendered pages for supported file types, including DOCX, PPTX, and XLSX. Some drawing and chart text, text in images, and unsupported characters are not searchable. Saving an entire original PDF keeps its bytes; selecting a range copies its pages without rasterizing them.
  - XLSX prints the current sheet or all visible sheets, using saved print areas, paper, margins, scaling, breaks, and repeating rows or columns. First, odd, and even page headers and footers include fields such as page numbers. Header images and printer-specific settings are not reproduced, and page breaks may differ from Excel. ODS uses saved cell styles, print ranges, and page styles; advanced LibreOffice options are not reproduced.
  - HWP/HWPX keeps the original paper size and uses `@rhwp/core` SVG pages for browser system printing. The original-layout viewer flags fonts that appear unavailable locally. Original PDFs keep their page sizes, crop boxes, and rotation.
  - Choose **Editor content** (`편집 내용`) to include unsaved edits, change paper settings, print PPTX speaker notes, or print updated PDF annotations. CSV/TSV, Markdown, plain text, JSON, YAML, and code do not define source paper sizes; they print the current content with the selected paper settings.

## Source Compatibility & Lossless Patching

- **Surgical in-place XML patching (`patchMode: "in-place-xml"`)**: When editing existing `.docx`, `.hwpx`, `.pptx` (text, table cells, headers/footers, notes) or `.xlsx` (cell values and formulas via `set_cell` without `style` / `set_range`, plus value-only GUI saves), OpenDocs patches only the target XML parts inside the original archive. Untouched parts—such as styles, themes, borders, custom number formats, shapes/drawings, printer settings, and unmodified sheets—stay byte-for-byte intact.
- **Safe overwrite protection on `model-rebuild`**: Operations that cannot be applied surgically (such as `set_block`, `insert_block`, `add_slide`, `set_cell.style`, `merge_cells`, `add_sheet`, or editing array formulas) fall back to `model-rebuild`, which may alter layout or drop unsupported features.
  - CLI/MCP returns `warnings` and `lostFeatures` and blocks overwriting the original formatted file unless `--out <new-file>` (recommended) or `--allow-lossy-overwrite` is specified.
  - The GUI displays an inline warning banner and routes Save to Save As (`<name>-edited.<ext>`) to protect the original file.
  - Overwrites via CLI/MCP automatically create a snapshot in `.opendocs-history/` that can be restored with `opendocs rollback`.
- **Verification scope**: Tested locally with **309 automated unit/integration tests across 15 files** (`core.test.ts`, `canvas.test.ts`, `sheetSlide.test.ts`, `docAdapter.test.ts`, `sheetAdapter.test.ts`, `slideAdapter.test.ts`, `wysiwygDoc.test.ts`, `wysiwygXlsx.test.ts`, `wysiwygPptx.test.ts`, `formats.test.ts`, `agent.test.ts`, `pro.test.ts`, `rhwpRenderer.test.ts`, `printPageRange.test.ts`, `odsPrintSettings.test.ts`) and **38 Playwright GUI E2E tests** (covering live WYSIWYG original-layout editing for HWPX/DOCX/XLSX/PPTX, selected-page PDF exports, searchable Korean text, XLSX headers/footers/print areas/scaling/charts, byte-preserving cell/document/slide saves, 390×844 mobile viewport, `@rhwp/core` Hangul `.hwpx` scaling and edit-toggle, `@silurus/ooxml` rendering with Tauri CSP, cross-format conversion, Print Preview, in-place preservation guards, and P2 editor UX interactions), ZIP SHA-256 entry comparisons, local cross-rendering via GenOffice and macOS Quick Look (34/35 real-world sample documents passed CLI `inspect`/`read`/`validate`; 1 malformed PDF lacked `startxref`/`%%EOF`), macOS `.app` bundle build, Android release `.aab` build, and iOS `aarch64` `.xcarchive` physical-device build/install. Direct cross-opening in Microsoft Office and Hancom Office has not yet been run in this environment.
- **Unified Canvas Engine (`src/engine/`)**: Includes a pure single-coordinate-system core (`layout`, `hitTest`, `commands`, `history`), DPR `<canvas>` renderer with native Korean IME proxy (`UnifiedDocCanvas`), culled spreadsheet & vector slide canvases (`UnifiedSheetCanvas`, `UnifiedSlideCanvas`), GenOffice-style `DirtyBlockTracker`, and bidirectional adapters/bridges for `RichDocModel`, `WorkbookModel`, and `PresentationModel`.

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
node dist-cli/opendocs.mjs diff before.docx after.docx
node dist-cli/opendocs.mjs validate report.hwpx
```

### MCP Server (11 Tools)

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

Tools: `opendocs_inspect`, `opendocs_read`, `opendocs_search`, `opendocs_edit`, `opendocs_create`, `opendocs_convert`, `opendocs_diff`, `opendocs_validate`, `opendocs_pdf_merge`, `opendocs_pdf_split`, `opendocs_rollback`. See [docs/agent-guide.md](docs/agent-guide.md) and [AGENTS.md](AGENTS.md) for full operation schemas and the `window.__OPENDOCS_AGENT__` browser bridge.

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
