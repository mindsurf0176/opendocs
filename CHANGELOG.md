# Changelog

All notable changes to OpenDocs will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.1] - 2026-12-16

- Edit Hangul and Word text, spreadsheet cells and slides in the original layout.
- Save supported edits directly in the original XML and preserve untouched document parts.
- Download desktop installers from GitHub Releases and preview the editor on GitHub Pages.

## [0.1.0] - 2026-12-09

### Added
- **Unified Format Engine (`src/formats/`)**: Offline read, edit, and write support for Word (`.docx`), Hangul (`.hwpx` KS X 6101 read/write, legacy `.hwp` 5.x read), Spreadsheets (`.xlsx`, `.ods` read, `.csv`, `.tsv`), Presentations (`.pptx`), PDF (`.pdf`), Markdown, JSON, YAML, HTML, and source code.
- **Lossless In-Place XML Patching (`in-place-xml`)**: Surgical ZIP XML patching for DOCX, HWPX, PPTX, and XLSX preserving unedited styles, margins, shapes, borders, number formats, shared formulas, printer settings, and theme parts, plus `model-rebuild` overwrite guards and `.opendocs-history/` rollback snapshots.
- **Unified Conversion & Print Preview (`Cmd/Ctrl+P`)**: Cross-format conversion across GUI `변환` menu, CLI `convert`, and MCP `opendocs_convert` (`@pdf-lib/fontkit` local Unicode PDF font embedding, positioned PPTX→PDF layout rendering, semantic PDF→DOCX/HWPX/HTML extraction), plus live iframe Print Preview with paper size, orientation, margins, scaling, headers/footers, and sheet/slide/PDF options.
- **Dedicated GUI Editors**:
  - **RichDoc (`RichDocEditor`)**: Font size, line height, code blocks, horizontal rules, collapsible heading outline (`docx`/`hwpx` round-tripped), hyperlink popover, image width presets (`25%`–`100%`), A4 page-view toggle, detailed word/character/reading-time status bar.
  - **Spreadsheet (`SpreadsheetEditor`)**: Multi-sheet references, `SUMIFS`/`COUNTIFS`/`INDEX`/`MATCH`/`IFNA`/`MOD`/`POWER`/`TRIM`/`MID`/`SUBSTITUTE`, number formatting, top-row freeze, row/column insert & delete, formula-aware copy/paste and drag fill handle (`shiftFormulaRefs` + `computeFillSeries`), full row/column/sheet selection, memoized evaluation cache, row virtualization (`>80` rows).
  - **Presentation (`PresentationEditor`)**: Shape inner text editing and OOXML round-trip, element duplicate (`Cmd/Ctrl+D`), arrow-key nudge (`1%`/`5%`) & `Delete`, drag snap guidelines, in-slide table row/col editing, align/layer controls, speaker notes, fullscreen presentation mode.
  - **PDF (`PdfEditor`)**: HiDPI PDF.js rendering, sidebar page thumbnails, draggable/selectable/resizable annotations (`signature`, `whiteout`, `highlight`, text/pen/note), handwritten signature pad & stamp upload, pinch-zoom touch gestures, page rotate/reorder/blank insert/merge/range extract.
- **Mobile Touch UX & Open Core Pro Interface**: `100dvh` safe-area layout, mobile bottom quick-action bar, Android SAF `content://` & iOS Files URI read/write support, `src/platform/pro.ts` & `src/platform/mobileBillingBridge.ts` Open Core billing interface (`mobile-store` edition only; desktop/web/CLI/MCP remain 100% free MIT with zero ads or paywalls), and verified Tauri v2 Android APK (`aarch64`) + unsigned iOS `aarch64` `.xcarchive` builds.
- **AI Agent CLI & MCP Server (`dist-cli/opendocs.mjs`)**: `inspect`, `read`, `search`, `create`, `edit`, `convert`, `rollback`, `pdf-merge`, `pdf-split`, `diff`, `validate`, stdio MCP server, and GUI Live Bridge (`window.__OPENDOCS_AGENT__`).
- **CI/CD, Verification & Docs**: Offline Tauri v2 CSP hardening, GitHub Actions CI (`web-and-cli`, `e2e`, `rust-check`) and cross-platform release workflows, `SECURITY.md`, `CONTRIBUTING.md`, `docs/mobile-build.md`, 35 Vitest unit/regression tests, and 10 Playwright Chromium E2E tests (including 390×844 mobile viewport).
