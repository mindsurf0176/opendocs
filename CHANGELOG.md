# Changelog

All notable changes to OpenDocs will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.5.0] - 2026-12-18

### Added

- Per-glyph/cluster position comparison (`charBoxes`), table/cell boundary classification, image/object shift detection, interactive curtain slider, synchronized side-by-side comparison, opacity/diff overlay, and continuous zoom in `LayoutComparison`.
- Live substitute font comparison modal (side-by-side & overlay with editable sample and metric deltas) plus non-destructive session preview font switching and inline missing-font banners on Word and Excel layouts.
- Post-save read-back byte/SHA-256 verification and automatic `openDocumentFromBytes` reopen validation before clearing dirty state.
- Permanent PDF PII detection & irreversible pixel-rasterized redaction panel (`RRN`, phone, email, card, bizno, account, custom terms) with metadata scrubbing and reopen leak check, plus `pdf-redact` CLI and MCP tool.
- Smart form canonical group batch filling ("Fill all" in one undo step), local quick-fill profile (excluding high-risk IDs/bank info), spreadsheet/AcroForm smart fill, non-blocking docked Submission Helper with categories and stepper, sequential batch processor (`convert-pdf`, `merge-pdf --mixed`, `compress-pdf`, `batch-print`), and per-document view state restoration (`zoom`, `viewMode`, scroll, full selection).
- macOS native menu bar with recent documents submenu, `NSDocumentController` recents, Finder Services, Quick Look `QLPreviewPanel` + HWP/HWPX Quick Look preview extension (`OpenDocsQuickLook.appex`), and PDFKit batch print.

### Changed

- PDF text box measurement incorporates shear matrices, ascent/descent metrics, rotated text deduplication across arbitrary angles, vertical (`ttb`) angle offset, RTL highlight mirroring, and operator-list glyph advance maps.
- Scan OCR preprocesses with adaptive Bradley-Roth thresholding, shadow illumination flattening, unsharp sharpening, 2x upscaling for low-res scans, ±15° deskew estimation, offline vertical column segmentation, PNG input, 300 DPI hints, and <25% artifact filtering.
- Memory lifecycle hardens PDF/office/canvas/history/print-iframe disposal and caps undo snapshots at 64 MiB (keeping at least 5 undo states).
- Mobile keyboard detection tracks per-orientation viewport height baseline to auto-collapse surrounding bars during keyboard input with a focus-preserving toggle.

## [0.4.0] - 2026-12-18

### Added

- PDF search shows matches by page with surrounding text. Selecting a match brings it into view.
- Scan copies can correct rotation and skew when the page has enough text and the direction is clear.
- Layout comparisons flag possible font changes, reflow and text moving between pages. Version and external-file comparisons highlight the changed part of long passages.

### Changed

- Quick tools adapt to phone rotation and narrow tablet windows. PDF pages fit narrow screens and the page strip leaves more room for reading.
- Word and Hangul support page-number navigation and more precise selection in tables. Idle background views release rendering resources.

### Fixed

- A failed layout preview pauses in-place editing and leaves the text available for correction.
- Draft saves retry transient interruptions twice and stop when a newer edit supersedes the failed revision.
- Opening incomplete document packages reports missing content instead of creating an empty document. OCR export filters overlapping text split across multiple fragments.

## [0.2.0] - 2026-12-16

- Navigate Hangul and Word fields above the mobile keyboard, magnify the caret context and commit composition on Done. Keep tap positions stable while zooming and verify merged blank cells in large Word forms.
- Check edits on A3 pages at 300 dpi in batches and detect missing text. Compare the position, line and occurrence count of text in exported PDF pairs.
- Save drafts during continuous typing, check pending writes on Mac window close and offer separate original and copy destinations on iPhone.
- Save drafts per tab. Report failed writes and recover up to five earlier versions as copies. Recent documents now load from a metadata index with optional hiding and retention controls.
- Stage native local files beside the destination before replacement. Preserve the existing file on write failure.
- Check edits against preserved package parts, all-page output and a 300 dpi detail pass. Compare local font file fingerprints and text widths. Verify batches of paired source and print bundles offline.
- Place the caret from a tap on either side of a text line or inside a table cell in DOCX, HWP and HWPX. Navigate cells with Tab and Shift+Tab. Zoom Word pages and edit verified empty lines and cells.
- Scroll mobile input into view, defer offscreen Hangul and PDF pages, and bound concurrent PDF text extraction.
- Check mobile Pro access consistently for conversion, signatures and page extraction. Keep the prior entitlement when a store query fails.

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
