# OpenDocs

English | [한국어](README.ko.md)

An offline-first universal document workspace and AI-agent document toolkit (CLI · MCP · Live Bridge) built on a single shared format engine.

Open, inspect, edit, and save Word (`.docx`), Hangul (`.hwpx`, `.hwp`), Excel (`.xlsx`, `.ods`, `.csv`, `.tsv`), PowerPoint (`.pptx`), PDF (`.pdf`), and developer text formats locally with no cloud upload.

## Supported Formats

| Category | Formats | Notes |
| --- | --- | --- |
| Word / Hangul | `.docx`, `.hwpx` (KS X 6101), `.hwp` (legacy 5.x read) | Font size/line height, code blocks, rules, collapsible heading outline (round-tripped in both `.docx` & `.hwpx`), hyperlink popover, image width presets (`25%`–`100%`), A4 page-view toggle, detailed word/char/reading-time status bar; legacy `.hwp` saves to `.hwpx`/`.docx` |
| Spreadsheets | `.xlsx`, `.ods` (read → `.xlsx`), `.csv`, `.tsv` | Cross-sheet formulas (`SUMIFS`, `COUNTIFS`, `INDEX`/`MATCH`, `IFNA`, etc.), number formats, top-row freeze, row/col insert & delete, formula-aware copy/paste & drag fill handle (relative/absolute ref shift + numeric/cyclic series), full row/col/sheet selection, memoized formula cache, row virtualization (`>80` rows); legacy `.xls` is not supported |
| Presentations | `.pptx` | Shape inner text round-trip, element duplicate (`Cmd/Ctrl+D`), arrow-key nudge (`1%`/`5%`) & `Delete` removal, drag snap guidelines, in-slide table row/col editing, align/layer controls, slide reorder, speaker notes, fullscreen mode |
| PDF | `.pdf` | HiDPI viewing, sidebar page thumbnails, draggable/selectable/resizable annotations (`signature`, `whiteout`, `highlight`, text/pen/note, signature pad & stamp upload), rotate/reorder/blank page/merge/page-range extract |
| Text / Code | `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML | CodeMirror 6 editor with Markdown split preview; JSON object arrays convert to `.xlsx`/`.csv` |

## Cross-Format Conversion & Print Preview

- **Unified Format Conversion (GUI `변환` menu · CLI `convert` · MCP `opendocs_convert`)**:
  - **Rich docs (`.docx` / `.hwpx` / `.hwp`)** → `.docx`, `.hwpx`, `.pdf`, `.md`, `.html`, `.txt`
  - **Spreadsheets (`.xlsx` / `.ods` / `.csv`)** → `.xlsx`, `.csv`, `.pdf`, `.md`, `.html`, `.json`, `.docx`, `.hwpx`
  - **Presentations (`.pptx`)** → `.pdf` (positioned slide shapes/text/tables/images + speaker notes), `.md`, `.html`, `.docx`, `.hwpx`
  - **PDF (`.pdf`)** → `.md`, `.txt`, `.docx`, `.hwpx` (structured extraction preserving headings, lists, and aligned tables)
  - **Markdown / Text / JSON** → `.docx`, `.hwpx`, `.pdf`, `.html`, `.md`, `.txt`, plus `.xlsx`/`.csv` for JSON object arrays
  - PDF export embeds local Unicode/Korean TTF/OTF fonts in CLI/MCP via `@pdf-lib/fontkit` (or renders HiDPI pages in browsers) so CJK text exports without encoding failures.
- **Print Preview & Settings (`Cmd/Ctrl+P`)**:
  - Live iframe preview with paper size (`A4`, `Letter`, `B5`), portrait/landscape orientation, margins (`10` / `18` / `25` mm), scale (`60%–130%`), header/footer & page number toggles, active vs. all sheet scope + gridlines toggle for spreadsheets, speaker notes printout for slides, and full-bleed canvas rendering for PDFs.

## Source Compatibility & Lossless Patching

- **Surgical in-place XML patching (`patchMode: "in-place-xml"`)**: When editing existing `.docx`, `.hwpx`, `.pptx` (text, table cells, headers/footers, notes) or `.xlsx` (cell values and formulas via `set_cell` without `style` / `set_range`, plus value-only GUI saves), OpenDocs patches only the target XML parts inside the original archive. Untouched parts—such as styles, themes, borders, custom number formats, shapes/drawings, printer settings, and unmodified sheets—stay byte-for-byte intact.
- **Safe overwrite protection on `model-rebuild`**: Operations that cannot be applied surgically (such as `set_block`, `insert_block`, `add_slide`, `set_cell.style`, `merge_cells`, `add_sheet`, or editing array formulas) fall back to `model-rebuild`, which may alter layout or drop unsupported features.
  - CLI/MCP returns `warnings` and `lostFeatures` and blocks overwriting the original formatted file unless `--out <new-file>` (recommended) or `--allow-lossy-overwrite` is specified.
  - The GUI displays an inline warning banner and routes Save to Save As (`<name>-edited.<ext>`) to protect the original file.
  - Overwrites via CLI/MCP automatically create a snapshot in `.opendocs-history/` that can be restored with `opendocs rollback`.
- **Verification scope**: Tested locally with 35 automated unit/regression tests (`formats.test.ts`, `agent.test.ts`, `pro.test.ts`) and 10 Playwright GUI E2E tests (including 390×844 mobile viewport, cross-format conversion, HWPX/DOCX/PPTX/PDF round-trips, PPTX→PDF slide element layout, PDF→HTML semantic structuring, eval-free arithmetic parsing, Print Preview, XLSX/DOCX/HWPX/PPTX in-place preservation & overwrite guards, and P2 editor UX interactions), ZIP SHA-256 entry comparisons, local cross-rendering via GenOffice and macOS Quick Look (34/35 real-world sample documents passed CLI `inspect`/`read`/`validate`; 1 malformed PDF lacked `startxref`/`%%EOF`), macOS `.app` bundle build, Android debug APK build (`aarch64`), unsigned iOS `aarch64` `.xcarchive` build, and Rust `cargo check` for iOS targets (`aarch64-apple-ios`, `aarch64-apple-ios-sim`). Direct cross-opening in Microsoft Office and Hancom Office, signed `.ipa` archive exports, and physical mobile device billing/touch tests have not yet been run in this environment.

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

- **Desktop, Web, CLI, and MCP**: Permanently free, ad-free open source under the [MIT License](LICENSE) (`edition: 'open-source'` in [src/platform/pro.ts](src/platform/pro.ts)).
- **Mobile (iOS / Android)**: Touch UX (`100dvh` safe-area layout, bottom quick-action bar, PDF pinch-zoom), Android SAF (`content://`) & iOS Files support, and `src-tauri/` mobile target scaffolding are ready. Store distributions use `VITE_OPENDOCS_EDITION=mobile-store` (see [docs/mobile-build.md](docs/mobile-build.md)) with an ad-free, one-time Pro unlock and zero tracking SDKs.

## Documentation & Security

- Release notes: [CHANGELOG.md](CHANGELOG.md)
- Security & vulnerability reporting: [SECURITY.md](SECURITY.md)
- Mobile builds & Open Core architecture: [docs/mobile-build.md](docs/mobile-build.md)
- License & third-party notices: [MIT License](LICENSE), [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md)
- Contributions: [CONTRIBUTING.md](CONTRIBUTING.md)
