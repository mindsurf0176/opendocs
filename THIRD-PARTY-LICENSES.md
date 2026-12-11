# Third-Party Open Source Licenses

OpenDocs incorporates the following open-source libraries under permissive licenses (MIT, Apache-2.0, ISC, Zlib).

| Package | Version | License |
| --- | --- | --- |
| `@codemirror/lang-css` | 6.3.1 | MIT |
| `@codemirror/lang-html` | 6.4.12 | MIT |
| `@codemirror/lang-javascript` | 6.2.5 | MIT |
| `@codemirror/lang-json` | 6.0.2 | MIT |
| `@codemirror/lang-markdown` | 6.5.3 | MIT |
| `@codemirror/lang-python` | 6.2.1 | MIT |
| `@codemirror/lang-xml` | 6.1.0 | MIT |
| `@codemirror/lang-yaml` | 6.1.3 | MIT |
| `@codemirror/language-data` | 6.5.2 | MIT |
| `@codemirror/view` | 6.44.2 | MIT |
| `@pdf-lib/fontkit` | 1.1.1 | MIT |
| `@rhwp/core` | 0.9.2 | MIT |
| `@silurus/ooxml` | 0.91.2 | MIT |
| `@silurus/ooxml-opendocument` | 0.91.2 | MIT |
| `@tauri-apps/api` | 2.12.5 | Apache-2.0 OR MIT |
| `@tauri-apps/plugin-dialog` | 2.8.4 | MIT OR Apache-2.0 |
| `@tauri-apps/plugin-fs` | 2.7.1 | MIT OR Apache-2.0 |
| `@tiptap/extension-color` | 2.27.3 | MIT |
| `@tiptap/extension-highlight` | 2.27.3 | MIT |
| `@tiptap/extension-image` | 2.27.3 | MIT |
| `@tiptap/extension-placeholder` | 2.27.3 | MIT |
| `@tiptap/extension-table` | 2.27.3 | MIT |
| `@tiptap/extension-table-cell` | 2.27.3 | MIT |
| `@tiptap/extension-table-header` | 2.27.3 | MIT |
| `@tiptap/extension-table-row` | 2.27.3 | MIT |
| `@tiptap/extension-text-align` | 2.27.3 | MIT |
| `@tiptap/extension-text-style` | 2.27.3 | MIT |
| `@tiptap/extension-underline` | 2.27.3 | MIT |
| `@tiptap/pm` | 2.27.3 | MIT |
| `@tiptap/react` | 2.27.3 | MIT |
| `@tiptap/starter-kit` | 2.27.3 | MIT |
| `@uiw/react-codemirror` | 4.25.14 | MIT |
| `cfb` | 1.2.2 | Apache-2.0 |
| `docx` | 9.16.2 | MIT |
| `exceljs` | 4.4.0 | MIT |
| `jsdom` | 26.1.0 | MIT |
| `jszip` | 3.10.2 | (MIT OR GPL-3.0-or-later) |
| `lucide-react` | 0.511.0 | ISC |
| `marked` | 15.0.12 | MIT |
| `pako` | 2.2.0 | (MIT AND Zlib) |
| `pdf-lib` | 1.17.1 | MIT |
| `pdfjs-dist` | 4.10.38 | Apache-2.0 |
| `pptxgenjs` | 4.0.1 | MIT |
| `react` | 19.3.1 | MIT |
| `react-dom` | 19.3.1 | MIT |

## Rust / Tauri Native Dependencies (`src-tauri/Cargo.toml`)
- `tauri`, `tauri-plugin-dialog`, `tauri-plugin-fs`, `serde`, `serde_json` — MIT OR Apache-2.0
- macOS printing: `block2`, `dispatch2`, `objc2`, `objc2-app-kit`, `objc2-foundation`, and `objc2-web-kit` — MIT OR Apache-2.0; `tempfile` — MIT OR Apache-2.0; `tokio` — MIT.

## Noto Sans KR Print Text Font
- The searchable PDF text layer uses a static, subsetted Noto Sans KR font, derived from the [upstream Noto CJK family](https://github.com/notofonts/noto-cjk), under the SIL Open Font License 1.1. The font is not used to repaint the visible document.
- The license is available at `src/assets/fonts/NotoSansKR-OFL.txt` and in web and Tauri builds at `licenses/noto-sans-kr.txt`.

## @rhwp/core WebAssembly Engine Notices
- `@rhwp/core` (v0.9.2, MIT) compiles permissive open-source Rust crates (`wasm-bindgen`, `quick-xml`, `cfb`, `flate2`, `encoding_rs`, `usvg`, `svg2pdf`, `resvg`, `ttf-parser`, etc.) and embedded permissive decoders to WebAssembly. Full upstream crate/font notices are included in `@rhwp/core/notices/THIRD_PARTY_LICENSES.md`.
- Print/image codec portions in `@rhwp/core` include software based in part on the work of the Independent JPEG Group (IJG) and Unicode Character Database data under Unicode License v3.
- Trademark notice: "한글", "한컴", "HWP", and "HWPX" are registered trademarks of Hancom Inc. OpenDocs and `@rhwp/core` are independent open-source projects not affiliated with or endorsed by Hancom Inc.

## @silurus/ooxml WebAssembly Engine Notices
- The read-only DOCX, XLSX, and PPTX viewers use `@silurus/ooxml` (v0.91.2, MIT, copyright 2026 Yuki Yokotani).
- ODS original-layout printing uses the matching `@silurus/ooxml-opendocument` WebAssembly reader (v0.91.2, MIT).
- Web and Tauri builds include the upstream licenses and bundled notices at `licenses/silurus-ooxml.txt` and `licenses/silurus-ooxml-opendocument.txt`.
