# Third-Party Open Source Licenses

OpenDocs incorporates the following open-source libraries under permissive licenses (MIT, Apache-2.0, ISC, Zlib).

| Package | Version | License |
| --- | --- | --- |
| `tesseract.js-core` | 6.1.2 | Apache-2.0 |
| `@tesseract.js-data/kor`, `@tesseract.js-data/eng` | 1.0.0 | MIT (packages), Apache-2.0 (trained data) |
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

## Bundled PDF resources
- The web and native builds ship PDF.js character maps and standard font data from the installed `pdfjs-dist` package. The original notices are included at `pdfjs/cmaps/LICENSE`, `pdfjs/standard_fonts/LICENSE_FOXIT` and `pdfjs/standard_fonts/LICENSE_LIBERATION`.

## Bundled document fonts
- The searchable PDF text layer uses a static, subsetted Noto Sans KR font, derived from the [upstream Noto CJK family](https://github.com/notofonts/noto-cjk), under the SIL Open Font License 1.1. This font also provides a local fallback for missing Korean sans-serif faces.
- The license is available at `src/assets/fonts/NotoSansKR-OFL.txt` and in web and Tauri builds at `licenses/noto-sans-kr.txt`.
- [Nanum Myeongjo Regular](https://github.com/google/fonts/tree/main/ofl/nanummyeongjo), copyright 2010 NHN Corporation, is bundled unmodified as a local fallback for missing Korean serif faces. See `src/assets/fonts/NanumMyeongjo-OFL.txt` or `licenses/nanum-myeongjo.txt` for its SIL Open Font License 1.1.

- [Carlito](https://github.com/google/fonts/tree/main/ofl/carlito) (copyright 2013 The Carlito Project Authors) and [Caladea](https://github.com/google/fonts/tree/main/ofl/caladea) (copyright 2012 The Caladea Project Authors) are bundled unmodified in regular, bold, italic and bold italic. Their SIL Open Font License 1.1 notices are in `src/assets/fonts/Carlito-OFL.txt` and `Caladea-OFL.txt`, shipped as `licenses/carlito.txt` and `licenses/caladea.txt`.

## @rhwp/core WebAssembly Engine Notices
- `@rhwp/core` (v0.9.2, MIT) compiles permissive open-source Rust crates (`wasm-bindgen`, `quick-xml`, `cfb`, `flate2`, `encoding_rs`, `usvg`, `svg2pdf`, `resvg`, `ttf-parser`, etc.) and embedded permissive decoders to WebAssembly. Full upstream crate/font notices are included in `@rhwp/core/notices/THIRD_PARTY_LICENSES.md`.
- Print/image codec portions in `@rhwp/core` include software based in part on the work of the Independent JPEG Group (IJG) and Unicode Character Database data under Unicode License v3.
- Trademark notice: "한글", "한컴", "HWP", and "HWPX" are registered trademarks of Hancom Inc. OpenDocs and `@rhwp/core` are independent open-source projects not affiliated with or endorsed by Hancom Inc.

## @silurus/ooxml WebAssembly Engine Notices
- The read-only DOCX, XLSX, and PPTX viewers use `@silurus/ooxml` (v0.91.2, MIT, copyright 2026 Yuki Yokotani).
- ODS original-layout printing uses the matching `@silurus/ooxml-opendocument` WebAssembly reader (v0.91.2, MIT).
- Web and Tauri builds include the upstream licenses and bundled notices at `licenses/silurus-ooxml.txt` and `licenses/silurus-ooxml-opendocument.txt`.
