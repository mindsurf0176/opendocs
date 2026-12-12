<div align="center">
  <img src="docs/assets/banner.svg" alt="OpenDocs" width="100%" />
  <h1>OpenDocs</h1>
  <p><strong>오프라인 통합 문서 워크스페이스 · AI 에이전트 문서 도구 (CLI · MCP · Live Bridge)</strong></p>
  <p>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-2563eb.svg" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Tauri-v2-24C8DB.svg" alt="Tauri v2" />
    <img src="https://img.shields.io/badge/MCP-11%20Tools-10b981.svg" alt="MCP 11 Tools" />
    <img src="https://img.shields.io/badge/Tests-309%20Unit%20%7C%2038%20E2E-16a34a.svg" alt="309 Unit and 38 E2E Tests" />
    <img src="https://img.shields.io/badge/Platforms-macOS%20%7C%20iOS%20%7C%20Web%20%7C%20CLI-0f172a.svg" alt="Platforms" />
  </p>
  <p>
    <a href="README.md">English</a> | 한국어 ·
    <a href="https://mindsurf0176.github.io/opendocs/">프로젝트 페이지</a> ·
    <a href="docs/agent-guide.md">에이전트 가이드</a> ·
    <a href="PRIVACY.md">개인정보 처리방침</a>
  </p>
</div>

여러 포맷의 문서를 서버 전송 없이 오프라인으로 열고 편집·저장할 수 있는 통합 문서 워크스페이스이자, 같은 포맷 엔진(`src/formats/`)을 공유하는 AI 에이전트 문서 도구(CLI · MCP · Live Bridge)입니다.

## 스크린샷

| 데스크톱 — 홈 | 데스크톱 — 스프레드시트(XLSX) |
| :---: | :---: |
| <img src="docs/assets/mac-home.png" alt="OpenDocs Desktop 홈" width="380" /> | <img src="docs/assets/mac-xlsx.png" alt="OpenDocs XLSX 편집기" width="380" /> |

| iOS — 홈 | iOS — 한글(HWPX) | iOS — 스프레드시트(XLSX) |
| :---: | :---: | :---: |
| <img src="docs/assets/ios-home.png" alt="OpenDocs iOS 홈" width="200" /> | <img src="docs/assets/ios-hwpx.png" alt="OpenDocs iOS HWPX" width="200" /> | <img src="docs/assets/ios-xlsx.png" alt="OpenDocs iOS XLSX" width="200" /> |

## 지원 포맷
- **Word / 한글 문서**: `.docx`, `.hwpx` (KS X 6101 읽기·쓰기), `.hwp` (구형 5.x 바이너리 읽기 → `.hwpx`/`.docx` 저장) — `@rhwp/core` (Rust + WASM, MIT) 기반 `.hwp`/`.hwpx` 원본 양식 보기·인쇄와 텍스트 편집 모드 전환(무손실 국소 XML 패치 연동), 글자 크기·줄 간격, 코드 블록, 가로선, 접이식 문서 목차 패널(DOCX·HWPX 양방향 왕복), 하이퍼링크 팝오버, 이미지 너비 프리셋(25%–100%), A4 페이지 구분 보기 전환, 단어·글자 수(공백 포함/제외)·읽기 시간 상태바
- **스프레드시트**: `.xlsx`, `.ods`(읽기 → `.xlsx` 저장), `.csv`, `.tsv` — 시트 간 수식 참조, `SUMIFS`·`COUNTIFS`·`INDEX`/`MATCH`·`IFNA`·`MOD`·`POWER`·`TRIM`·`MID`·`SUBSTITUTE`, 숫자 표시 형식(천단위·원화·달러·백분율), 글자 색, 선택 행/열 삽입·삭제, 첫 행 고정, 시트 탭 이름 변경, 상대/절대 수식 참조 이동 기반 범위 복사/붙여넣기 및 드래그 채우기 핸들(등차·순환 시리즈), 행/열/시트 전체 선택, 수식 평가 메모이제이션, 대용량 행 가상 스크롤(>80행) (구형 `.xls` 미지원)
- **프레젠테이션**: `.pptx` — **원본 양식**을 선택하면 `@silurus/ooxml`(MIT, Rust/WASM)이 마지막 저장본의 슬라이드 마스터와 일반 차트 등을 로컬에서 렌더링합니다. 원래 글꼴이 없으면 시스템 글꼴로 대체될 수 있으며, 기존 슬라이드 편집과 변환도 계속 사용할 수 있습니다.
- **PDF**: `.pdf` — 렌더링, 사이드바 페이지 썸네일, 선택·드래그 이동·크기 조절(`signature`/`whiteout`/`highlight`) 가능한 텍스트·형광펜·펜·덮어쓰기·메모·손글씨 서명/도장 이미지 삽입, 페이지 회전·순서 변경·빈 페이지 삽입·병합 및 페이지 범위 추출
- **텍스트 / 개발 문서**: `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML 등 (객체 배열 JSON은 XLSX/CSV 변환 지원)

DOCX의 **원본 양식**은 `@silurus/ooxml`로 마지막 저장본의 쪽 나눔, 여백, 머리글·바닥글, 표 등을 로컬에서 표시합니다. **텍스트 편집**으로 전환하면 기존 편집기를 사용합니다. 원본 보기에는 미저장 편집이 반영되지 않으며, 글꼴이 없거나 일부 요소를 지원하지 않으면 Word와 다르게 보일 수 있습니다.

XLSX의 **원본 양식**은 `@silurus/ooxml`로 마지막 저장본의 시트, 셀 서식, 고정 행, 일반 차트 등을 읽기 전용으로 표시합니다. 값이나 수식은 **셀 편집**에서 변경합니다. 쪽 나눔은 인쇄 미리보기에서 확인할 수 있으며, 일부 Excel 기능이나 글꼴은 다르게 보일 수 있습니다.

## 문서 간 변환 및 인쇄 미리보기
- **통합 변환(상단 `변환` 메뉴 · CLI `convert` · MCP `opendocs_convert`)**:
  - **문서(DOCX/HWPX/HWP)** → DOCX, HWPX, PDF, Markdown, HTML, TXT
  - **표(XLSX/ODS/CSV)** → XLSX, CSV, PDF, Markdown, HTML, JSON, DOCX, HWPX
  - **슬라이드(PPTX)** → PDF(슬라이드 도형·텍스트·표·이미지 배치 + 발표자 노트), Markdown, HTML, DOCX, HWPX
  - **PDF** → Markdown, TXT, DOCX, HWPX (제목·목록·정렬된 표 구조화 추출)
  - **텍스트/Markdown/JSON** → DOCX, HWPX, PDF, HTML, MD, TXT (JSON 객체 배열은 XLSX/CSV 추가 지원)
  - CLI/MCP PDF 출력은 로컬 유니코드 TTF/OTF 폰트(`@pdf-lib/fontkit`)를 임베드해 한글 문서를 생성합니다.
- **인쇄 미리보기 및 설정(`Cmd/Ctrl+P`)**:
  - **원본 양식**은 마지막 저장본을 인쇄합니다. DOCX는 페이지 크기·여백·쪽 나눔을 유지하고, PPTX는 지원하는 마스터와 차트를 포함해 원본 크기로 슬라이드 한 장씩 출력합니다. 원본 렌더링이 실패하면 편집 내용으로 미리 보되, 확인하기 전에는 인쇄하지 않습니다.
  - Mac 앱에서는 모든 지원 문서를 **PDF 저장 후 열기**로 내보내고 macOS 미리보기에서 인쇄합니다. **현재 페이지** 또는 `2–5, 8`처럼 범위를 지정하면 미리보기와 PDF에 같은 쪽만 포함됩니다. 웹의 본문 흐름형 문서(예: Markdown, TXT)는 페이지 범위를 시스템 인쇄 창에서 지정합니다.
  - 원본 양식의 **PDF 저장**은 DOCX·PPTX·XLSX 등의 페이지 이미지 위에 검색·복사용 텍스트를 추가합니다. 도형 안의 일부 글자, 차트 라벨, 그림 속 글자 및 글꼴이 지원하지 않는 문자는 검색되지 않을 수 있습니다. 원본 PDF 전체를 저장하면 바이트를 유지하며, 범위를 따로 저장해도 페이지를 이미지로 바꾸지 않습니다.
  - XLSX는 현재 시트 또는 보이는 시트 전체를 인쇄하며, 저장된 인쇄 영역·용지·여백·배율·쪽 나눔·반복 행/열을 반영합니다. 첫·짝수·홀수 페이지의 머리글·바닥글과 쪽 번호 등을 반영합니다. 머리글 이미지·프린터별 설정은 적용하지 않으며 Excel과 쪽 나눔이 다를 수 있습니다. ODS는 셀 서식·인쇄 영역·페이지 스타일을 사용하며 LibreOffice의 고급 인쇄 설정을 모두 재현하지는 않습니다.
  - HWP/HWPX는 원래 용지 크기를 유지하고, 웹 시스템 인쇄에서는 `@rhwp/core` SVG를 사용합니다. 원본 보기에서 시스템에 없는 것으로 보이는 글꼴을 안내합니다. PDF 원본은 용지 크기·잘라낸 영역·회전을 유지합니다.
  - 미저장 변경, 별도 용지 설정, PPTX 발표자 노트 또는 PDF 주석 변경을 포함하려면 **편집 내용**을 선택합니다. 원본에 용지 정보가 없는 CSV/TSV·Markdown·텍스트·JSON·YAML·코드는 현재 내용을 선택한 용지 설정으로 출력합니다.

## 원본 호환성 및 무손실 패치
- **국소 XML 패치(`patchMode: "in-place-xml"`)**: 기존 DOCX·HWPX·PPTX의 텍스트·표 셀·머리글/바닥글·노트 수정과 XLSX의 셀 값·수식 수정(`set_cell` 무스타일·`set_range`, GUI 값 수정 저장 포함)은 원본 ZIP 패키지를 유지한 채 대상 XML만 수정합니다. 미수정 파트(`xl/styles.xml`, `xl/drawings/*`, `xl/printerSettings/*`, 테마, 미수정 시트 등)는 바이트 단위로 그대로 보존됩니다.
- **재구성 저장(`model-rebuild`) 보호**: 국소 패치를 지원하지 않는 변경(`set_block`, `insert_block`, `add_slide`, `set_cell.style`, `merge_cells`, `add_sheet`, 배열 수식 수정 등)은 `model-rebuild`로 전환되며 원본 서식이나 레이아웃이 달라질 수 있습니다.
  - CLI/MCP는 `warnings`와 유실 위험 요소(`lostFeatures`)를 반환하고, `--out <새파일>`이나 `--allow-lossy-overwrite` 없이 서식 있는 원본을 덮어쓰려 하면 중단합니다.
  - 앱 UI에서도 경고 배너를 띄우고 원본 보호를 위해 `<파일명>-edited.<확장자>` 기본 이름으로 '다른 이름으로 저장'으로 전환합니다.
  - CLI/MCP로 기존 파일을 덮어쓸 때는 `.opendocs-history/`에 자동 백업을 남기며 `rollback`으로 복원할 수 있습니다.
- **검증 범위**: **15개 파일 309건의 자동 단위·통합 테스트**(`core.test.ts`, `canvas.test.ts`, `sheetSlide.test.ts`, `docAdapter.test.ts`, `sheetAdapter.test.ts`, `slideAdapter.test.ts`, `wysiwygDoc.test.ts`, `wysiwygXlsx.test.ts`, `wysiwygPptx.test.ts`, `formats.test.ts`, `agent.test.ts`, `pro.test.ts`, `rhwpRenderer.test.ts`, `printPageRange.test.ts`, `odsPrintSettings.test.ts`) 및 **38건의 Playwright GUI E2E 테스트**(HWPX/DOCX/XLSX/PPTX 원본 양식 직접 WYSIWYG 편집, 선택 쪽 PDF 저장, 한글 텍스트 추출, XLSX 머리글·바닥글·인쇄 영역·차트 및 바이트 보존 저장, 390×844 모바일 뷰포트, `@rhwp/core` 한글 `.hwpx` 축소 표시·편집 전환, `@silurus/ooxml` CSP 렌더링, 변환·인쇄 미리보기·덮어쓰기 보호·P2 UX 동작), ZIP 항목 SHA-256 비교, GenOffice·macOS Quick Look 교차 렌더링(실문서 35개 중 34개 CLI 검사 통과), macOS `.app` 번들 빌드, Android 릴리스 `.aab` 빌드, iOS `aarch64` `.xcarchive` 실기기 빌드·설치를 확인했습니다. Microsoft Office와 한컴오피스에서의 직접 교차 열기는 아직 검증하지 않았습니다.
- **통합 Canvas 엔진 (`src/engine/`)**: 단일 좌표계 코어(`layout`, `hitTest`, `commands`, `history`), 한글 IME 프록시 기반 DPR `<canvas>` 문서 렌더러(`UnifiedDocCanvas`), 가시 셀 컬링 시트·벡터 슬라이드 Canvas(`UnifiedSheetCanvas`, `UnifiedSlideCanvas`), `GenOffice`식 `DirtyBlockTracker`, 그리고 `RichDocModel`·`WorkbookModel`·`PresentationModel` 양방향 어댑터/브리지를 포함합니다.

## 실행 방법
Node.js 20+와 `pnpm`이 필요합니다.

```bash
pnpm install
pnpm dev          # 웹 개발 서버 (http://localhost:1420)
pnpm test         # 포맷·에이전트 단위/통합 테스트 (Vitest)
pnpm test:e2e     # 브라우저 GUI E2E 테스트 (Playwright)
pnpm build        # 웹 프로덕션 빌드
pnpm build:cli    # AI 에이전트 CLI / MCP 서버 빌드 (dist-cli/opendocs.mjs)
```

## AI 에이전트 인터페이스 (CLI · MCP · Live Bridge)
- **CLI**: `node dist-cli/opendocs.mjs inspect|read|search|edit|create|convert|diff|validate|pdf-merge|pdf-split|rollback <file>`
- **MCP 서버**: `node dist-cli/opendocs.mjs mcp` (11개 도구 제공, 상세 스키마는 [AGENTS.md](AGENTS.md) 및 [docs/agent-guide.md](docs/agent-guide.md) 참고)
- **앱 내 에이전트 패널**: 상단 `에이전트` 버튼 또는 브라우저 `window.__OPENDOCS_AGENT__` 브리지로 실시간 IR 조회·JSON 패치 적용 가능

## 데스크톱 패키징 (Tauri v2)
`src-tauri/`에 macOS / Windows / Linux 대상 Tauri v2 프로젝트와 오프라인 CSP(Content-Security-Policy) 보안 정책, OS 파일 연결(`docx`, `hwpx`, `hwp`, `xlsx`, `ods`, `pptx`, `pdf`, `md` 등)이 구성되어 있습니다. `.github/workflows/ci.yml`과 `release.yml`에서 CI 검증과 태그 기반 크로스 플랫폼 릴리스 빌드를 자동 실행합니다.

```bash
pnpm tauri dev
pnpm tauri build --bundles app
```

## 배포 · 모바일 UX · 라이선스
- **오픈소스 (GitHub 직접 빌드 데스크톱·웹·CLI·MCP)**: [MIT License](LICENSE) 기반 영구 무료·무광고 오픈소스([src/platform/pro.ts](src/platform/pro.ts)의 `'open-source'` 모드).
- **Mac App Store (`OpenDocs Desktop`)**: 별도 유료 macOS 데스크톱 앱(`app.opendocs.editor.mac`, `$5.99`, 광고·추적 없음).
- **iOS App Store (`OpenDocs`)**: 무료 앱(`app.opendocs.editor`) + 선택형 1회성 `$5.99` Pro 잠금 해제(`VITE_OPENDOCS_EDITION=mobile-store`, [docs/mobile-build.md](docs/mobile-build.md)). `100dvh` 노치 안전 영역·모바일 하단 퀵바·PDF 두 손가락 핀치 줌·iOS 파일 앱 및 Android SAF(`content://`) 연동을 지원합니다.
- 변경 이력은 [CHANGELOG.md](CHANGELOG.md), 보안 정책은 [SECURITY.md](SECURITY.md), 오픈소스 의존성 고지는 [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md), 기여 안내는 [CONTRIBUTING.md](CONTRIBUTING.md)를 참고하세요.
