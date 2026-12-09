# OpenDocs

[English](README.md) | 한국어

여러 포맷의 문서를 한 앱에서 오프라인으로 열고 편집·저장할 수 있는 문서 워크스페이스이자, 같은 포맷 엔진(`src/formats/`)을 공유하는 AI 에이전트 문서 도구(CLI · MCP · Live Bridge)입니다.

## 지원 포맷
- **Word / 한글 문서**: `.docx`, `.hwpx` (KS X 6101 읽기·쓰기), `.hwp` (구형 5.x 바이너리 읽기 → `.hwpx`/`.docx` 저장) — 글자 크기·줄 간격, 코드 블록, 가로선, 접이식 문서 목차 패널(DOCX·HWPX 양방향 왕복), 하이퍼링크 팝오버, 이미지 너비 프리셋(25%–100%), A4 페이지 구분 보기 전환, 단어·글자 수(공백 포함/제외)·읽기 시간 상태바
- **스프레드시트**: `.xlsx`, `.ods`(읽기 → `.xlsx` 저장), `.csv`, `.tsv` — 시트 간 수식 참조, `SUMIFS`·`COUNTIFS`·`INDEX`/`MATCH`·`IFNA`·`MOD`·`POWER`·`TRIM`·`MID`·`SUBSTITUTE`, 숫자 표시 형식(천단위·원화·달러·백분율), 글자 색, 선택 행/열 삽입·삭제, 첫 행 고정, 시트 탭 이름 변경, 상대/절대 수식 참조 이동 기반 범위 복사/붙여넣기 및 드래그 채우기 핸들(등차·순환 시리즈), 행/열/시트 전체 선택, 수식 평가 메모이제이션, 대용량 행 가상 스크롤(>80행) (구형 `.xls` 미지원)
- **프레젠테이션**: `.pptx` — 도형 내부 텍스트 편집·라운드트립, 요소 복제(`Cmd/Ctrl+D`), 방향키 미세 이동(`1%`/`Shift 5%`)·`Delete` 삭제, 드래그 스냅 가이드선, 슬라이드 표 행/열 편집, 캔버스 정렬·레이어 순서 조정, 슬라이드 순서 변경, 발표자 노트, 전체화면 발표 모드
- **PDF**: `.pdf` — 렌더링, 사이드바 페이지 썸네일, 선택·드래그 이동·크기 조절(`signature`/`whiteout`/`highlight`) 가능한 텍스트·형광펜·펜·덮어쓰기·메모·손글씨 서명/도장 이미지 삽입, 페이지 회전·순서 변경·빈 페이지 삽입·병합 및 페이지 범위 추출
- **텍스트 / 개발 문서**: `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML 등 (객체 배열 JSON은 XLSX/CSV 변환 지원)

## 문서 간 변환 및 인쇄 미리보기
- **통합 변환(상단 `변환` 메뉴 · CLI `convert` · MCP `opendocs_convert`)**:
  - **문서(DOCX/HWPX/HWP)** → DOCX, HWPX, PDF, Markdown, HTML, TXT
  - **표(XLSX/ODS/CSV)** → XLSX, CSV, PDF, Markdown, HTML, JSON, DOCX, HWPX
  - **슬라이드(PPTX)** → PDF(슬라이드 도형·텍스트·표·이미지 배치 + 발표자 노트), Markdown, HTML, DOCX, HWPX
  - **PDF** → Markdown, TXT, DOCX, HWPX (제목·목록·정렬된 표 구조화 추출)
  - **텍스트/Markdown/JSON** → DOCX, HWPX, PDF, HTML, MD, TXT (JSON 객체 배열은 XLSX/CSV 추가 지원)
  - CLI/MCP PDF 출력은 로컬 유니코드 TTF/OTF 폰트(`@pdf-lib/fontkit`)를 임베드해 한글 문서를 생성합니다.
- **인쇄 미리보기 및 설정(`Cmd/Ctrl+P`)**:
  - 실시간 미리보기 프레임과 함께 용지 크기(`A4`, `Letter`, `B5`), 세로/가로 방향, 여백(`10`/`18`/`25`mm), 배율(`60~130%`), 머리글·바닥글·페이지 번호 표시, 시트 현재/전체 및 눈금선 옵션, 슬라이드 발표자 노트 인쇄, PDF 주석 포함 페이지 출력을 지원합니다.

## 원본 호환성 및 무손실 패치
- **국소 XML 패치(`patchMode: "in-place-xml"`)**: 기존 DOCX·HWPX·PPTX의 텍스트·표 셀·머리글/바닥글·노트 수정과 XLSX의 셀 값·수식 수정(`set_cell` 무스타일·`set_range`, GUI 값 수정 저장 포함)은 원본 ZIP 패키지를 유지한 채 대상 XML만 수정합니다. 미수정 파트(`xl/styles.xml`, `xl/drawings/*`, `xl/printerSettings/*`, 테마, 미수정 시트 등)는 바이트 단위로 그대로 보존됩니다.
- **재구성 저장(`model-rebuild`) 보호**: 국소 패치를 지원하지 않는 변경(`set_block`, `insert_block`, `add_slide`, `set_cell.style`, `merge_cells`, `add_sheet`, 배열 수식 수정 등)은 `model-rebuild`로 전환되며 원본 서식이나 레이아웃이 달라질 수 있습니다.
  - CLI/MCP는 `warnings`와 유실 위험 요소(`lostFeatures`)를 반환하고, `--out <새파일>`이나 `--allow-lossy-overwrite` 없이 서식 있는 원본을 덮어쓰려 하면 중단합니다.
  - 앱 UI에서도 경고 배너를 띄우고 원본 보호를 위해 `<파일명>-edited.<확장자>` 기본 이름으로 '다른 이름으로 저장'으로 전환합니다.
  - CLI/MCP로 기존 파일을 덮어쓸 때는 `.opendocs-history/`에 자동 백업을 남기며 `rollback`으로 복원할 수 있습니다.
- **검증 범위**: 자동 단위/통합 회귀 테스트 35건(`formats.test.ts`, `agent.test.ts`, `pro.test.ts`) 및 Playwright GUI E2E 테스트 10건(390×844 모바일 뷰포트, 문서 간 변환·HWPX/DOCX/PPTX 도형/PDF 서명 왕복·PPTX→PDF 슬라이드 요소 배치·PDF 구조화 HTML·무-eval 산술 파서·인쇄 미리보기·4종 국소 패치 및 덮어쓰기 보호·P2 편집기 4종 UX 동작), ZIP 항목 SHA-256 비교, GenOffice 및 macOS Quick Look 교차 렌더링(실문서 35개 중 34개 CLI 검사 통과, PDF 1개는 `startxref`/`%%EOF` 누락으로 미열림), macOS `.app` 번들 빌드, Android 디버그 APK 빌드(`aarch64`), 서명 없는 iOS `aarch64` `.xcarchive` 빌드 및 iOS 타깃(`aarch64-apple-ios`, `aarch64-apple-ios-sim`) Rust 크로스 체크를 확인했습니다. Microsoft Office와 한컴오피스에서의 직접 교차 열기, 서명된 `.ipa` 내보내기, 모바일 실기기 결제는 아직 검증하지 않았습니다.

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
- **데스크톱·웹·CLI·MCP**: [MIT License](LICENSE) 기반 영구 무료·무광고 오픈소스 공개(`src/platform/pro.ts`의 `'open-source'` 모드).
- **모바일(iOS / Android)**: `100dvh` 노치 안전 영역·모바일 하단 퀵바·PDF 두 손가락 핀치 줌·Android SAF(`content://`) 및 iOS 파일 연동을 지원하며, 스토어 배포 시 `VITE_OPENDOCS_EDITION=mobile-store` 기반 광고·추적 없는 1회성 Pro 잠금 해제 인터페이스로 분리됩니다([docs/mobile-build.md](docs/mobile-build.md)).
- 변경 이력은 [CHANGELOG.md](CHANGELOG.md), 보안 정책은 [SECURITY.md](SECURITY.md), 오픈소스 의존성 고지는 [THIRD-PARTY-LICENSES.md](THIRD-PARTY-LICENSES.md), 기여 안내는 [CONTRIBUTING.md](CONTRIBUTING.md)를 참고하세요.
