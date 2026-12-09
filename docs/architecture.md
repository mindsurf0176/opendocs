# OpenDocs Architecture

## Goal
모든 종류의 문서를 단일 앱에서 로컬/오프라인으로 열고, 포맷 특성에 맞는 전용 편집기로 편집한 뒤 원본 또는 표준 포맷으로 저장·내보내기할 수 있는 크로스플랫폼(Web · macOS · Windows · Linux · iOS · Android) 문서 워크스페이스.

## Core Architecture
1. **Cross-platform Runtime**
   - **Frontend & Format Core**: React 19 + TypeScript + Vite (브라우저/PWA에서 즉시 동작).
   - **Native Container (`src-tauri/`)**: Tauri v2 (macOS/Windows/Linux 데스크톱 + iOS/Android 모바일 패키징).
   - **Platform Abstraction (`src/platform/`)**:
     - `fileSystem.ts`: Tauri FS/Dialog → File System Access API → 브라우저 File Input/Blob 다운로드 자동 폴백.
     - `storage.ts`: IndexedDB 기반 최근 문서·로컬 초안 영속 저장.
2. **Format Detection & Engine Layer (`src/formats/`)**
   - `registry.ts`: 확장자 + 매직 바이트(ZIP 내부 엔트리 검사, `%PDF-`, OLE2 `D0 CF 11 E0`) 기반 포맷 자동 판별.
   - `text.ts`: Markdown, TXT, JSON, YAML, HTML, XML, 코드 파일 UTF-8 라운드트립.
   - `docx.ts`: `jszip` 기반 OOXML(`word/document.xml`, rels, media) 파싱 → TipTap HTML/노드 변환, `docx` 패키지로 표준 `.docx` 직렬화.
   - `hwpx.ts`: KS X 6101 OWPML(`Contents/header.xml`, `Contents/section*.xml`, `BinData/*`) 파싱 및 표준 `.hwpx` ZIP(`mimetype` 무압축, `META-INF/container.xml`, `Contents/content.hpf`, `header.xml`, `section0.xml`) 생성.
   - `hwp.ts`: 레거시 바이너리 HWP 5.x(OLE2 CFB + zlib Raw 압축 레코드) 읽기 지원. 편집 후 표준 `.hwpx` 또는 `.docx`로 저장(암호화/DRM 문서는 안전하게 안내).
   - `spreadsheet.ts` & `xlsxInPlace.ts`: `exceljs` 파싱/직렬화 + 원본 ZIP 유지 국소 셀 XML 패치(`in-place-xml`, 도형·테두리·숫자 표시 형식·프린터 설정 보존, 수식 캐시 갱신 및 `fullCalcOnLoad` 설정) + RFC-4180 CSV/TSV + `jszip` 기반 `.ods` XML 직접 파서 + 내장 수식 계산기.
   - `inPlaceXml.ts` & `officeFeatures.ts`: DOCX·HWPX·PPTX·XLSX 국소 XML 패치 엔진과 `model-rebuild` 전환 시 원본 보존 요소 탐지·덮어쓰기 보호 계층.
   - `pptx.ts`: `jszip` 기반 OpenXML 슬라이드(`ppt/slides/slide*.xml`, 노트, 이미지, EMU 좌표) 파싱 + `pptxgenjs` 기반 표준 `.pptx` 저장.
   - `pdf.ts`: `pdfjs-dist` HiDPI 렌더링 + `pdf-lib` 페이지 조작(회전·순서변경·삭제·빈 페이지 추가·PDF 병합) 및 주석(텍스트·하이라이트·자유 드로잉·메모) 굽기(한글 등 비-WinAnsi 텍스트는 고해상도 래스터 오버레이로 안전 인코딩).
3. **Format-Specific Editors (`src/editors/`)**
   - `TextEditor.tsx`: CodeMirror 6 + Markdown 편집/분할/미리보기 + JSON/YAML 구문 검증.
   - `RichDocEditor.tsx`: TipTap 기반 페이지형 리치 텍스트 편집기(DOCX, HWPX, HWP 공통 편집 + 표/이미지/서식/내보내기).
   - `SpreadsheetEditor.tsx`: 수식 입력줄, 다중 시트 탭, 셀 서식, 행/열 추가·삭제, 키보드·터치 탐색.
   - `PresentationEditor.tsx`: 슬라이드 썸네일 레일, 16:9 인터랙티브 캔버스(드래그·리사이즈·인라인 편집), 발표자 노트, 전체화면 발표 모드.
   - `PdfEditor.tsx`: 페이지 썸네일·확대/축소, 텍스트/하이라이트/펜/메모 주석, 페이지 회전·재정렬·삭제·추가·병합.
