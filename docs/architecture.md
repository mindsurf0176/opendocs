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
   - `nativeHwp.ts`는 HWP 5.x의 문단과 표를 원본 바이너리에서 수정하고 내보낸 파일을 다시 열어 검증한다. `hwp.ts`는 직접 편집이 불가능한 파일에서 읽기 전용으로 본문을 복원한다.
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

## 원본 양식 편집

DOCX와 HWPX는 열 때 패키지 바이트와 문단별 XML 경로를 함께 보관한다. 같은 이름이 여러 칸에 있어도 원본 파트와 자식 위치로 구분한다. 문단을 나눠 표시 위치가 달라져도 저장 전까지 최초 주소를 유지한다. HWP는 앱과 CLI에서 rhwp를 통해 원본 바이트에 명령을 재생하고 HWP로 저장한다. 부가 스트림이 사라지거나 구조와 서식을 검증할 수 없으면 저장을 중단한다. HWPX 변환은 별도로 내보낼 때만 수행한다.

- `nativeRich.ts`가 문단 주소, 원문, UTF-16 범위와 버전을 검사한다. 편집기는 `sourceEditing.ts`에서 ProseMirror 입력을 기록한다. CLI·MCP·Live Bridge가 같은 명령을 사용하며, `nativeProjection.ts`는 화면에 보여 줄 텍스트와 서식을 갱신한다.
- `nativeXml.ts`는 원본에 순서대로 변경을 적용한다. 서식을 바꿀 때 필요한 구간만 분리하며, HWPX의 공유 글자 모양은 복제한다. 단순 본문 문단의 분리·결합을 지원한다. 필드, 개체 및 복잡한 구조는 주소나 서식을 보장할 수 없으면 원본 저장을 제한한다.
- DOCX는 렌더러가 돌려준 문단 경로와 글자 위치로, 한글은 `HangulSession`이 보관한 쪽과 셀 경로로 입력 위치를 찾는다. 빈 셀처럼 화면 좌표가 없는 문단은 **작성할 칸** 목록에서 선택한다.
- `prepareOriginal`은 편집 미리보기와 저장, **편집한 원본 양식** 인쇄에 같은 변경을 적용한다. **양식 작성**에서는 표 안의 편집 가능한 문단으로 입력을 제한한다. `formLayout.ts`에서 원본과 편집본의 쪽 수, 비편집 영역과 셀 경계를 비교한다. 기본 위치 오차 허용치는 0.35pt다. DOCX에서 빈 줄에 글자를 넣거나 지울 때만 수직 오차를 최대 1.05pt까지 허용한다. DOCX 빈칸의 원래 경계가 없으면 여러 줄 입력은 보수적으로 막는다.
- PPTX는 표시 순서와 슬라이드 관계를 해석하고 해당 도형 ID, 표 좌표, 노트 관계로 대상을 고른다. XLSX는 시트와 셀 주소로 원본을 찾고, 다른 셀에서 참조하는 공유 문자열을 직접 바꾸지 않는다.

- `fitRich.ts`는 입력한 구간을 이후 명령에 맞춰 추적한다. 넘치면 자간, 글자 크기 순으로 조절하고 매번 렌더링을 비교한다. `sheetSlideLayout.ts`는 PPTX의 해당 런과 XLSX의 개별 셀에만 맞춤을 적용한다. XLSX의 Node 검사는 시트와 인쇄 배치 및 Canvas 글자 측정값을 쓰며 브라우저는 인쇄 영역 픽셀도 비교한다.
- `packageXml.ts`는 ZIP 파트를 저장할 때 원래 XML 선언과 앞뒤 공백을 보존한다. 200만 자 이하인 단순 XML의 글자·셀 값·수식을 고치면 원문의 해당 내용만 바꾼 사본을 다시 읽어 편집한 DOM과 대조한다. 두 결과가 같을 때만 원문의 표기를 그대로 쓰고, 서식이나 노드까지 바뀌었으면 수정한 DOM을 직렬화한다. ZIP 압축 결과 전체가 같다는 의미는 아니다.
- `nativeText.ts`는 HWPX에서 상위 표나 셀의 보호 여부를, DOCX에서 콘텐츠 컨트롤의 잠금 여부를 확인한다. 링크·책갈피·주석·필드 등 의미가 달라지는 경계를 가로지르는 치환은 중단한다. 원본 XML을 저장할 때도 범위와 잠금 상태를 다시 확인한다.
- `pdfOriginal.ts`는 단독 콘텐츠 스트림의 지원 가능한 텍스트와 단색 경로, 한 줄 입력란 및 체크박스를 수정한다. `pdfLayout.ts`는 PDF.js로 페이지를 비교해 지정한 영역 밖이 달라지면 저장을 중단한다. 서명되거나 암호화된 원본의 변경은 제한한다. 한 줄 입력란은 원래 기본 서식을 보관하고 한글 표시용 글꼴을 해당 입력란의 표시 스트림에서 참조한다. `pdfFontkit.ts`는 TrueType 글리프를 2바이트 경계에 맞춰 짧은 `loca` 테이블에서 글자 윤곽이 잘리지 않게 한다. PDF에 그린 주석은 화면에서 보이는 영역, 회전, 사용자 단위를 반영한다.

기존 파일은 원본 고정으로 열린다. 구조 변경은 고정을 해제하고 진행하며, 원본에 적용할 수 없는 편집의 경우 지원되는 형식으로 변환 사본을 만들 수 있다. CLI·MCP는 재구성 여부와 경고를 반환한다. 설치된 글꼴이나 조판 엔진이 다르면 XML이 보존돼도 줄바꿈이 달라질 수 있다. 제출용 문서는 [원본 앱 PDF 비교 절차](layout-qa.md)로 최종 출력까지 확인한다.

## 기기 내 조판과 비교

Mac과 iPhone에서 같은 포맷별 렌더러를 실행한다. 문서를 전송하는 Windows 렌더링 서버는 두지 않는다. Windows 데스크톱의 선택적 Office·한글 호출과 테스트 스크립트도 해당 컴퓨터에서만 실행한다.

- `localFonts.ts`는 사용자가 추가한 TTF·OTF의 내부 이름, 굵기, 기울기를 읽고 SHA-256으로 중복을 확인해 IndexedDB에 보관한다. 목록이 바뀌면 열려 있는 문서의 기준 배치도 다시 계산한다. 기기에 추가한 글꼴 파일은 원본이나 PDF에 삽입하지 않는다.
- `documentFonts.ts`가 화면과 배치 검사, 인쇄에 같은 글꼴 후보를 제공한다. 한국어 대체 글꼴은 나눔명조와 Noto Sans KR, Calibri와 Cambria의 대체 글꼴은 각각 Carlito와 Caladea다. 원본에 적힌 글꼴 이름은 유지한다. Node CLI의 글꼴은 실행 환경에 의존한다.
- 한글 렌더링은 rhwp의 문서별 글꼴 환경에 대체 이름을 지정하고 원본 치수를 유지하는 옵션을 사용한다. 인쇄 프레임은 해당 문서에서 필요한 글꼴을 별도로 불러온다. OOXML 엔진은 설치 글꼴을 우선하며 앱 글꼴은 필요할 때 바이트로 공급한다. DOCX·PPTX의 배치 검사에서는 앱 글꼴을 가리키는 임시 번호만 제외한 뒤 글꼴 이름과 서식, 위치, 화면을 비교한다.
- `currentPrintSource`는 원본 형식의 저장 절차를 거친다. `openPrintLayout`은 인쇄와 비교의 공통 진입점이다. `layoutComparison.ts`는 비교할 두 문서의 날짜 기준을 맞추고 같은 쪽을 같은 축척으로 그린다. 전체 쪽 검사는 쪽별 결과만 보관하고 중단한 뒤 이어서 검사할 수 있다. 쪽 안에서는 8픽셀 단위로 인접한 차이를 묶어 탐색한다. 차이 픽셀 수는 개별 픽셀을 기준으로 집계한다. 쪽을 바꾸면 이전 이미지가 해제되고 비교를 닫으면 두 렌더러를 정리한다. 다른 픽셀을 보여 주는 이 화면은 원본 고정 저장 검사와 별도로 동작한다.

PDF 인쇄·편집·조판 비교에서 `pdfResources.ts`가 같은 PDF.js 문자 매핑과 표준 글꼴 경로를 지정한다. 웹과 Tauri는 앱 내부의 `pdfjs/`를 사용하며 CLI는 설치된 `pdfjs-dist`에서 읽는다. 글꼴이 내장되지 않은 문서는 기기의 대체 글꼴에 따라 모양이 달라질 수 있다.

## 원본 앱 출력

`PrintModal`의 원본 앱 출력은 사용자가 요청한 경우에만 `originalRender.ts`를 호출한다. 화면의 문서 상태가 바뀌거나 창을 닫으면 이전 작업의 응답을 무시한다. 출력 파일을 바꾸거나 준비에 실패하면 이전 미리보기와 인쇄 대상을 비운다. 페이지 범위를 바꾸면 같은 PDF에서 새 범위를 추출한다.

- `src-tauri/src/original_renderer`는 문서 형식과 바이트를 받아 별도의 임시 폴더에 사본을 만든다. 일반 macOS 빌드는 Office AppleScript 또는 서명을 확인한 LibreOffice의 로컬 PDF 내보내기를, Windows는 앱에 포함한 `scripts/render-original.ps1`을 호출한다. 한 번에 한 작업만 실행한다. 120초가 지나면 호출한 도우미만 중단한다. 출력 뒤 사본의 바이트와 PDF 헤더를 검사한다.
- 직접 얻은 PDF, 다른 기기에서 가져와 해시를 확인한 ZIP, 사용자가 선택한 참고 PDF를 구분한다. 세 경우 모두 기존 PDF 미리보기에서 열며, 앱을 호출해 얻은 결과만 새 출력 묶음으로 저장할 수 있다. 기기별 조건과 파일 구성은 [원본 앱 출력](layout-qa.md#원본-앱-출력)에 정리했다.
- `useOutputPin`은 탭과 원본 바이트, 편집 상태로 연결을 확인한다. 편집 중인 탭에서 수동 갱신 또는 선택한 자동 갱신만 실행하며 늦은 응답은 폐기한다. 동일 상태를 여러 번 직렬화해도 같은 ZIP 해시가 나오도록 `writePackagePart`가 기존 항목의 수정 시각과 메타데이터를 유지한다.
- LibreOffice는 매번 임시 프로필을 만들고 `SAL_USE_VCLPLUGIN=osx`로 시스템 글꼴을 사용한다. 표준 경로 외의 개발용 설치본은 `OPENDOCS_LIBREOFFICE_APP`에 절대 경로를 지정한다. 프로세스 환경에서만 읽고 같은 서명 조건을 적용한다. 일반 헤드리스 출력은 한글을 추출할 수 있어도 빈칸으로 보일 수 있다.
- `openComparison`은 원본·편집본, PDF·자체 조판, 편집 전후 PDF를 구분한다. `useEditRegions`는 화면에서 지정한 사각형 안의 차이만 별도로 표시하고 원본 래스터와 차이 수는 유지한다. 쪽 수와 용지 크기는 선택한 영역에 관계없이 검사한다.
