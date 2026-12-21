<div align="center">
  <a href="https://mindsurf0176.github.io/opendocs/">
    <img src="docs/assets/banner.svg" alt="OpenDocs — 한글, 워드, 엑셀, 파워포인트, PDF를 위한 오프라인 문서 편집기" width="100%">
  </a>
  <p><strong>한글부터 PDF까지, 파일을 올리지 않고 광고 없이 내 기기에서 편집하세요.</strong></p>
  <p>
    <strong>설치 파일 · v0.5.0</strong> &nbsp; <a href="https://github.com/mindsurf0176/opendocs/releases/tag/v0.5.0">전체 파일</a><br>
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_universal.dmg">macOS (DMG)</a> &nbsp;·&nbsp;
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_x64-setup.exe" title="Windows x64 · 게시자 서명 없음">Windows (EXE)</a> &nbsp;·&nbsp;
    <a href="https://github.com/mindsurf0176/opendocs/releases/download/v0.5.0/OpenDocs_0.5.0_amd64.AppImage" title="Linux x86-64 AppImage">Linux</a> &nbsp;·&nbsp;
    <a href="https://apps.apple.com/kr/app/opendocs/id6845835702">iPhone·iPad (App Store)</a>
  </p>
  <p>
    <a href="README.md">English</a> &nbsp;·&nbsp;
    <a href="https://mindsurf0176.github.io/opendocs/#features">편집 화면</a> &nbsp;·&nbsp;
    <a href="#실행-방법">실행 방법</a> &nbsp;·&nbsp;
    <a href="docs/agent-guide.md">CLI와 MCP</a> &nbsp;·&nbsp;
    <a href="https://mindsurf0176.github.io/opendocs/llms.txt">llms.txt</a> &nbsp;·&nbsp;
    <a href="PRIVACY.md">개인정보 처리방침</a> &nbsp;·&nbsp;
    <a href="LICENSE">MIT 라이선스</a>
  </p>
</div>

OpenDocs에서 문서의 문단을 고치고 예산표를 계산하거나, 슬라이드를 발표하고 PDF에 서명할 수 있습니다. 편집기와 CLI, MCP 서버는 같은 문서 엔진을 사용합니다.

[![데스크톱에서 서울 정원 산책 발표 자료를 열고 모바일에서 워드 운영 안내문을 연 OpenDocs 화면](docs/assets/workspace.webp)](https://mindsurf0176.github.io/opendocs/#features)

## 지원 포맷
- **Word / 한글 문서**는 DOCX·HWPX와 지원되는 HWP 5.x를 원래 형식으로 편집하고 저장합니다. 바이너리 편집을 지원하지 않는 HWP는 읽기 전용으로 열립니다. 표에 값을 넣을 때는 **양식 작성**을 선택하세요.
- **스프레드시트**: `.xlsx`, `.ods`(읽기 → `.xlsx` 저장), `.csv`, `.tsv` — 열자마자 **`원본 양식` 직접 편집**(`XlsxWysiwygOverlay`, 실행 취소/다시 실행, 원본 XML 보존 저장)으로 진입하며, 시트 간 수식(`SUMIFS`·`COUNTIFS`·`INDEX`/`MATCH`·`IFNA` 등)과 필요 시 **서식·구조 편집**으로 전환해 숫자 서식·셀 병합·행/열 삽입/삭제·첫 행 고정을 편집할 수 있습니다(구형 `.xls` 미지원).
- **프레젠테이션**: `.pptx` — 열자마자 **`원본 양식` 직접 편집**(`PptxWysiwygOverlay`)으로 진입해 마스터·차트를 유지한 채 텍스트·표 셀·발표자 노트를 원본 XML 패치하며, 실행 취소/다시 실행 동기화, 전체 화면 발표 모드, 필요 시 **구조 편집** 전환을 지원합니다.
- **PDF**: `.pdf` — 렌더링, 글리프 간격·회전·세로쓰기·RTL 검색 강조, 개인정보(주민·전화·이메일·카드·사업자·계좌 및 직접 지정) 영구 삭제 및 재열기 검증, 무손실·균형·최소 압축, 사이드바 페이지 썸네일, 선택·드래그 이동·크기 조절(`signature`/`whiteout`/`highlight`) 가능한 주석 및 손글씨 서명/도장 삽입, 페이지 회전·순서 변경·빈 페이지 삽입·병합·범위 추출
- **텍스트 / 개발 문서**: `.md`, `.txt`, `.json`, `.yaml`, HTML/CSS/JS/TS/Python/XML 등 (객체 배열 JSON은 XLSX/CSV 변환 지원)

DOCX·HWPX·XLSX·PPTX 모두 별도 보기/편집 이중 탭 없이 **원본 양식 위에서 바로 문단·표 셀·수식·머리글/바닥글·노트를 직접 편집**하고 미수정 XML 파트를 그대로 보존해 저장합니다. 로컬 글꼴이 없거나 미지원 복합 개체가 있는 문서는 데스크톱 MS Office·한컴오피스와 차이가 있을 수 있습니다.

## 문서 간 변환 및 인쇄 미리보기
- **통합 변환(상단 `변환` 메뉴 · CLI `convert` · MCP `opendocs_convert`)**:
  - **문서(DOCX/HWPX/HWP)** → DOCX, HWPX, PDF, Markdown, HTML, TXT
  - **표(XLSX/ODS/CSV)** → XLSX, CSV, PDF, Markdown, HTML, JSON, DOCX, HWPX
  - **슬라이드(PPTX)** → PDF(슬라이드 도형·텍스트·표·이미지 배치 + 발표자 노트), Markdown, HTML, DOCX, HWPX
  - **PDF** → Markdown, TXT, DOCX, HWPX (제목·목록·정렬된 표 구조화 추출)
  - **텍스트/Markdown/JSON** → DOCX, HWPX, PDF, HTML, MD, TXT (JSON 객체 배열은 XLSX/CSV 추가 지원)
  - CLI/MCP PDF 출력은 로컬 유니코드 TTF/OTF 폰트(`@pdf-lib/fontkit`)를 임베드해 한글 문서를 생성합니다.
- **인쇄 미리보기 및 설정(`Cmd/Ctrl+P`)**:
  - **양식 비교**는 편집한 HWP·HWPX·DOCX·XLSX·PPTX·PDF를 마지막 저장본과 이 기기에서 비교해 글자 위치, 표 경계, 개체 이동 차이를 분류하고 **커튼 슬라이더·좌우 나란히 보기·투명 겹쳐 보기·연속 확대**를 제공합니다. 한 쪽에 변경이 여러 곳이면 **차이 영역** 양옆 화살표로 확대해 확인하세요. [비교 기준과 한계](docs/layout-qa.md#기기에서-양식-비교)
  - **원본 앱 출력**은 Word·Excel·PowerPoint·한컴 한글에서 만든 PDF를 확인하는 기능입니다. 편집 전에는 도구막대의 **원본 앱**, 편집 중에는 **인쇄 기준 → 원본 앱 출력**으로 엽니다. 일반 Mac 빌드에서는 설치된 Microsoft Office 또는 LibreOffice, Windows에서는 설치된 Office 또는 한글을 사용할 수 있습니다. iPhone이나 자동화가 지원되지 않는 환경에서는 PDF 또는 출력 묶음(ZIP)을 선택하세요. [기기별 사용법과 제한](docs/layout-qa.md#원본-앱-출력)
  - **이 문서에 전체 출력 고정**을 누르면 Mac에서 편집기 옆에 PDF를 표시하고 iPhone에서는 편집 화면과 출력 화면을 전환합니다. 문서를 바꾸면 이전 PDF는 최신 출력에서 제외됩니다. **출력 전후 비교 → 수정 범위 지정**에서 입력한 칸을 표시하면 범위 밖의 차이를 별도로 셉니다.
  - **원본 양식**은 마지막 저장본을 인쇄합니다. DOCX는 페이지 크기·여백·쪽 나눔을 유지하고, PPTX는 지원하는 마스터와 차트를 포함해 원본 크기로 슬라이드 한 장씩 출력합니다. 원본 렌더링이 실패하면 편집 내용으로 미리 보되, 확인하기 전에는 인쇄하지 않습니다.
  - Mac 앱에서는 모든 지원 문서를 **PDF 저장 후 열기**로 내보내고 macOS 미리보기에서 인쇄합니다. **현재 페이지** 또는 `2–5, 8`처럼 범위를 지정하면 미리보기와 PDF에 같은 쪽만 포함됩니다. 웹의 본문 흐름형 문서(예: Markdown, TXT)는 페이지 범위를 시스템 인쇄 창에서 지정합니다.
  - 원본 양식의 **PDF 저장**은 DOCX·PPTX·XLSX 등의 페이지 이미지 위에 검색·복사용 텍스트를 추가합니다. 도형 안의 일부 글자, 차트 라벨, 그림 속 글자 및 글꼴이 지원하지 않는 문자는 검색되지 않을 수 있습니다. 원본 PDF 전체를 저장하면 바이트를 유지하며, 범위를 따로 저장해도 페이지를 이미지로 바꾸지 않습니다.
  - XLSX는 현재 시트 또는 보이는 시트 전체를 인쇄하며, 저장된 인쇄 영역·용지·여백·배율·쪽 나눔·반복 행/열을 반영합니다. 첫·짝수·홀수 페이지의 머리글·바닥글과 쪽 번호 등을 반영합니다. 머리글 이미지·프린터별 설정은 적용하지 않으며 Excel과 쪽 나눔이 다를 수 있습니다. ODS는 셀 서식·인쇄 영역·페이지 스타일을 사용하며 LibreOffice의 고급 인쇄 설정을 모두 재현하지는 않습니다.
  - HWP/HWPX는 원래 용지 크기를 유지하고, 웹 시스템 인쇄에서는 `@rhwp/core` SVG를 사용합니다. 원본 보기에서 시스템에 없는 것으로 보이는 글꼴을 안내합니다. PDF 원본은 용지 크기·잘라낸 영역·회전을 유지합니다.
  - 미저장 변경, 별도 용지 설정, PPTX 발표자 노트 또는 PDF 주석 변경을 포함하려면 **편집 내용**을 선택합니다. 원본에 용지 정보가 없는 CSV/TSV·Markdown·텍스트·JSON·YAML·코드는 현재 내용을 선택한 용지 설정으로 출력합니다.

## 임시 저장과 복구

입력을 계속해도 주기적으로 복구본을 저장합니다. Mac에서 창을 닫을 때 저장하지 못한 입력이 남으면 창을 열어 둡니다. 이때는 안내에 따라 저장 오류를 해결한 뒤 다시 닫으세요.

iPhone에서 파일을 직접 열어 수정하면 **저장**에서 원본과 사본을 선택할 수 있습니다. **원본 선택 후 저장**을 누르고 파일 앱에서 원래 파일을 다시 고르세요. 파일 이름과 내용이 열었을 때 또는 직전 저장 때와 같아야 합니다. 같은 형식으로 저장할 수 있는 64MiB 이하 파일에서 지원합니다. **사본 저장**은 새 이름을 제안하며 현재 탭의 편집 상태를 유지합니다.

파일을 수정하면 탭마다 기기에 임시 저장하고 문서별 마지막 확대율·보기 모드·스크롤·선택 위치까지 기억해 복원합니다. 저장 뒤에는 바이트·SHA-256 일치와 재열기 무결성을 검증한 뒤 변경 표시를 해제합니다. **임시 저장됨**은 기기의 복구본에만 해당합니다. 원본 파일에 변경사항을 쓰려면 **저장**을 누르세요. 탭을 바꾸거나 앱을 가리면 대기 중인 저장을 시작합니다. 저장이 끝나기 전에 앱을 강제 종료하면 마지막 입력은 남지 않을 수 있습니다.

- **홈 → 최근 문서 → 복구**로 마지막 임시 저장본을 엽니다. 시계 모양의 **이전 버전**에서 과거 기록을 최대 5개까지 확인하고 새 탭에 사본으로 열 수 있습니다.
- 임시 저장이 실패하면 탭을 열어 둡니다. 저장 공간을 확보하고 **재시도**하거나 **다른 이름으로 저장**하세요. 원본 형식으로 저장할 수 없는 편집은 별도로 표시됩니다.
- **최근 문서 설정**에서 홈과 사이드바의 목록을 숨기거나 기록 보관 기간을 7일, 30일, 90일로 설정합니다. 기본값은 계속 보관입니다. 기간 만료로 정리할 때 열려 있는 문서와 복구 표시가 있는 문서는 유지합니다. **기록 삭제**는 원본을 유지하고 이 기기의 모든 저장 버전과 임시 저장본을 지웁니다.

## 원본 양식을 유지하며 편집하기

휴대폰에서 한글이나 워드 문단을 누르면 **이전 칸**, **다음 칸**으로 입력 위치를 옮길 수 있습니다. **확대 도움**은 문서 배율을 유지하며 커서 주변을 크게 보여 줍니다. **완료**를 누르면 조합 중이던 글자를 문단에 반영합니다.

워드에서 입력한 글자 때문에 한 줄짜리 본문이 낮아져 다음 내용이 움직이면, 별도 문단 서식이 없는 경우에 한해 원래 높이를 최소 줄 높이로 지정해 다시 검사합니다. 병합 셀의 위치가 모호하면 직접 입력을 막습니다. 큰 파일은 최대 64MiB, 본문 XML 4MiB, 빈칸 16,384개 범위에서 직접 입력 위치를 확인합니다. 확인이 끝나지 않으면 **양식 작성**에서 해당 칸을 고르세요.

**정밀 편집**에서 인쇄 화면의 문구나 빈칸을 고르고 **검사 후 적용**을 누르세요. DOCX·HWP·HWPX 문단과 표, XLSX 일반 셀, PPTX 도형과 표의 내용을 원래 형식으로 바꿉니다. 입력값을 다시 읽고 모든 쪽을 비교해 선택 범위 안에만 차이가 있을 때 **사본 저장**이 열립니다. 글자를 자동으로 줄이거나 원본을 덮어쓰지 않습니다.

기본 비교 기준은 OpenDocs의 인쇄 화면입니다. 같은 앱에서 만든 전체 출력을 고정한 경우 **출력 위 편집**을 사용하세요. 0픽셀은 표시된 기준과 검사 해상도에서 직전 수정 범위 밖의 차이를 가리킵니다. [외부 앱 출력으로 검사하는 법과 한계](docs/layout-qa.md#정밀-편집)

전체 쪽은 최대 144dpi로 검사하고 수정 영역과 주변 3pt를 300dpi로 다시 비교합니다. A3도 80MB 픽셀 버퍼 한도 안에서 나눠 검사합니다. 글자 누락이나 범위 밖 변경이 확인되면 적용을 멈춥니다. 글자 일부가 잘리거나 다른 글자에 가려진 경우는 놓칠 수 있으므로 저장한 파일을 원래 프로그램에서 열어 확인하세요.

문서에 쓰인 글꼴이 기기에 없으면 문서 목록에서 **문서 글꼴 → 글꼴 추가**를 선택하거나, 원본 문서를 바꾸지 않고 대체 글꼴 적용 전후를 나란히·겹쳐서 실시간 비교할 수 있습니다. TTF·OTF 파일은 이 기기의 OpenDocs에만 저장됩니다. [글꼴 적용 범위](docs/layout-qa.md#문서-글꼴)

**스마트 양식·제출 도우미·일괄 처리**: **스마트 양식**은 성명·연락처·주소 등 반복 입력 칸을 의미 단위로 묶어 한 번의 실행 취소 단위로 일괄 채우며(주민번호·계좌 제외 기기 저장 지원), **제출 전 검사**는 편집 화면을 가리지 않는 비차단 도킹 드로어에서 빈칸·서명·잘림/서식 항목을 분류해 원클릭 이동을 제공합니다. **일괄 처리**는 여러 문서의 PDF 순차 변환·혼합 병합·PDF 압축·일괄 인쇄를 처리하며, macOS 네이티브 빌드에서는 메뉴 바 최근 문서·Finder 서비스·`.hwp`/`.hwpx` Quick Look 미리보기 확장(`OpenDocsQuickLook.appex`)과 모바일 가상 키보드 감지 시 툴바 자동 축소를 지원합니다.

기존 HWP·HWPX·DOCX·XLSX·PPTX·PDF를 열면 **원본 고정**이 켜집니다. 한글과 워드에서는 문장 앞뒤의 여백을 누르면 그 줄의 처음이나 끝에 커서가 놓입니다. 휴대폰에서는 두 손가락으로 확대하거나 **맞춤**을 눌러 화면 너비로 돌아갈 수 있습니다.

표는 셀 안쪽을 눌러 입력하세요. 같은 쪽의 편집 가능한 칸을 이동할 때는 Tab과 Shift+Tab을 사용합니다. 워드에서 빈 문단이나 빈 셀의 위치는 메모리에서 별도로 측정하며, 쪽 수와 용지 크기, 현재 쪽의 화면이 그대로일 때만 직접 편집할 수 있습니다. 빈 셀이 선택되지 않으면 **양식 작성**에서 칸을 고르세요.

내용이 넘치면 새로 입력한 부분의 자간과 크기를 조절하거나 해당 셀만 너비에 맞춥니다. 그래도 배치가 달라지면 저장을 멈춥니다. 인쇄 기준에서 **편집한 원본 양식**을 고르면 원래 용지에 수정한 내용을 확인할 수 있습니다.

PDF의 **원본 편집**에서는 지원되는 표준 글꼴의 한 줄 텍스트, 단색 도형의 채우기, 입력란과 체크박스를 바꿀 수 있습니다. 지원되는 한 줄 입력란에 한글을 쓰면 필요한 글자만 PDF에 포함합니다. 편집 후 기본 인쇄 설정은 원래 쪽 크기를 유지합니다. 스캔 이미지와 해석할 수 없는 글꼴은 항목에 표시되지 않습니다. PDF 덮어쓰기는 원문 위에 주석을 추가하므로 민감한 정보를 삭제하는 용도로 쓸 수 없습니다.

- HWP·DOCX·HWPX의 글자와 서식, PPTX의 도형·표·노트, XLSX의 셀 값과 수식을 원본 주소에 적용합니다. 같은 이름이 반복돼도 선택한 위치만 바뀝니다.
- 문단이나 표 구조를 바꾸려면 상단의 자물쇠를 눌러 고정을 해제하세요. **변환 사본 저장**을 선택하면 서식과 배치가 달라질 수 있습니다. 예전 최근 문서에 HWPX 사본만 남아 있다면 **파일 열기**에서 원본 HWP를 다시 선택하세요.
- CLI·MCP에서는 `inspect`로 주소와 버전을 확인하고 `edit --dry-run`으로 변경 내역과 저장 방식을 확인합니다. 재구성이 필요한 경우 별도 파일을 `--out`으로 지정하세요. 기존 파일을 덮어쓸 때 기본으로 `.opendocs-history/`에 백업합니다.

[에이전트 편집 예시](docs/agent-guide.md) · [Word·Excel·PowerPoint·한글의 PDF 출력 비교](docs/layout-qa.md)

글꼴과 앱에 따라 줄바꿈과 쪽 배치가 달라질 수 있습니다. 제출 전에는 실제로 사용할 앱에서 결과를 확인하세요.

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
- **CLI**: `node dist-cli/opendocs.mjs inspect|read|search|edit|create|convert|diff|validate|pdf-merge|pdf-compress|batch-convert|pdf-split|pdf-redact|rollback <file>`
- **MCP 서버**: `node dist-cli/opendocs.mjs mcp` (14개 도구 제공, 상세 스키마는 [AGENTS.md](AGENTS.md) 및 [docs/agent-guide.md](docs/agent-guide.md) 참고)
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
