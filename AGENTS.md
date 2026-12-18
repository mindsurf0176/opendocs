# AGENTS.md — OpenDocs

OpenDocs는 사람용 GUI 편집기와 **AI 에이전트 특화 문서 인터페이스(CLI · MCP · Live Bridge)**를 하나의 포맷 엔진(`src/formats/`)으로 통합한 프로젝트입니다.

## 에이전트가 문서를 읽고 수정하는 권장 절차

1. **구조 먼저 조회 (`inspect`)**: 대용량 바이너리·XML을 통째로 읽지 말고 주소 지정 가능한 아웃라인(`b:0`, `tbl:0`, `Sheet1!B4`, `slide:1#0`, `page:1`)을 확인합니다.
2. **필요한 슬라이스만 읽기 (`read` / `search`)**: 시트·슬라이드·블록 단위로 Markdown/JSON만 추출합니다.
3. **선언형 JSON 패치 적용 (`edit --dry-run` → `edit`)**: `--dry-run`으로 의미적 Diff와 유효성 검증을 확인한 뒤 저장합니다. DOCX·HWPX는 원본 ZIP의 스타일·여백·미수정 파트를 유지한 채 본문만 패치합니다.
4. **무결성 검증 (`validate` / `diff`)**: 수식 오류(`#ERR`, `#CYCLE!`, `#REF!`)나 패키지 누락 여부를 최종 확인합니다.

## 빠른 명령 (CLI)

```bash
pnpm build:cli
node dist-cli/opendocs.mjs create report.hwpx --title "분기 보고서" --markdown "# 제목\n본문"
node dist-cli/opendocs.mjs inspect report.hwpx
node dist-cli/opendocs.mjs read report.pdf --page 1 --format markdown
node dist-cli/opendocs.mjs search budget.xlsx "클라우드"
node dist-cli/opendocs.mjs edit report.hwpx --ops '[{"op":"set_table_cell","tableIndex":0,"row":1,"col":2,"text":"완료"}]' --dry-run
node dist-cli/opendocs.mjs rollback report.hwpx
node dist-cli/opendocs.mjs convert legacy.hwp modern.hwpx
node dist-cli/opendocs.mjs pdf-merge merged.pdf part1.pdf part2.pdf --mixed
node dist-cli/opendocs.mjs pdf-split merged.pdf --pages "1-2" --out extract.pdf
node dist-cli/opendocs.mjs pdf-compress merged.pdf --out compact.pdf --preset balanced
node dist-cli/opendocs.mjs batch-convert --out-dir ./out report.hwpx draft.docx
node dist-cli/opendocs.mjs pdf-redact report.pdf --out redacted.pdf --categories rrn,phone,email --dry-run
node dist-cli/opendocs.mjs diff before.docx after.docx
node dist-cli/opendocs.mjs validate report.hwpx
```

- `edit`는 DOCX·HWPX·PPTX의 텍스트/표/머리글·바닥글/노트 수정과 XLSX의 셀 값·수식 수정(`set_cell` 무스타일·`set_range`) 시 모델 재빌드 없이 **원본 XML 인플레이스 패치(`patchMode: "in-place-xml"`)**를 우선 사용해 원본 도형·테두리·숫자 표시 형식·프린터 설정·여백·테마를 보존합니다.
- 서식이 포함된 DOCX·HWPX·PPTX·XLSX에 국소 패치를 지원하지 않는 연산(`set_block`, `insert_block`, `add_slide`, `set_cell.style`, `merge_cells`, `add_sheet`, 배열 수식 셀 수정 등)을 적용할 때 `model-rebuild` 경고와 유실 위험 요소 목록(`lostFeatures`)을 반환하며, `--out` 없이 원본을 덮어쓰려 하면 손실 방지를 위해 중단합니다(강제 덮어쓰기 시 `--allow-lossy-overwrite`).
- `edit`로 기존 파일을 덮어쓸 때 `.opendocs-history/`에 자동 백업 스냅샷을 남기며, `rollback`으로 즉시 복원할 수 있습니다.

## MCP 서버 연결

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

상세 연산 스키마와 `window.__OPENDOCS_AGENT__` API는 [docs/agent-guide.md](docs/agent-guide.md)를 참고하세요.
