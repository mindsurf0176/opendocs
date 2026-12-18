# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in OpenDocs, please **do not open a public issue**.

Report it privately via GitHub Security Advisories:

- **Private Advisory**: <https://github.com/mindsurf0176/opendocs/security/advisories/new>

When reporting, include:
- The affected format engine or surface (Desktop GUI, Web, CLI, or MCP server)
- Minimal reproduction steps using synthetic sample files (never attach private or confidential documents)
- Expected vs. actual behavior and relevant version/OS details
- The effect on the user, the actions required and any permissions already granted
- Whether the issue affects the original file, an exported copy or only the preview

Remove credentials, personal paths and document contents from diagnostics. Use
synthetic files and a local environment that you control. This reporting channel
does not promise payment or authorize testing third-party systems.

보안 문제는 위 비공개 제보 링크를 이용해 주세요. 재현용 문서는 가상 정보로 만들고,
로그와 화면에서 개인 정보와 인증 정보를 지워 주세요. 이 안내는 금전 보상을 약속하지 않습니다.

## Private review checklist

- Record the affected build, platform, document format and impact. Keep the
  report private while assessing the issue.
- Reproduce with a minimal synthetic document. Check the original file's
  digest before and after the operation and inspect the reopened copy.
- Distinguish incorrect output from a security impact. Record evidence for
  any unintended access, disclosure, modification or loss of availability.
- Add a regression test and record the first fixed build, remaining limitations
  and verification results before coordinating disclosure with the reporter.

## Security Architecture & Supported Scope

OpenDocs is designed around an **offline-first, local-only execution model**:

- **No Cloud Uploads**: Document parsing, conversion, formula evaluation, PDF rendering/signing, and XML patching run completely offline inside your browser, Tauri WebView, or local Node process.
- **Strict Offline CSP**: Desktop builds enforce a Content-Security-Policy without `'unsafe-eval'`, blocking external scripts, network fetches, and telemetry.
- **Eval-Free Formula Evaluation**: Spreadsheet arithmetic evaluation (`safeEvalArithmetic`) uses a pure recursive-descent parser rather than dynamic code evaluation.
- **Sanitized Links**: Hyperlink insertion normalizes URLs and blocks unsafe schemes (`javascript:`, `vbscript:`, `data:`).
- **Source File Protection**: Surgical `in-place-xml` patching is preferred for DOCX, HWPX, PPTX, and XLSX. Operations requiring full model rebuilds warn the user and guard against accidental original overwrites, while CLI/MCP edits create automatic snapshots in `.opendocs-history/`.

| Version | Supported |
| --- | --- |
| `0.1.x` | Yes |

For development builds on `main`, include the exact commit and any local
changes. For a packaged build, include the version and build number.
