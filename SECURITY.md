# Security Policy

## Reporting a Vulnerability

If you discover a security vulnerability in OpenDocs, please **do not open a public issue**.

Report it privately via GitHub Security Advisories:

- **Private Advisory**: <https://github.com/mindsurf0176/opendocs/security/advisories/new>

When reporting, include:
- The affected format engine or surface (Desktop GUI, Web, CLI, or MCP server)
- Minimal reproduction steps using synthetic sample files (never attach private or confidential documents)
- Expected vs. actual behavior and relevant version/OS details

## Security Architecture & Supported Scope

OpenDocs is designed around an **offline-first, local-only execution model**:

- **No Cloud Uploads**: Document parsing, conversion, formula evaluation, PDF rendering/signing, and XML patching run completely offline inside your browser, Tauri WebView, or local Node process.
- **Strict Offline CSP**: Desktop builds enforce a Content-Security-Policy without `'unsafe-eval'`, blocking external scripts, network fetches, and telemetry.
- **Eval-Free Formula Evaluation**: Spreadsheet arithmetic evaluation (`safeEvalArithmetic`) uses a pure recursive-descent parser rather than dynamic code evaluation.
- **Sanitized Links**: Hyperlink insertion normalizes URLs and blocks unsafe schemes (`javascript:`, `vbscript:`, `data:`).
- **Source File Protection**: Surgical `in-place-xml` patching is preferred for DOCX, HWPX, PPTX, and XLSX. Operations requiring full model rebuilds warn the user and guard against accidental original overwrites, while CLI/MCP edits create automatic snapshots in `.opendocs-history/`.

| Version | Supported |
| --- | --- |
| `0.1.x` (`main`) | Yes |
