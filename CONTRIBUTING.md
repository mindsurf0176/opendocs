# Contributing to OpenDocs

Thanks for your interest in OpenDocs.

## Development Setup

Requirements:
- Node.js 20+ and `pnpm`
- Rust toolchain (only required for Tauri desktop builds)

```bash
pnpm install
pnpm dev          # Web dev server (http://localhost:1420)
pnpm typecheck    # TypeScript check
pnpm test         # Format & Agent/MCP regression suite (Vitest)
pnpm build        # Web production bundle
pnpm build:cli    # CLI & MCP server bundle (dist-cli/opendocs.mjs)
```

## Guidelines

- **Keep format engines offline-first**: Do not add cloud uploads, analytics, or external runtime dependencies to the core format engines (`src/formats/`).
- **Preserve original archives**: Prefer surgical `in-place-xml` patching for DOCX, HWPX, PPTX, and XLSX over lossy model rebuilds whenever possible.
- **No private documents in tests**: Write synthetic fixtures in `src/formats/__tests__/` and `src/agent/__tests__/`; never commit real personal or confidential documents.
- **Verify before opening a PR**: Run `pnpm typecheck`, `pnpm test`, `pnpm build`, and `pnpm build:cli` and ensure all checks pass.

## License

By contributing to OpenDocs, you agree that your contributions will be licensed under the [MIT License](LICENSE).
