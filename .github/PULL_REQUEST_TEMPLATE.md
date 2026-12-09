## Summary
Describe the changes and motivation cleanly.

## Checklist
- [ ] Keeps format engines (`src/formats/`) offline-first with no cloud uploads or eval usage
- [ ] Preserves original archives (`in-place-xml`) or updates lossy-rebuild warnings/guards appropriately
- [ ] Uses synthetic test fixtures only (no private/confidential documents or hardcoded local filesystem paths)
- [ ] `pnpm typecheck` passes
- [ ] `pnpm test` passes
- [ ] `pnpm build` & `pnpm build:cli` pass
- [ ] `pnpm test:e2e` passes (or note why skipped)
