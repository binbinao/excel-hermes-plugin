# Excel Hermes Plugin

Monorepo for an Office Web Add-in that calls a local or remote
Hermes service (OpenAI-compatible) for AI analysis of the
currently-selected Excel range.

## Status

🚧 M0 Scaffold complete. Real features land in M1+.

## Requirements

- Node.js ≥ 20.10
- pnpm ≥ 9

## Workspace layout

- `packages/shared` — types and utilities shared by Add-in and Bridge
- `packages/bridge` — local Node service (Fastify, token vault, Hermes proxy)
- `packages/addin` — Office Web Add-in (Task Pane + Custom Functions)

See `docs/superpowers/specs/2026-07-26-excel-hermes-addin-design.md`
for the full design.

## Quick start

```bash
pnpm install
pnpm dev          # runs shared (vitest --watch), bridge (tsx watch), addin (tsx watch) in parallel
pnpm test         # runs unit tests across all packages
pnpm typecheck    # tsc --noEmit in every package
pnpm lint
pnpm format
```

## Next milestones

- M1: Bridge MVP (`/healthz`, `/v1/hermes/chat`, CLI `init/start/stop/doctor`)
- M2: Add-in shell (manifest, task pane, Fluent UI)
- M3: Live streaming chat end-to-end
- M4: Insights
- M5: Transform + Formula
- M6: Polish, Settings, custom function `=HERMES.Q()`
- M7: Sideload packaging, README polish, release
