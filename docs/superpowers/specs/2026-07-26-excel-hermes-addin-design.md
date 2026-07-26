# Excel Hermes Add-in — Design Spec

**Date**: 2026-07-26
**Status**: Approved — ready for implementation planning
**Author**: brainstorming session

## 1. Problem & Goals

Build an Office Web Add-in for Excel that lets users run AI analysis on the
currently selected data in their worksheet, by talking to a local or remote
OpenAI-compatible service called "Hermes".

### Capabilities (all four required)

1. **Chat Q&A over data** — ask natural-language questions about a selected range, see answers streamed in a Markdown chat panel.
2. **Insights** — one click generates a structured findings + suggestions report for the selected range.
3. **Transform** — describe a data reshape in natural language ("wide → long", "aggregate by category"), preview into a ghost sheet, then write to an adjacent empty range without mutating the source.
4. **Formula generation** — natural-language-to-formula, with tool-calling schema, dry-run validation, optional in-cell insertion.

### Non-goals (MVP)

- File uploads / attachments
- Multi-sheet simultaneous operations
- Custom function streaming updates (MVP `=HERMES.Q()` returns a placeholder and requires manual refresh)
- OAuth / Enterprise SSO (Bearer Token only)
- AppSource publication (internal Sideload / Admin Center only)
- Mac native installer for the Bridge (raw binary release instead)
- Telemetry / error reporting to remote services (off by default, not in MVP)

## 2. Architecture

### 2.1 Three-layer model

```
┌─────────────────────────────────────────────────────────────┐
│ Layer 1: Excel Add-in (Office Web Add-in, TS + React)        │
│  - Task Pane (Fluent UI, 4-tab UX)                          │
│  - Custom Functions (=HERMES.Q())                            │
│  - Office.js read/write                                     │
│  - Local writeback queue (FIFO mutex)                       │
└─────────────────────────────────┬───────────────────────────┘
                                  │ HTTP/SSE on localhost:9877
                                  ↓
┌─────────────────────────────────────────────────────────────┐
│ Layer 2: Hermes Bridge (Node.js + TS, single process)       │
│  - Static-serves the Add-in (dev + production)              │
│  - /v1/hermes/chat        (OpenAI-compat passthrough)      │
│  - /v1/hermes/chat/stream (SSE passthrough)                 │
│  - /v1/hermes/config      (metadata, no secrets)           │
│  - /healthz                                                  │
│  - Token vault (OS keychain via keytar)                     │
│  - Retry + circuit-breaker against Hermes                   │
│  - Structured logging (pino, redacted)                      │
└─────────────────────────────────┬───────────────────────────┘
                                  │ HTTPS, OpenAI-compatible
                                  ↓
┌─────────────────────────────────────────────────────────────┐
│ Layer 3: Hermes Service (existing, not built here)          │
│  - Local: hermes serve on http://localhost:8765             │
│  - Remote: https://hermes.example.com (any OAI-compat)       │
└─────────────────────────────────────────────────────────────┘
```

### 2.2 Why a Bridge process

Office Web Add-ins run in a sandboxed web view. They can call any origin
CORS-permitting, but storing tokens in browser storage and trusting the local
sandbox for retry / writeback coordination is fragile. The Bridge is a
trustable local intermediary that:

- Stores Hermes API tokens in OS keychain (not browser storage).
- Exempts the Add-in from CORS vagaries for localhost calls (same-origin via the Bridge port).
- Provides a single bottleneck for serializing Excel writeback events for audit.
- Becomes a generic Hermes client the CLI / future frontends can also use.

## 3. Project Layout

pnpm workspace monorepo with three packages.

```
excel-hermes-plugin/
├── package.json                       # workspace root
├── pnpm-workspace.yaml
├── tsconfig.base.json
├── .npmrc
├── README.md
├── docs/superpowers/specs/...         # this document
├── packages/
│   ├── shared/                        # types, schemas, range serializer
│   │   └── src/{range.ts, schema.ts, openai.ts, config.ts}
│   ├── bridge/                        # Node Fastify service
│   │   └── src/{server.ts, config.ts, hermes-client.ts, vault.ts, logger.ts}
│   └── addin/                         # Office Web Add-in
│       ├── manifest.xml
│       ├── webpack.config.ts
│       └── src/{taskpane/, components/, hooks/, store/, office/, custom-functions/, lib/}
└── scripts/{dev.mjs, build.mjs, package-sideload.mjs}
```

### 3.1 Dependency list (initial)

| Package                                       | Purpose                           |
| --------------------------------------------- | --------------------------------- |
| `fastify`, `@fastify/cors`, `@fastify/static` | Bridge HTTP server                |
| `pino`                                        | Structured logging                |
| `keytar`                                      | OS keychain binding               |
| `opossum`                                     | Circuit breaker for Hermes client |
| `p-retry`                                     | Exponential backoff for retries   |
| `commander`                                   | Bridge CLI                        |
| `tsx` (dev)                                   | Run TS directly in dev            |
| `tsup`                                        | Build shared + bridge to ESM/CJS  |
| `webpack`, `@microsoft/office-addin-*`        | Build Add-in                      |
| `react`, `react-dom`, `@fluentui/react`       | Add-in UI                         |
| `zustand`                                     | Add-in state                      |
| `react-markdown`                              | Render chat                       |
| `office-js` types                             | Office Add-in type defs           |
| `vitest`, `@testing-library/react`, `jsdom`   | Testing                           |
| `nock`                                        | HTTP mocking in tests             |

## 4. Data Flow per Capability

### 4.1 Common skeleton

```
[Excel selection / usedRange]
        │  RangeInspection: sheet, address, shape, csv (head 50),
        │                    numericCols, dateCols, hasHeader
        ↓
[Add-in injects RangeInspection into prompt template]
        │  POST /v1/hermes/chat  (OAI-compat, optional stream)
        ↓
[Bridge retries + forwards to Hermes]
        ↓ (SSE)
[Bridge forwards SSE to Add-in]
        ↓
[Add-in routes to active tab and renders]
        ↓ (only for write-producing flows)
[FIFO mutex → Office.context.workbook mutate]
```

### 4.2 Chat (Q&A)

- User toggles "attach current selection", types message in prompt input.
- Add-in reads `selection` once via `Excel.run`, builds RangeInspection, prepends to user message.
- `stream: true`, SSE chunks append to in-memory `messages[]`, Markdown render.
- No writeback. State holds last 6 turns.

### 4.3 Insights

- User selects range, clicks "Generate insights".
- Non-streaming chat, `response_format: json_schema` for `{ title, findings[], suggestions[] }`.
- Render report cards. Each suggestion card has an action button (e.g. "insert chart") that triggers §4.4 transform flow.

### 4.4 Transform

- Reads full RangeInspection (no truncation).
- OAI chat + tool call `plan_transform` returning `{ source_range, operations[], preview }`.
- Add-in writes preview to a `__hermes_preview__` sheet.
- User confirms → Add-in copies preview to a free adjacent range (auto-detected), then removes ghost sheet.
- Never mutates the source range.

### 4.5 Formula generation

- OAI chat + tool `generate_formula` returning `{ formulas: [{target, expression}], rationale }`.
- Each candidate formula is dry-run validated via a hidden helper cell using `evaluateFormula` semantics; failure shows a red banner per candidate.
- Confirmed formulas are written through the same FIFO mutex.

### 4.6 Writeback coordinator

Add-in maintains a singleton FIFO queue:

- Each `WriteCommand` has a UUID, source capability, payload, appliedAt.
- Mutex prevents two writes against overlapping ranges within 1.5 s window; second write returns `WRITEBACK_CONFLICT`.
- Bridge receives an audit POST after each successful write for telemetry-only logging.

## 5. Hermes Bridge — Internal Spec

### 5.1 Ports and binding

- Single port `127.0.0.1:9877` over **HTTPS** with a locally-generated self-signed certificate (`~/.hermes-bridge/certs/`).
  - HTTPS is mandatory because the Office Add-in manifest (`§6.1`) requires `https://` URLs for Source Location and resources.
  - On first task-pane load the user clicks through one "trust this certificate" prompt (Office web view) and a second for any browser-opened Bridge URLs.
- The same port serves API routes (`/v1/*`, `/healthz`) and Add-in static resources (`/addin/*`).
- The Bridge CLI exposes the cert subject fingerprint via `hermes-bridge doctor` so the user can verify what they're trusting.

### 5.2 Configuration

`~/.hermes-bridge/config.toml`:

```toml
[hermes]
base_url = "http://localhost:8765"          # or https://hermes.example.com
model = "hermes-mini"
timeout_ms = 60000
max_retries = 2

[server]
bind = "127.0.0.1:9877"
log_level = "info"

[vault]
provider = "keychain"                       # keychain | encrypted-file

[privacy]
redact_pii_in_logs = true
log_payload_max_bytes = 0                   # 0 = no payload, metadata only
```

CLI (`commander`):

- `hermes-bridge start | stop | status | logs | doctor | config show|set | token set|erase | version`

### 5.3 Token vault

Two implementations:

- `KeychainVault` (default) — uses `keytar`. Service id `com.excel-hermes-plugin.bridge`.
- `EncryptedFileVault` (fallback if `keytar` build fails) — AES-GCM with machine-fingerprint-derived salt. Stored in `~/.hermes-bridge/vault.enc` with `0600`.

Tokens never appear in config files, environment, or logs.

### 5.4 Hermes client (retry / breaker)

```ts
interface HermesClientOptions {
  baseUrl: string;
  apiKeyFromVault: () => Promise<string | null>;
  model: string;
  timeoutMs: number;
  maxRetries: number;
}

class HermesClient {
  chat(req: ChatRequest): Promise<ChatResponse>;
  streamChat(req: ChatRequest): AsyncIterable<ChatChunk>;
}
```

Retry policy:

- 5xx, 408, 502, 503, 504: exponential backoff 200 ms → 400 ms → 800 ms (max 3 attempts total).
- 429: respect `Retry-After` header, up to 3 attempts.
- 401: do not retry; throw `HERMES_AUTH_FAILED`.
- Other 4xx: do not retry; return error to caller.

Circuit breaker (`opossum`):

- Open after 5 consecutive 5xx, half-open after 30 s, close on first success.

Concurrency limit: a per-instance semaphore defaulting to 4 concurrent in-flight requests to Hermes.

### 5.5 Routes

| Method + Path                                        | Purpose                                                                                  |
| ---------------------------------------------------- | ---------------------------------------------------------------------------------------- |
| `GET /healthz`                                       | Returns `{ status, hermes_configured, hermes_reachable, version }`.                      |
| `GET /addin/*`                                       | Static-serve `packages/addin/dist/*`.                                                    |
| `POST /v1/hermes/chat`                               | Non-streaming call.                                                                      |
| `POST /v1/hermes/chat/stream`                        | SSE passthrough.                                                                         |
| `GET /v1/hermes/config`                              | Returns `baseUrl` (as a relative reference), `model`, `version`. Never includes secrets. |
| `POST /v1/hermes/apply`                              | Audit log endpoint; Add-in posts WriteCommand results here for history.                  |
| `POST /v1/hermes/admin/test`                         | Sends a 1-token test chat; used by the Settings panel.                                   |
| `GET /v1/hermes/custom-function/result?sheet=&cell=` | Polled by the Add-in task pane to retrieve completed `=HERMES.Q()` results (see §6.6).   |

CORS: `origin` allowed list includes Office web domains and the Bridge's own origin. Configurable via `cors_origin` in `[server]`.

### 5.6 Logging

- `pino`, file path: `~/Library/Logs/HermesBridge/bridge.log` (macOS), `%APPDATA%/HermesBridge/logs/bridge.log` (Windows).
- Redacts `authorization`, `choices[*].message.content` from log output.
- Includes `request_id` (UUID v4) per request — surfaced in error responses and shown to users on diagnostic copy.

## 6. Office Add-in — Client Spec

### 6.1 Manifest

- `TaskPaneApp` with `Permissions="ReadWriteDocument"`.
- Custom Function `HERMES.Q` registered under `<VersionOverrides>`.
- All resource URLs point to `https://localhost:9877/addin/*`.
- `DefaultMinVersion="1.4"` (Microsoft 365 channel baseline).

### 6.2 UX (4 tabs)

```
┌─────────────────────────────────────────────┐
│  ⚙ Hermes 助手                [⚙ Settings] │
├─────────────────────────────────────────────┤
│  [Chat] [Insights] [Transform] [Formula]    │
├─────────────────────────────────────────────┤
│  Selected: Sheet1!A1:D24 (54 rows × 4 cols)  │
│  ☑ Attach selection to AI  [Refresh]        │
├─────────────────────────────────────────────┤
│  ... active tab content ...                 │
├─────────────────────────────────────────────┤
│  Prompt input + [Cancel] [Send]             │
└─────────────────────────────────────────────┘
            Footer: model · status · latency · tokens
```

### 6.3 Component layout

- `taskpane/taskpane.tsx` — Office.onReady bootstrap, mounts router.
- `components/ChatPanel.tsx`, `InsightsPanel.tsx`, `TransformPanel.tsx`, `FormulaPanel.tsx`, `SettingsPanel.tsx` (rendered in a separate Dialog via `Office.ui.displayDialogAsync`).
- `hooks/useBridge.ts` — fetch wrapper with auth + retry on 502/503.
- `hooks/useStreamingChat.ts` — consumes SSE chunks.
- `hooks/useSelection.ts` — subscribes to Office selection change events.
- `store/` — zustand store described in §6.5.

### 6.4 Office.js integration

```ts
// office/inspector.ts
async function inspectSelection(): Promise<RangeInspection> { ... }

// office/writer.ts
async function applyWriteCommand(cmd: WriteCommand): Promise<ApplyResult> { ... }
```

- All read/write wrapped in `Excel.run` async context.
- Writes go through an in-app FIFO queue (`writebackQueue`).
- Transform preview uses a temporary `__hermes_preview__` sheet.

### 6.5 State (zustand)

```ts
interface AppState {
  bridgeUrl: string;
  setBridgeUrl(u: string): void;

  selection: RangeInspection | null;
  setSelection(s: RangeInspection | null): void;
  refreshSelection(): Promise<void>;

  chatHistory: ChatMessage[];
  appendChatMessage(m: ChatMessage): void;
  clearChat(): void;

  writebackQueue: WriteCommand[];
  enqueue(cmd: WriteCommand): Promise<ApplyResult>;

  isStreaming: boolean;
  currentError: AppError | null;

  bridgeHealthy: boolean;
  hermesConfigured: boolean;
}
```

### 6.6 =HERMES.Q() custom function

- Synchronous signature: `=HERMES.Q(prompt, range?) → string`.
- First call enqueues a background request via Bridge, returns literal `"__loading__"`.
- The Bridge stores the result keyed by `(sheet, cell)`; the task pane polls `GET /v1/hermes/custom-function/result?sheet=...&cell=...` once per 5 s while any `__loading__` cell exists and displays a notification "N cells ready to refresh — click here". The user then presses F9 (or right-click → Refresh) to re-evaluate and see the final value.
- Streaming custom functions (which would auto-update the cell) are explicitly out of MVP scope and noted in README.
- New Bridge route required: `GET /v1/hermes/custom-function/result` (see §5.5 update below).

### 6.7 Settings panel

- Bridge reachability indicator (from `/healthz`).
- Hermes `base_url` and `model` — read-only display with a "Reconfigure via CLI" hint button.
- Privacy toggles: "send summary only" (hides raw cell values from prompt), "persist chat history" (default on).
- Diagnostics buttons:
  - `Run doctor` — shells out to `hermes-bridge doctor` and shows a categorized report (Network / Keychain / Hermes).
  - `View recent errors` — opens a sub-panel listing the last 20 errors with `request_id`, `code`, `timestamp` and a "Copy diagnostic info" button per row.

### 6.8 i18n

MVP single locale (zh-CN); English strings kept as fallback. All strings go through `useTranslation()` so adding locales later is a copy-paste expansion.

## 7. Error Handling

### 7.1 Bridge → Add-in error protocol

```ts
type BridgeError = {
  code: string; // e.g. 'HERMES_AUTH_FAILED'
  message: string; // developer-facing
  userMessage: string; // zh-CN user-facing
  retriable: boolean;
  details?: Record<string, unknown>;
};
```

| HTTP      | Mapping                                                |
| --------- | ------------------------------------------------------ |
| 400       | User validation — no retry                             |
| 401       | `HERMES_AUTH_FAILED` — no auto-retry                   |
| 408 / 504 | Timeout — retriable                                    |
| 429       | `HERMES_RATE_LIMITED` — retriable, respect Retry-After |
| 500–599   | `HERMES_UNREACHABLE` or upstream 5xx — retriable       |
| 502       | Bridge cannot reach Hermes                             |

### 7.2 Business error codes (`shared/error-codes.ts`)

- `BRIDGE_NOT_RUNNING`
- `HERMES_NOT_CONFIGURED`
- `HERMES_AUTH_FAILED`
- `HERMES_RATE_LIMITED`
- `HERMES_UNREACHABLE`
- `HERMES_TIMEOUT`
- `HERMES_BAD_RESPONSE`
- `HERMES_CONTEXT_TOO_LARGE`
- `OFFICE_PERMISSION_DENIED`
- `OFFICE_INVALID_SELECTION`
- `OFFICE_RANGE_LOCKED`
- `WRITEBACK_CONFLICT`
- `WRITEBACK_PARTIAL_FAIL`
- `INTERNAL_EXCEPTION`

### 7.3 User-visible presentation

| Source            | UX                                                                    |
| ----------------- | --------------------------------------------------------------------- |
| Bridge down       | Red top banner: "⚠ Bridge not running" + Start / Refresh buttons      |
| 401               | Settings banner + "Re-set token" button                               |
| 429               | Inline above panel: "⚡ Rate limited, retrying in N s"                |
| 5xx               | Inline banner: "🚧 Hermes temporarily unavailable (auto-retried N/M)" |
| Truncation notice | Inline: "Data was truncated to first 50 rows"                         |
| Write conflict    | Modal: details + Cancel / Force overwrite                             |
| Unknown           | Red banner + "View logs" / "Copy diagnostic info" buttons             |

### 7.4 Streaming error handling

Four end states for SSE:

1. `DONE` — render completed.
2. Network drop — render the partial, mark "incomplete, can be continued".
3. Server-side business error — SSE event `error` with BridgeError payload.
4. User abort — `AbortController` notifies Bridge (best-effort).

### 7.5 Pre-flight validation

Add-in validates before sending:

- Selection ≥ 1 row and ≤ 5000 rows.
- Prompt length 1–4000 chars.
- Bridge healthy (poll `/healthz`).

Bridge re-validates as the trust boundary.

## 8. Testing Strategy

### 8.1 Frameworks & targets

| Layer        | Framework                         | Coverage target |
| ------------ | --------------------------------- | --------------- |
| `shared`     | vitest                            | 95%+            |
| `bridge`     | vitest + nock                     | 85%+            |
| `addin`      | vitest + @testing-library + jsdom | 70–80%          |
| Optional E2E | Playwright + Office on the web    | smoke           |

Aggregate project minimum: 80% (per `~/.claude/rules/testing.md`).

### 8.2 Test categories

- **Unit** — pure functions: range serializer, schema validators, retry/backoff, vault.
- **Integration** — Bridge routes using nock to mock Hermes (success / auth / retry / SSE multipart).
- **Component** — React panels and hooks with mocked Office.js.
- **Mocks** — `packages/addin/__mocks__/office-js.ts` provides minimal `Excel.run`, `getSelectedRange`, `getRange` setters sufficient for tests.
- **E2E (optional)** — `addin/e2e/chat-happy-path.spec.ts` loads task pane against a local mock Bridge + mock Hermes.

### 8.3 TDD workflow

Mandatory per `~/.claude/rules/testing.md`: red → green → refactor. The `tdd-guide` skill is invoked for every new feature.

## 9. Build, Run, Distribute

### 9.1 Commands

```bash
pnpm dev                              # bridge + addin webpack serve
pnpm build                            # all packages
pnpm test                             # all packages
pnpm test:cov                         # coverage report
pnpm package:sideload                 # release/excel-hermes-addin-{ver}.zip
pnpm --filter bridge dist             # single-file bridge binary
```

### 9.2 Dev loop details

- `shared` builds first via `tsc --watch` + `tsup --watch` to `packages/shared/dist`.
- Bridge (`tsx watch`) re-runs on change and re-imports shared from dist.
- Add-in (`webpack serve --mode development`) watches own files, proxies `/v1/*` to `localhost:9877`.

### 9.3 Sideload distribution

For internal deployment via Microsoft 365 Admin Center:

1. `pnpm package:sideload` produces `release/excel-hermes-addin-0.1.0.zip` with:
   - `manifest.xml` at root
   - `addin/taskpane.html`, `taskpane.js`, `taskpane.css`
   - `assets/icon-{16,32,80}.png`
2. Admin Center uploads the zip and assigns to user group.
3. End users run `hermes-bridge init` once, then `hermes-bridge start`.
4. They accept the self-signed localhost certificate on first task-pane load.

### 9.4 Versioning

- Workspace top-level semver matches `manifest.xml <Version>`.
- Bridge holds its own semver (displayed in settings).
- Add-in only versioned at top level.
- `CHANGELOG.md` updated on every release.

### 9.5 Pre-release checklist

- [ ] `pnpm -r test --coverage` passes, all packages ≥ target.
- [ ] `office-addin-manifest validate` green.
- [ ] Bridge binary boots, `/healthz` returns ok.
- [ ] Smoke against real Hermes: 1 streaming chat + 1 insights generation.
- [ ] Mac Apple Silicon sideload smoke.
- [ ] Excel-on-the-web smoke (temporary tenant).
- [ ] CHANGELOG updated.
- [ ] GitHub Release draft created.

## 10. Implementation Milestones

Sequencing chosen so each step has a working end-to-end demo before the next adds capability.

> **Planning note**: this spec is intentionally a single artifact, but the implementation will be split into **multiple plans** — roughly one plan per "M*" milestone below. The brainstorming-to-plan handoff will produce these plans incrementally rather than one giant plan.

### M0 — Scaffold

- pnpm workspace, three empty packages with `package.json` + tsconfig.
- `pnpm dev` runs three dev processes concurrently.

### M1 — Bridge MVP

- `shared` package with `RangeInspection` type and CSV serializer + tests.
- `bridge` with `/healthz`, `/v1/hermes/chat`, `/v1/hermes/config`.
- CLI commands `init`, `start`, `stop`, `status`, `doctor`.
- Manual curl-driven happy-path test of a non-streaming chat.

### M2 — Add-in shell

- Manifest + webpack + task pane that loads, shows selection status, renders chat history from mocked Bridge.
- Single Chat tab only.

### M3 — Live chat + streaming

- Real Bridge + real Hermes integration.
- SSE streaming, Markdown rendering, cancel button.

### M4 — Insights

- Add Insights tab; non-streaming json_schema response; report cards.

### M5 — Transform + Formula

- Add Transform and Formula tabs.
- Ghost-sheet preview workflow for Transform.
- Tool-calling dry-run validation for Formula.

### M6 — Polish

- Settings Dialog, i18n copy pass, error UX, retry/breaker integration, packaging for Sideload.
- Custom function `=HERMES.Q()` synchronous-stub behavior.
- Bridge HTTPS self-signed cert provisioning in `init`.

### M7 — Distribution prep

- Sideload zip, README, CHANGELOG, release notes.
- Optional Bridge single-file binary via `pkg`.

## 11. Risks

| Risk                                                                 | Mitigation                                                                      |
| -------------------------------------------------------------------- | ------------------------------------------------------------------------------- |
| Custom function streaming unavailable on Mac → UX feels async-broken | Document in README; phase it back into roadmap                                  |
| Users without Node.js cannot run Bridge                              | Ship pre-built Bridge binaries for macOS / Windows                              |
| Hermes protocol changes (drops OAI-compat)                           | `hermes-client.ts` is the only file referencing types; rewrite is bounded       |
| Localhost CORS gets blocked by some Office web policies              | Provide `bind --cors-origin=*` escape hatch + document                          |
| Office 365 update breaks manifest compatibility                      | Pin `DefaultMinVersion` and run a CI matrix of versions quarterly               |
| Token leakage via logs                                               | Pino redacts by default; lint rule preventing raw `console.log` in `bridge/src` |

## 12. Open Questions (deferred)

- Whether the Bridge should bundle a tiny HTTP→stdio transport for plain `hermes` CLI users (out of MVP — would be additive).
- Whether to ship a Docker image of the Bridge for headless / server scenarios.
- Whether to add Office Ribbon buttons beyond the task pane entry point in a later release.
