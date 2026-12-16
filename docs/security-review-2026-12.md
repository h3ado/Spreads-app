# Security review, December 2026 (Phase 7 wave T)

Scope: `server/` (index, page-token, local-only, validate, csp, sandbox-csp, env, ai-proxy,
market-proxy + `market/`, `edgar/`, `connections/`, `collab/`), the Electron shell
(`electron/*.cjs`) and the AI tools (`src/ai/tools/`, prompts and the proposal loop).
Fixes are tested in `tests/server/security-review.test.ts` (SR-nn below), plus
`tests/app/page-token.test.ts`.

Threat model as before (CLAUDE.md, Wave 4c): the server binds to 127.0.0.1; other web sites,
the same-origin script sandbox, other devices in LAN mode, and text inside workbooks are not
trusted.

## Findings

| ID | Area | Issue | Severity | Fixed in commit / reason left |
|---|---|---|---|---|
| SR-01 | SSRF guard (`connections/net.mjs`) | `isPrivateAddress` let through IPv6 forms that carry or lead to an IPv4 address: SIIT `::ffff:0:a.b.c.d`, Teredo `2001:0::/32`, local-use NAT64 `64:ff9b:1::/48`; also 6to4 relay `192.88.99.0/24`. Decimal, octal, hex, short (`127.1`), `0`, `0.0.0.0` and `::ffff:127.0.0.1` were already refused (WHATWG URL normalises them) and are now tested. | Low | 908e6b6 |
| SR-02 | Page token (`page-token.mjs`) | The `?page=` form was accepted on every `/api/*` request, not only the WebSocket handshake, so a token in a REST URL could reach history, logs or Referer headers. Now only with `Upgrade: websocket`. | Low | 908e6b6 |
| SR-03 | Page CSP (`csp.mjs`, `index.mjs`) | Production pages had the policy only as a `<meta>` tag: no `frame-ancestors` (another site could frame `localhost:4173`, clickjacking), no `X-Frame-Options`; `connect-src` allowed any `https:`/`ws:`/`wss:` host; no `object-src`/`base-uri` in the production policy. Now: `connect-src 'self'`, `object-src 'none'`, `base-uri 'self'`; production pages also get the policy as a header with `frame-ancestors 'self'`, plus `X-Frame-Options: SAMEORIGIN` and `Referrer-Policy: same-origin` on every file; the dev policy has `frame-ancestors 'self'`. Static serving moved to `server/static.mjs` (path traversal, NUL and bad encodings tested). | Medium | 908e6b6 |
| SR-04 | Both servers | An `/api/` path no endpoint answered fell through to the app shell with 200 (Vite: page fallback). Now a JSON 404. | Info | 908e6b6 |
| SR-05 | AI proxy errors (`ai-proxy.mjs`) | `describeError` passed SDK/API error text to the page unscrubbed. Now the configured `ANTHROPIC_API_KEY` / `ANTHROPIC_AUTH_TOKEN`, `key=`/`token=` query values and `sk-ant-…` strings are redacted, capped at 2,000 characters. No case of a key in a message was found; this is defence in depth. | Low | 908e6b6 |
| SR-06 | Electron session (`main.cjs`, `core.cjs`) | No `setPermissionCheckHandler`: Electron then answers every synchronous permission check (`navigator.permissions.query`, device APIs) as granted. Requests and checks now share `core.permissionAllowed` (app origin; clipboard and full screen only), and `setDevicePermissionHandler` refuses USB/HID/serial/Bluetooth. | Medium | 2910754 |
| SR-07 | Electron CSP (`main.cjs`) | The shell skipped its own policy whenever the server sent one; with SR-03 that would have dropped the shell's stricter `form-action 'none'` / `frame-src` on pages. The shell's policy is now added beside the server's (`core.withShellCsp`); only the script sandbox worker keeps its own alone (it needs `'unsafe-eval'`). | Low | 2910754 |
| SR-08 | AI prompt framing (`src/ai/request.ts`, `actions/context.ts`, `agent/runner.ts`) | Workbook text went into tagged blocks (`<workbook_context>`, `<sheet_context>`, `<error_context>`, task-mode JSON, `=AI()` `<input>`) through `JSON.stringify`, which leaves `<` and `>` alone: a cell or sheet name containing `</sheet_context>` could close the untrusted block and write text outside it. Now `promptJson` (`<`/`>`, same JSON value) and `promptText` (look-alike ‹ ›) in `src/ai/prompt-safe.ts`. `<explain_payload>` and `<variance_payload>` already escaped. | Medium | 258cca8 |
| SR-09 | Body size and input validation | Body caps checked: AI 4 MB, connections 256 KB, market (`MAX_MARKET_BODY_BYTES`), collab 4–16 KB per route and `MAX_UPLOAD_BYTES` for shares and the socket, EDGAR is GET only. Strict field allow-lists in `validate.mjs`, `connections/validate.mjs`, `market/validate.mjs`, `edgar/validate.mjs`. | – | No issue |
| SR-10 | Route guards | Every `/api/*` route passes `guardPageToken` first (both servers); AI, market, EDGAR and connections also require a loopback peer and `checkOrigin` (Host + Origin + Sec-Fetch-Site); collab REST checks Origin/Host per request and the socket checks Origin, page token and session. | – | No issue |
| SR-11 | Bind address | Default bind is 127.0.0.1 (prod) / Vite's localhost (dev); 0.0.0.0 only with an explicit `COLLAB_BIND` in LAN mode or `HOST`. A non-loopback `HOST` now prints a warning; the API still refuses foreign Host headers. Desktop forces `HOST=127.0.0.1` and strips `*_ALLOWED_HOSTS`. | Info | 908e6b6 (warning) |
| SR-12 | Redirects and DNS rebinding | `guardedFetch` resolves, checks every address, pins the socket to the checked address, re-checks each redirect (max 5; market 3 with a host allow-list), drops secret headers across origins. Private addresses are refused unless `CONN_ALLOW_PRIVATE=1` (deliberate, documented). | – | No issue |
| SR-13 | Path traversal | Production static files stay inside `dist/` (tested); collab document folders need `^[A-Za-z0-9_-]{16,64}$` ids; desktop backup segments are validated and real paths kept inside the chosen folder (`electron/backup.cjs`); desktop Save writes only `.sheet` files the window opened or saved through a dialog. | – | No issue |
| SR-14 | Header injection | Outgoing headers come from fixed code, validated `.env.local` values (`CONN_*_HEADERS` names checked, CR/LF refused; `SEC_USER_AGENT` printable ASCII) or `URLSearchParams`. No request input is written into a response header. | – | No issue |
| SR-15 | ReDoS | Server and shell regexes are anchored and linear; the two with nested `[\s\S]*?` are in the AI_FAKE stand-ins (dev only, input from the local page). | – | No issue |
| SR-16 | Secrets in logs | Market and EDGAR errors go through `scrubSecrets`; connections through `scrub(source)`; unexpected errors log only the error class; `.env` loading logs variable names only; collab logs no tokens (hashes stored). | – | No issue |
| SR-17 | Script / plugin sandbox CSP | `sandbox-csp.mjs`: `default-src 'none'; script-src 'self' 'unsafe-eval'; connect-src 'none'` unless the workbook's scripts were allowed the network, and never for another device. The only iframe is the print frame (about:blank, same-origin, escaped HTML, inherits the page CSP). | – | No issue |
| SR-18 | AI write tools | All 21 write tools (`WRITE_TOOLS`) go through `prepareChange` → `previewChange` (no workbook writes; a query preview runs the query read-only) → a proposal the user approves (`AssistantSession.propose`), applied as one undo group. Auto-apply is a per-session switch the user ticks in the panel, never read from a workbook. Task mode caps one applied proposal per step. Control tools exist only in task/audit modes and are answered by app code. | – | No issue |
| SR-19 | AI tool reach | Read tools read the workbook, the reference graph and DuckDB. `query_data_table` uses the same guarded SELECT as `=SQL()` (`src/data/db/guard.ts`: lexical + DuckDB-AST checks, no file/URL table functions, extension autoload off). Query tools take sources only from a range, a saved query or a data table. No tool calls `fetch`, storage or the file system. | – | No issue |
| SR-20 | Known gap kept | Cookies are not port-scoped, so another localhost site could overwrite `sa_page` (a `__Host-` cookie needs HTTPS). Unchanged from Wave 4c. | Low | Left: needs HTTPS on localhost |
| SR-21 | Login rate limit | Collab sign-in is rate-limited only for other devices in LAN mode; local clients are trusted. | Info | Left: by design (this Mac only by default) |

Severity: Medium = a realistic path to the owner's data or session given another bug or a
hostile workbook; Low = defence in depth; Info = correctness/hygiene.

## Addendum: internet relay (Phase 7 P7e, 2026-12-16)

Internet collaboration adds a relay the user runs on their own machine (`server/relay/`), an
end-to-end encryption layer in the page (`src/collab/relay/`) and a pipe from the local
server to the relay (`server/collab/relay-proxy.mjs`). Tested in `tests/relay/` (relay,
crypto, adapter + sync client against a real relay, proxy) and
`tests/e2e/flows/collab-internet.spec.ts`.

**Assets.** Workbook contents and every change; display names and cursors; the room key;
the owner, write and read tokens; the relay's availability; this computer's network position.

**Trust.** The relay operator is the user, but the relay host (a VPS) and the network path
are not trusted for confidentiality or integrity. People holding a link are trusted as far as
their token allows (view or edit), as with LAN links. Other web sites, the script sandbox and
other LAN devices are untrusted, as before.

| ID | Threat | Mitigation | Residual |
|---|---|---|---|
| RL-01 | Relay host or network reads workbooks | AES-256-GCM in the browser with a key only in the link's fragment; names, presence and snapshots sealed too; the relay stores `{seq, ct}` and token hashes (e2e greps its files for a marker value) | Sizes, timing, number of people and their IP addresses are visible to the relay |
| RL-02 | Relay alters, reorders, replays or moves messages | Associated data `room|kind|seq` with every seal; contiguous sequence check on ops, acks and catch-ups; per-sender increasing counters on presence; a failure is refused and the client reloads the relay's state | A malicious relay can withhold messages, drop the room, or show different clients different (each authentic) histories; replica hashes compared by the relay are not proof against that |
| RL-03 | Key leaks through URLs, Referer, logs | Key and token only in `#fragment`; the app strips it from the address bar on arrival (`#doc=r-…` stays); tokens sent in the first WebSocket message, never a URL; relay and proxy logs carry event names and short room ids only (tests assert no token, payload or room id in relay logs and no secret in any request URL) | A link pasted into chat, email or a screenshot is the whole capability: use a passphrase, rotate |
| RL-04 | Leaked link | Optional passphrase wraps the key (PBKDF2-SHA-256, 600k iterations, refused below that); Rotate link and Stop sharing end old links at once | Offline guessing of a weak passphrase if the link leaks; owner tokens sit in the owner's localStorage |
| RL-05 | View-only holder writes | Relay refuses `submit`/`snapshot`/`rotate`/`delete` from read tokens; the page also blocks viewers' edits | A view token holder has the same key: confidentiality is shared with editors by design |
| RL-06 | Malicious collaborator sends bad mutations | Every arriving change is checked as the collaboration server does (mutation ids, own unit id) and applied as nothing otherwise, identically on every replica; snapshots are re-pointed at the room's unit id; script network access is never read from workbook data (Wave 4c); colours and drawings are sanitised on apply (replica) | Same as an edit link on the local server: a collaborator can write anything a user could |
| RL-07 | Rotate delivers the edit link to a viewer | Move messages are sent per peer with the role the relay reports and sealed with the old key | A relay colluding with a viewer could route an edit link to them |
| RL-08 | Relay abuse (DoS, storage) | Admin token (or explicit open rooms) to create; per-address connect, sign-in-failure and message rates; per-room message rate; message, room-byte and room-count caps; compaction; idle expiry; 10 s sign-in deadline | A determined flood still costs the relay's bandwidth; put it behind a firewall or proxy with its own limits |
| RL-09 | Relay token guessing | 256-bit random tokens, constant-time hash comparison, same answer for unknown room and wrong token, failed sign-ins limited per address | – |
| RL-10 | Plain-text transport | Non-loopback bind refused without TLS unless `RELAY_ALLOW_INSECURE=1` (loud warning); the app accepts `ws://` relays only on loopback | – |
| RL-11 | Page CSP widened / SSRF through the local server | `connect-src 'self'` unchanged; the local pipe connects only to relay addresses saved through a loopback-only route (wss/https, ws/http only to loopback, no credentials/query/fragment), needs the page token and Origin, forwards no cookies or headers, follows no redirects | A user can save any wss host as a relay, so the local server will open WebSockets to hosts the user chose |
| RL-12 | Identity spoofing | Names are self-declared and labelled "not verified" in the bar and the Share dialog | No authentication of people beyond holding a token |
| RL-13 | Relay compromise of the host | Relay holds only ciphertext and token hashes; stores files `0600` in `0700` folders; no shell-outs, no file paths from clients (room ids are 32 hex characters) | – |

Gaps left: the relay needs its own log rotation and process supervision (systemd, a container);
no key ratchet inside a room (rotation is manual); @mentions and server cell history are not
available in internet mode.
