# Live collaboration

Several people (browser tabs or windows on this Mac, or, opt-in, other devices on your network: see "Using it on your network", or anyone through a relay server you run yourself: see "Over the internet: your own relay") edit one workbook at the same time. Built on open-source Univer only: the sync, transforms, presence, accounts and share links are in this repo (`src/collab/`, `server/collab/`). Nothing from `@univerjs-pro`.

## Using it

- **Share…** (app bar, or Review → Collaborate → Share…) signs you in if needed, uploads the open workbook to the collaboration server and reopens it as a shared workbook. The same dialog, once shared, makes share links (view or edit, optional expiry), lists and revokes them, and shows who is connected.
- **Open Shared…** lists the shared workbooks you own or hold a link to. The owner can delete one from there.
- A share link looks like `http://localhost:5173/#share=<token>`. Opening it asks for a name (guest) or an account, then opens the workbook. The token sits in the URL fragment, which browsers never send to a server.
- While a shared workbook is open the URL ends in `#doc=<id>`; reloading the tab reopens it.
- The app bar shows **Shared** (or **View only**), a status pill (**Connected**, **Saving…**, **Reconnecting… — n changes waiting**, **Offline — n changes waiting**; click it to retry now), the other people's avatars (hover: name, and which sheet they are on), an **@** button with a badge for unread mentions, and your own avatar (colour, leave the shared workbook, sign out).
- Other people's selections are drawn on the grid as outlines in their colour, with a name tag on their active cell.
- In a comment, type `@` and part of a name: a list of the people who can open the workbook appears (↑/↓, Enter or Tab to pick, Esc to close). The mentioned person gets a notification badge while connected (no email). Clicking a notification selects the commented cell.

Two tabs in the same browser share cookies, so they are the same user. To be two users on one machine, open one tab on `http://localhost:<port>/` and the other on `http://127.0.0.1:<port>/` (different origins, different cookies).

## How it works

### Documents on the server (`server/collab/store.mjs`)

`COLLAB_DATA_DIR` (default `.collab-data/`, git-ignored):

```
users.json                 accounts and guests (name, colour, salted scrypt hash)
sessions.json              SHA-256 of each session token, owner, expiry
docs/<id>/meta.json        name, owner, share links (SHA-256 of the token), grants made through links
docs/<id>/snapshot.json    { rev, workbook }  the app's .sheet workbook JSON at revision rev
docs/<id>/log.jsonl        one committed change per line after the snapshot
```

The document at revision R is the snapshot plus the log entries up to R. The server never runs the spreadsheet engine. Compaction: once the log has `COLLAB_COMPACT_EVERY` entries (default 200) the server asks an editing client for a snapshot; the client answers only when it holds exactly the server's state (nothing pending), and the server then rewrites the log without the entries the snapshot covers.

### Sync protocol (`server/collab/hub.mjs`, `src/collab/client.ts`)

One WebSocket at `/api/collab` (wired into `server/index.mjs` and the Vite plugin). Messages are JSON:

- `hello {docId, clientId, rev?}` → `welcome` with either the whole state (snapshot + log) or, on a reconnect, only the entries after `rev`.
- `submit {changeId, baseRev, muts}`: the server accepts a change only when `baseRev` is its head, gives it the next revision, appends it to the log, answers `ack` to the sender and sends `op` to everyone else, in order. A change made on an older revision is answered `stale`; by then the client has received the newer ops on the same socket, has transformed its change past them, and sends it again. So the log is one linear history and all transforms run in the clients.
- A change is identified by `(clientId, changeId)`; one sent again after a reconnect is acknowledged with its first revision, not applied twice.
- `presence {sheetId, ranges, cell}` (clients throttle to one per 100 ms and only send changes; the server drops more than one per 40 ms), `peers` (who is connected, and every member for @mentions), `notify` (mentions), `resync`/`state` (whole state), `compact`/`snapshot`, `hash`/`diverged`, `role`, `revoked`.

The client keeps one change in flight and queues the rest. When a remote change arrives it is transformed against the in-flight and queued changes (and they against it), applied, and the local undo history is carried past it.

### What a change is

Local changes are captured from Univer's command service with `onMutationExecutedForCollab`, the hook Univer's own collaboration uses: every executed **mutation** on the shared unit that is not `onlyLocal` (formula results, view state), not `fromCollab` (applied from the server) and not `fromChangeset` (snapshot loads). Mutations executed in the same tick are one change. Before sending (`src/collab/normalize.ts`): style ids in cells become style objects (ids are random per replica), new sheets carry the styles they use, unmerge ranges become the exact merges removed, a removed sheet records its position, comments record whom they @mention.

Every client gives a shared workbook the unit id `shared-<docId>`, so mutations name the same unit everywhere; the server refuses mutations for any other unit.

Remote mutations run with `{ fromCollab: true }`: they do not enter the undo stack (only commands push undo entries), are not sent back, and the formula engine still recalculates (it ignores `onlyLocal` mutations, so that flag would leave formulas stale).

### What syncs

Everything stored through a mutation on the workbook: cell values, formulas, styles, number formats, row/column insert/remove/move, sizes, hidden rows/columns, merges, sheets (add, remove, rename, reorder, tab colour, hide, freeze, gridlines), defined names, conditional formatting, data validation, filters, tables, hyperlinks, notes, threaded comments, drawings (pictures, charts, shapes, form controls, camera pictures: all `SHEET_DRAWING_PLUGIN`), and this app's own feature state, which all goes through `<feature>.mutation.set-*` mutations: print settings, sparklines, data tools, what-if tables and scenarios, Solver models, audit options/watches, finance settings, scripts, spreadsheet tests, links to other workbooks, data connections, cell styles, themes, custom views, protection, DuckDB tables and pivots definitions.

Not synced: anything kept outside the workbook (DuckDB table data stored in browser storage/OPFS, data-connection secrets in `.env.local`, remembered file handles for external links, the AI chat, autosaved versions), view state (scroll, zoom, selection — selection is shared as presence only), and formula results (each replica calculates its own).

### Transforms (`src/collab/ot/`)

`transform(local, remote)` returns `[local', remote']` with remote·local' = local·remote'. They model what each mutation does to the stored data, including listeners that react to it on every replica (merges move with inserted rows; the formula engine rewrites a cell before a value lands in it). On a real conflict the local write wins, because it will come after the remote one in server order: **last writer by server order wins**.

Transformed:

| Mutations | Rule |
|---|---|
| `set-range-values` vs `set-range-values` | Per cell and field (f, p, si, custom, v/t; style key by key, borders side by side; style replacement handled); a delete clears only what the other side did not write; the formula engine's pre-write (formula clears the value, a value clears the formula) is modelled |
| insert/remove/move rows and columns vs cells, row/column properties (heights, widths, hidden, row/column data, auto heights, counts), number formats, sorts, cut-paste | Indices shifted, removed ones dropped, ranges split |
| insert vs insert, remove vs remove, insert vs remove (same axis) | Shifted; a remove around inserted rows is split; same-position inserts: the earlier one in server order comes first |
| move rows/columns vs insert/remove/move outside the moved region | Shifted |
| merges vs merges | Overlapping concurrent merges: the later one wins; an unmerge never removes a merge the other side added |
| row/column properties vs the same property | Per row/column, last writer wins |
| sheets: insert vs insert (same name → later one renamed), insert vs remove, rename vs rename, remove vs anything on that sheet | Indices adjusted; changes to a removed sheet dropped |
| defined names, comments (replies to a deleted comment go), hyperlinks, validation and conditional-format rules, notes, filters, tables, drawings (by object), frozen panes, tab colour, gridlines, workbook name/calculation settings, all app feature state | Whole value, keyed by object: last writer wins; a delete beats changes to what it deletes |
| anything else | Treated as independent |

Fall back (the client reloads the server's state and re-applies its own pending changes; those that no longer apply are dropped with a notice):

- two moves of overlapping rows/columns; an insert/remove inside a moved region
- a sheet reorder against another reorder, insert or remove; two different sheets removed at once (they might be the last two)
- concurrent changes to the same ordered list: drawing insert/remove/z-order on one sheet, conditional-format add/delete/reorder on one sheet
- a sort against a row/column change inside it, or two sorts of overlapping cells; cut-paste (move-range) over cells edited at the same time
- a remote change that throws when applied; a change the server refuses
- a hash mismatch: idle replicas report a hash of their content every 5 s (sheet order/names, cells with styles, merges, row/column sizes; formula results and feature resources left out; skipped above 300,000 cells); two different hashes for one revision make everyone reload the server's state.

The property test `tests/collab/convergence.test.ts` runs 200 random runs (3 headless Univer replicas with the formula engine, the real hub on a temporary data directory, random edits through real Univer commands: values, formulas, styles, clears, row/column insert/remove/move, merges/unmerges, row heights, undo, sheet add/remove/rename/reorder; random delivery order, disconnects and reconnects; compaction every 25 changes) and checks every replica equals the server's document loaded fresh. With hash reports turned off (`COLLAB_NOHASH=1 COLLAB_RUNS=1500`) it also passes, so the transforms alone converge; the fallback reloads in those runs come from the cases listed above. `COLLAB_SEED`, `COLLAB_TRACE=1`, `COLLAB_STATS=1` help debugging.

Known semantic limits (replicas still agree): a formula, conditional format, validation rule, comment or picture created at the same moment as someone else inserts rows above it is not moved by that insert (Univer moves those with mutations computed when the insert was made, before the new object existed). Shared-formula ids (`si`, from fill/paste) that are edited concurrently are merged field by field without rebinding the group. Two people defining the same name or naming two new sheets alike at once get two names (sheets are renamed "Name (xxxx)").

### Undo

Undo and redo only touch your own changes. When a remote change is applied, every step of your undo history is transformed past it, newest first, with the remote change winning conflicts: an undo puts back what you changed, at its new position, and never overwrites what someone else wrote since. A step that cannot be transformed is removed together with everything older (a notice says so). Your redo history is cleared when someone else changes the workbook. An undo is sent like any other change.

### Offline and reconnect

If the socket drops you keep editing; changes queue and the pill shows how many are waiting. The client reconnects with exponential backoff (0.5 s doubling to 15 s, ±25 % jitter; at once when the browser comes back online or you click the pill), gets the entries it missed, rebases its queue on them and sends it. Unsent changes are also kept in `sessionStorage` (this tab only), so they survive a reload of the tab (e.g. Vite reloading the page after the dev server restarts). If the server compacted past your revision, the client reloads the server state and replays its queue.

### Presence

`src/collab/presence.ts` draws on the SVG overlay of `src/audit/overlay.ts`: each other person's selected ranges (light fill + outline in their colour) and active cell (thick box + name tag), on the sheet they are on. Presence positions are not transformed; they update on the person's next selection change.

### Accounts, sessions, share links (`server/collab/auth.mjs`, `index.mjs`)

- Accounts: name + password (≥ 8 characters), stored as `scrypt$16384$8$1$salt$hash` (16-byte salt, 64-byte key, constant-time compare; a failed login costs the same time whether or not the name exists). Guests have a name only.
- Sessions: 256-bit random tokens in the `sa_collab` cookie: `HttpOnly; SameSite=Strict; Path=/api/collab`, 30 days (`Secure` with `COLLAB_SECURE_COOKIES=1` or LAN mode over HTTPS). Only their SHA-256 is stored.
- Share links: 128-bit random tokens, role `view` or `edit`, optional expiry, revocable. Only the SHA-256 and a 4-character hint are stored, so a link is shown once, when made. Redeeming a link records a grant; access is re-checked on connect, on every change, every 30 s and whenever links change: a revoked or expired link closes the connections that depended on it ("Your access … was removed"; the workbook stays open as a local copy).
- Roles: owner (edit + manage links + delete), edit, view. **View** is enforced twice: the page refuses editing commands and mutations before they run (and sets the workbook read-only), and the server rejects every `submit` from a view connection.
- Every REST request must carry a Host (and for writes an Origin) naming this server; the WebSocket handshake must carry an Origin naming it and a valid session. Request bodies are capped (64 MB for an uploaded workbook).

### App integration

- A shared workbook is never marked unsaved: the server keeps it. Save / Save As write a local `.sheet` copy.
- Version History keeps working (local versions in IndexedDB). Restoring a version into a shared workbook is refused (it would replace everyone's document); open the version as a copy instead.
- Opening or creating another document leaves the shared workbook (it stays open as a local document until then).
- The command palette lists Share… and Open Shared… from the Review ribbon.
- Dashboards (src/dashboard): **Share Dashboard** makes a view link with `&dashboard=<sheet id>` after the token; the flag is read before the link is followed (and kept in sessionStorage for reloads), so the viewer lands in dashboard mode on that sheet. Viewers can still use slicers: their choices go into a per-tab overlay, never into the slicer drawing. Table and AutoFilter criteria follow as `onlyLocal` mutations (the view guard lets them through; the replica never captures them; filter state is not part of the content hash), charts and data tables are filtered in memory, and an owner's later slicer change arrives normally with the viewer's local choice re-applied on top. Pivot tables are shared cells, so a viewer's slicer does not re-filter them (the replica's hash check would reload the shared copy). "Show the shared selection" in a slicer's options menu drops the overlay.
- `window.__collab` (dev builds): the controller (`state`, `share(name)`, `open(id)`, `leave()`, `links()`, `createLink(role, hours)`, `revokeLink(id)`, `connected()`, `debug()`), `presence()` and `mentions`.

## Configuration

| Variable | Default | Meaning |
|---|---|---|
| `COLLAB` | on | `off` disables the server side |
| `COLLAB_DATA_DIR` | `.collab-data` | where documents, users and sessions live |
| `COLLAB_COMPACT_EVERY` | 200 | log entries before a snapshot is requested |
| `COLLAB_ALLOWED_HOSTS` | (none; in LAN mode: the bound address, the Mac's `.local` name, localhost) | host names the page may be served under |
| `COLLAB_SECURE_COOKIES` | off | add `Secure` to the session cookie (HTTPS only) |
| `COLLAB_LAN` | off | `1` allows LAN mode; it starts only with `npm run dev:lan` / `npm run serve:lan` |
| `COLLAB_BIND` | the primary private IPv4 | LAN mode: the private address to listen on (public ones refused; `0.0.0.0` only if written here) |
| `COLLAB_LAN_OPEN` | off | LAN mode: `1` lets anyone on the network load the page without a share link |
| `COLLAB_OWNERS` | (none) | account names (not guests) that get owner controls from other devices |
| `COLLAB_TLS_CERT`, `COLLAB_TLS_KEY` | (none) | LAN mode over HTTPS with your own certificate and key (paths) |

They are read from the environment or `.env.local`.

## Using it on your network

Off by default. With no setting, the server listens on 127.0.0.1 only and nothing on the network can reach it. Turning it on takes two deliberate steps, so neither a stray setting nor a web page can open it: no button or API request in the app can switch it on (the Share dialog only shows the state).

### Turn it on

1. Add `COLLAB_LAN=1` to `.env.local` in the project folder.
2. Start the app for the network: `npm run dev:lan` (development) or `npm run build && npm run serve:lan` (production). Plain `npm run dev` / `npm run serve` stay on this Mac even with `COLLAB_LAN=1` (they print a reminder).
3. The terminal prints the addresses for other devices, e.g. `http://192.168.1.23:5173/` and `http://your-mac.local:5173/`. macOS may ask **"Do you want the application node to accept incoming network connections?"** — click **Allow** (System Settings → Network → Firewall → Options lists it afterwards; Deny there blocks the network again).
4. On this Mac keep using `http://localhost:5173/`. Share the workbook, then **Create link**: in LAN mode the link uses the network address, and the dialog shows a QR code for phones and tablets. Send the link (or show the QR code) to people on the same Wi-Fi.

The Share dialog shows **Network access: on (192.168.x.x)** or **off — this computer only**.

### What another device can and cannot do

- **The share link is the invitation.** A device that opens the app without one sees only a page asking for a link; the app's files are not served to it. Opening a share link gives that browser a *LAN pass* (cookie `sa_lan`, valid 30 days or until the link is revoked or expires). With `COLLAB_LAN_OPEN=1` anyone on the network can load the page, but still needs to sign in and needs a link for each workbook.
- **New guests and accounts** from another device only through a link that allows them ("new guests may join", on by default; untick it to make a link for people who already have an account here). Signing in to an existing account works with any link.
- **Host names are checked** on every request and on the WebSocket: Host and Origin must be one of `COLLAB_ALLOWED_HOSTS` (default: the bound address, the Mac's `.local` name, localhost). This stops DNS-rebinding pages and other sites.
- **Rate limits** per device address: 10 sign-in/guest/account attempts and 20 share-link uses per minute (429 after that). This Mac is not limited.
- **Sharing a new workbook** from another device needs an owner account (below); others work in workbooks shared with them.
- **Stays on this Mac**, refused (403) for any connection that is not loopback, whatever the settings: the AI assistant and `=AI()` (`/api/ai`, spends your Claude credits), market data (`/api/market`, your provider key), data connections (`/api/connections`, secrets in `.env.local` and your network), and scripts' network access (another device's script sandbox is served with `connect-src 'none'`; a change or snapshot from another device that switches on "Allow network" for scripts is refused, because scripts and custom functions also run in your browser). The check is the TCP peer address, not a header (`server/local-only.mjs`).

### Owner controls

An owner is a session on this Mac (loopback), or a signed-in account named in `COLLAB_OWNERS`. Owners see, in the Share dialog, the network addresses, every connected person with their device address (or "this computer"), and **Disconnect**: it closes that person's connections, ends their sign-in and their LAN pass on that device. To keep them out, also **Revoke** the link they used (revoking a link also ends the passes it gave). The document owner makes and revokes links as before.

### Cookies and HTTPS

Over plain HTTP on a LAN the cookies cannot be `Secure` (browsers drop Secure cookies set over HTTP on an IP address), so they are `HttpOnly` (page scripts cannot read them) and `SameSite=Strict` (other sites cannot send them), and that is all. The trade-off: anyone who can watch traffic on the same network (an open or shared Wi-Fi) can read the workbook and copy a session or pass cookie. Use it on a network you trust, such as your home Wi-Fi with WPA2/WPA3.

For HTTPS, create a certificate (for example with `mkcert 192.168.1.23 your-mac.local localhost`) and set `COLLAB_TLS_CERT=` and `COLLAB_TLS_KEY=` to the file paths. Both servers then speak HTTPS, both cookies get `Secure`, and links start with `https://`. Each device must trust the certificate (install mkcert's root), or the browser warns.

### Turn it off

Stop the server (Ctrl+C) and start it with `npm run dev` / `npm run serve`; remove `COLLAB_LAN=1` from `.env.local` to make sure. Nothing is left listening. Passes and sessions stay on disk but are useless while the server is local only; revoke links to end them for good.

### Where it listens

`127.0.0.1` for this Mac, plus one private address (`COLLAB_BIND`, default the primary private IPv4: Wi-Fi/Ethernet `en0`, `en1`… first, VPN and virtual interfaces last). Public addresses, loopback and non-IPv4 values in `COLLAB_BIND` are refused at start-up; `0.0.0.0` (every interface, including VPNs) only when `COLLAB_BIND=0.0.0.0` says so. In development a second listener on the private address hands requests and upgrades to Vite (hot reload works on the other device too, behind the same pass check).

### Risks

- Everyone with an edit link can change the workbook; everyone with any link can read it. Treat links like keys, use expiries, revoke links you no longer need.
- Plain HTTP on a shared network exposes the data and cookies (see above).
- The server is meant for a home or small office network, not the internet; do not forward its port on your router.
- Sign-in passwords are protected by scrypt and rate limits, but guest names are not verified: anyone with a guest-enabled link can call themselves anything.

## Over the internet: your own relay

Off by default. Share… › **Internet (your own relay server)** shares the workbook through a
small relay you run on a machine you control (`npm run relay`; set-up, settings and TLS in
`server/relay/README.md`). Nobody else hosts anything.

- **Turn it on:** enter the relay's address (`wss://…`; `ws://` only for a relay on this
  computer) and Save. The address is kept by this computer's own server
  (`COLLAB_DATA_DIR/relay-settings.json`), which is the only thing allowed to connect to it.
  Then name the workbook, give the room-creation token if your relay needs one, optionally a
  passphrase, and Share on the internet.
- **Links:** one edit link and one view-only link, shown in Share… with a QR code. Each
  carries the relay address, the room id, an access token and the room key, all in the
  `#fragment`, which browsers never send to any server. With a passphrase the key in the
  link is wrapped (PBKDF2, 600,000 iterations), so the link alone opens nothing. The link is
  for the app: open it in your copy of the app, or paste it into Open Shared… › Internet link.
  A relay this computer has not used before is confirmed first.
- **Encryption:** the workbook, every change, names and cursors are encrypted in the browser
  (AES-256-GCM, fresh IV per message, bound to room, kind and position). The relay stores
  and forwards ciphertext only; changed, replayed or reordered messages are refused. The
  Share dialog says "End-to-end encrypted; the relay cannot read this workbook".
- **People:** names are what each person typed, marked "not verified". The relay knows who
  holds which kind of token (owner, edit, view) and enforces view-only links.
- **Rotate link** (owner): new room, new key, new tokens; people connected now are moved
  (each gets their role's new link, encrypted, sent to them only); the old links stop working.
  **Stop sharing** (owner): deletes the room on the relay and disconnects everyone; the
  workbook stays open as a local copy. The owner's tokens are kept in this browser
  (localStorage); people who joined keep the room for their tab only (sessionStorage).
- **What works:** everything that syncs through the collaboration server (cells, structure,
  finance features, scenarios, sign-off, timelines, undo of your own edits, presence), since
  internet mode is only another transport under the same client (`src/collab/relay/adapter.ts`).
  Not in internet mode: @mention notifications (they were server-side), cell history from
  the server (the relay keeps only ciphertext; history falls back to this browser's own), and
  view/edit link expiry or per-link revocation (rotate instead).
- **The page's CSP is unchanged** (`connect-src 'self'`): the page connects to its own
  server, which pipes frames to the saved relay (`server/collab/relay-proxy.mjs`, this
  computer only). Why, in `server/relay/README.md`. The desktop app works the same way.

## Hosting the collaboration server on the internet (not built)

By default the server binds 127.0.0.1 (`npm run serve`; `vite` dev likewise) and accepts only `localhost`/`127.0.0.1`/`[::1]` hosts; LAN mode (above) adds one private address. Nothing trusts the network: access always needs a session and ownership or a link grant. To host on a LAN or the internet later:

1. Put TLS in front (a reverse proxy such as Caddy or nginx terminating HTTPS and proxying WebSocket upgrades to `/api/collab`), set `COLLAB_SECURE_COOKIES=1`.
2. Bind the app server to the proxy's side only (`HOST=127.0.0.1` behind the proxy), and set `COLLAB_ALLOWED_HOSTS=sheets.example.com`.
3. Add what a public server needs beyond LAN mode (which already has rate limits, link-gated sign-up and session kicking): password reset, backups of the data directory, and a size/count quota per user. The AI, market data and data connections answer only loopback connections, so behind a proxy on the same machine they would be reachable to everyone: keep them off such a host.
4. Share links then become `https://sheets.example.com/#share=…`; nothing in the protocol changes.

Scaling past one server process would need the hub's in-memory state (connected clients, recent change ids, unread mentions) moved to shared storage; the log format already allows it.
