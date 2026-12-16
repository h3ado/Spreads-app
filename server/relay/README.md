# Internet relay (`npm run relay`)

Live collaboration beyond this computer and its network, without anyone hosting your
workbooks: you run this small relay on a machine you control (a small VPS is plenty), and
the app connects to it only after you enter its address in **Share… › Internet (your own
relay server)**. Off by default; the local and LAN modes are unchanged.

The relay is deliberately dumb. It orders, forwards and stores **ciphertext** per room. The
workbook, everyone's names and cursors, and every change are encrypted in the browser with
a key the relay never sees (it travels only in the link's `#fragment`).

## Run it

```sh
# On the server, in a checkout of this repository (npm install once):
export RELAY_ADMIN_TOKEN="$(openssl rand -base64 32)"   # keep it; needed to create rooms
RELAY_HOST=0.0.0.0 RELAY_PORT=8443 \
RELAY_TLS_CERT=/etc/letsencrypt/live/relay.example.com/fullchain.pem \
RELAY_TLS_KEY=/etc/letsencrypt/live/relay.example.com/privkey.pem \
npm run relay
```

Then in the app: Share… › Internet › relay address `wss://relay.example.com:8443` › Save ›
Share on the internet (enter the room-creation token when asked). Send the edit or the
view-only link privately; add a passphrase if the link might be seen by others.

**TLS.** Without `RELAY_TLS_CERT`/`RELAY_TLS_KEY` the relay refuses to listen beyond the
computer it runs on (`RELAY_ALLOW_INSECURE=1` overrides this with a loud warning: tokens
would cross the network in clear text). Alternatively keep it on `127.0.0.1` behind a
reverse proxy that terminates TLS (Caddy, nginx) and set `RELAY_TRUST_PROXY=1` so rate
limits see the real client address. The app accepts `ws://` only for a relay on the same
computer (testing).

## Settings (environment or `--flag=value`)

| Variable | Default | |
|---|---|---|
| `RELAY_HOST` | `127.0.0.1` | bind address |
| `RELAY_PORT` | `8787` | `0` = any free port |
| `RELAY_TLS_CERT`, `RELAY_TLS_KEY` | – | PEM files; serve wss/https |
| `RELAY_ALLOW_INSECURE` | off | allow a non-loopback bind without TLS |
| `RELAY_DATA_DIR` | `./.relay-data` | encrypted room logs |
| `RELAY_ADMIN_TOKEN` | – | needed to create a room (≥ 16 characters) |
| `RELAY_OPEN_ROOMS` | off | `1`: anyone who reaches the relay may create rooms |
| `RELAY_MAX_ROOMS` | 100 | rooms kept at once |
| `RELAY_MAX_ROOM_BYTES` | 64 MiB | stored ciphertext per room (snapshot + log) |
| `RELAY_MAX_MSG_BYTES` | 16 MiB | one message (the largest workbook snapshot) |
| `RELAY_IDLE_DAYS` | 30 | rooms nobody used for this long are deleted |
| `RELAY_ALLOWED_ORIGINS` | – | comma list; a handshake with another `Origin` is refused (none is fine) |
| `RELAY_TRUST_PROXY` | off | client address from `X-Forwarded-For` (behind your own proxy only) |
| `RELAY_IP_MSGS_PER_SEC` | 60 | per-address message rate (burst 4×) |
| `RELAY_ROOM_MSGS_PER_SEC` | 120 | per-room message rate (burst 4×) |

`GET /health` answers `{"ok":true}` and nothing else. `SIGINT`/`SIGTERM` close every
connection with 1001 and exit. Logs carry event names and the first 8 characters of a room
id: never tokens, payloads or addresses.

## How it works

* **Rooms.** A room has a random 128-bit id and three random 256-bit tokens: owner (Stop
  sharing, Rotate link), write and read-only. The relay stores SHA-256 hashes of them only.
  A client signs in with the first WebSocket message (`{ t: 'auth', room, token }`), never
  the URL, which ends up in logs.
* **Ordering** is the collaboration server's (server/collab/hub.mjs) without its spreadsheet
  knowledge: a change names the sequence number it was made on and is accepted only at the
  head; otherwise its sender hears `stale` and transforms it on its side (src/collab/ot).
* **Storage.** `rooms/<id>/meta.json` (hashes, counters), `snapshot.json` (ciphertext) and
  `log.jsonl` (ciphertext per sequence number). Long before a room reaches its cap the relay
  asks an editor for an encrypted snapshot, which replaces the log it covers.
* **Encryption** (src/collab/relay/crypto.ts): HKDF from the room key gives an AES-256-GCM
  key and an HMAC key. Every message and snapshot is sealed with a fresh 96-bit IV and
  associated data `sa-relay-v1|room|kind|seq`, so the relay can neither read, change,
  reorder, replay nor move a message to another room unnoticed. Dedupe keys and replica
  hashes are HMACs the relay can compare without learning anything. A passphrase can wrap
  the room key (PBKDF2-SHA-256, 600,000 iterations).

## Why the app proxies the relay instead of widening its CSP

The page's Content-Security-Policy says `connect-src 'self'` (docs/security-review-2026-12.md,
SR-03), both as a `<meta>` tag in the built page and as a header, and the desktop shell adds
its own policy beside the server's. Policies only ever narrow each other, so letting the
page reach a relay directly would mean dropping the meta tag and generating the policy per
user setting in three places (dev server, production server, Electron), each a chance to
widen it by mistake. Instead the page opens its socket to its own server,
`/api/collab/relay?relay=<address>` (server/collab/relay-proxy.mjs), which pipes frames to
that relay unchanged. The proxy:

* connects only to relay addresses the user saved through the settings route (validated:
  wss/https anywhere, ws/http only to loopback; no credentials, query or fragment);
* answers this computer only (a loopback peer), so another device in LAN mode cannot use
  it to reach out, and needs the page token and an allowed Origin like every `/api/` socket;
* forwards no cookies, Origin or other headers from the page, and logs only the relay host;
* sees only what the relay sees: ciphertext and tokens inside messages, never the key.

The page's policy stays exactly as strict as before, in the browser and the desktop app.
