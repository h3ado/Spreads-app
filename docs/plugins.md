# Plugins

A plugin is a package that adds **functions**, **commands** (ribbon buttons and command
palette entries) and **panels** to the app. It is one JSON file, `*.saplugin.json`, holding a
description, the permissions it asks for, what it adds, and its JavaScript source. The source
runs in the same sandbox as workbook scripts (`src/scripts/`), in a worker of its own, and can
do only what its permissions allow.

Code: `src/plugins/` (manifest checks, permissions, the per-plugin sandbox host, the manager,
the stores and the dialogs; the directory and signatures in `src/plugins/directory/`).
Examples: `examples/plugins/` ("Text tools" to install from a file, and the directory's six
plugins in `examples/plugins/directory/`).

## Installing and managing

Developer › **Plugins ▾** has **Browse Plugins…** (the directory, below) and **Manage
Plugins…** (both also in the command palette). The manager:

- **Install from file…** reads a `.saplugin.json`, checks it (anything wrong is listed and
  nothing is installed), checks its signature (see "Signed plugin files": an unsigned file, or
  one signed with a key the app does not trust, first shows "… is not verified" with what it
  could do and an "I trust where this file came from" tick, nothing pre-ticked and Cancel
  focused), then shows a consent step: name, version, author, description and
  the permissions in plain language. *Change your workbooks* and *Use the internet* are
  highlighted. You choose where it goes:
  - **Me, in every workbook**: kept in this browser (IndexedDB `spreadsheet-plugins`) and run
    with every workbook, from start-up.
  - **This workbook only**: kept in the workbook (`SHEET_PLUGINS_PLUGIN` resource, undoable,
    saved with it and shared with collaborators).
- Each installed plugin shows its version, author, scope, status (Running, Stopped, Turned
  off, Waiting for your approval, Not used), its permissions, its functions and any error,
  with an **Enabled** switch, **Reload**, **Remove**, buttons to open its panels and, if it
  asks for the network, the internet switches.
- **Updating**: install a newer version of the same id. The same version with other code, or
  an older version, is refused. An update that asks for *more* permissions shows them marked
  "(new)" with a warning; the consent step is shown for every install.
- If the same id is installed for you and in the workbook, yours runs and the workbook's copy
  is listed as "Not used".

### Plugins inside workbooks you did not start

A workbook opened from a file, a backup or old version, or shared with others carries its
plugins, but they **do not run** until you approve them on the bar at the top ("Enable
plugins"), exactly like scripts' "Enable scripts" (`src/security/notice.ts`,
`src/security/provenance.ts`). Approval is in memory for this session only, per plugin and per
exact code and permissions: a new version, a change of permissions or a collaborator's edit
waits again. Workbooks you started here run their plugins (you installed them).

## The plugin directory

Developer › Plugins ▾ › **Browse Plugins…** lists the plugins made for this app and shipped
with it. The list is an index bundled into the app, `src/plugins/directory/index.json`; the
packages are served by the app itself from `public/plugins/<id>.saplugin.json` (so the
directory works offline once the app is installed, and in the desktop app). Each entry has id,
name, version, author ("Spreadsheet App examples"), category, description, the permissions it
asks for, its functions/buttons/panels, the package's size and the SHA-256 of its exact bytes.

- **Search** (name, description, function names) and **categories** (Data, Finance,
  Formatting, Utilities); **Details** shows the permissions in plain words, functions, buttons,
  panels, size and SHA-256.
- **Install** fetches the package from the app's own origin only (`plugins/<id>.saplugin.json`,
  nothing else is accepted; no redirects), checks size and SHA-256 against the bundled index
  **before reading it**, checks that the manifest inside has the index's id, version and
  permissions, and then shows the normal consent step (marked "Verified: from this app's plugin
  directory"). A mismatch refuses the install.
- **Update**: when the index has a newer version of an installed plugin (yours, else this
  workbook's), the directory and the manager say "Update available: 1.0.0 → 1.1.0". It updates
  only on click, through the consent step; permissions the new version adds are marked
  "(new)" with a warning. **Remove** removes it.

The six examples (`examples/plugins/directory/*.js`; manifests in `examples/plugins/build.mjs`):

| Plugin | Permissions | Adds |
|---|---|---|
| Unit Converter | read, change, ui | `UNITCONVERT.CONVERT(value, from, to)`, `UNITCONVERT.UNITS(kind)`; a panel converting a number or the selected cells |
| Data Cleaner | read, change, ui | buttons Trim / UPPER / lower / Proper / Sentence for the selected text cells; `DATACLEANER.CLEAN(text, [mode])` |
| Random Sample | read, change, ui | a panel copying a (seeded) random sample of the selected rows to a new sheet; `RANDOMSAMPLE.SEEDED(seed, [n])` |
| Loan Quick-Calc | change, ui | `LOANCALC.PAYMENT/TOTALINTEREST/BALANCE`; a panel with payment, total interest, balance chart, and an amortisation schedule written at the active cell |
| Cell Colour Legend | read, change, ui | a panel listing the selection's fill colours and writing a named legend next to it |
| JSON to Table | change, ui | a panel turning pasted JSON into a table at the active cell; `JSONTABLE.GET(json, path)` |

None asks for the network. After changing one: raise its version in `build.mjs`, run
`node examples/plugins/build.mjs` (rewrites the packages and the index; a unit test checks
they are in step).

## Signed plugin files

A `.saplugin.json` may carry `"signature": { "alg": "Ed25519", "keyId": "<16 hex>", "value": "<base64>" }`.
The signature covers `spreadsheet-app-plugin-signature-v1\n` + the package **without** its
`signature` field as canonical JSON (keys sorted at every level, no whitespace), so every field,
known or not, is covered and formatting does not matter. `keyId` is the first 8 bytes (hex) of
the SHA-256 of the raw 32-byte public key. `src/plugins/directory/signature.ts` checks it with
WebCrypto Ed25519 (feature-detected):

- signed by a key in the app's **trusted-publisher list** (`src/plugins/directory/trusted-keys.ts`)
  and valid → "Verified: signed by <publisher>", straight to the consent step;
- unsigned, signed by an unknown key, another algorithm, or a browser without Ed25519 →
  "Unverified": the extra confirmation step first;
- signed by a trusted key but **not** valid (changed after signing) → refused.

The list ships **empty** (no real keys yet). Tests generate a key per run and trust it with
`window.__plugins.trustTestKey(name, publicKeyBase64)`, which exists only in development
builds. The installed list shows each per-user plugin's origin (directory / signed / unverified
file), kept with it in the browser's store.

### A remote directory, later (not built)

Plugins are never fetched from arbitrary URLs, and there is no remote directory. To add one
safely:

1. **Sign the index, not just the packages.** The remote index (same shape as
   `index.json`, plus `issuedAt`, `expiresAt` and a monotonically increasing `serial`) is signed
   with an Ed25519 key whose public half ships in the app (`trusted-keys.ts`, a separate
   "directory" role). The app refuses an index whose signature fails, that has expired, or
   whose serial is lower than the last one it accepted (stored per browser), so an old index
   with vulnerable versions cannot be replayed.
2. **Pin packages by hash.** Install as now: the index gives size and SHA-256 per package;
   the bytes are checked before parsing. Packages may additionally be publisher-signed.
3. **One fixed origin, through the app's server.** The page keeps `connect-src 'self'`; the
   server fetches from one configured https host with `guardedFetch` + `allowUrl` (as market
   data does), size and time caps, and no redirects off that host.
4. **Key rotation and revocation.** The signed index can list revoked package hashes and
   publisher keys; a rotation is a new app release with the new key (two keys may overlap).
5. Off by default, and the consent step stays for every install and permission-growing update.

## Manifest

```json
{
  "format": "spreadsheet-app-plugin",
  "formatVersion": 1,
  "id": "com.example.texttools",
  "name": "Text tools",
  "version": "1.0.0",
  "author": "Example author",
  "description": "What it does, in a sentence or two.",
  "permissions": ["read-workbook", "write-workbook", "ui"],
  "contributes": {
    "functions": [
      { "name": "SLUG", "description": "…", "params": [{ "name": "text", "description": "…" }] }
    ],
    "commands": [
      { "id": "titleCase", "title": "Title Case", "shortName": "Title Case", "tooltip": "…",
        "icon": "M2 3.5h6M5 3.5v9", "tab": "Plugins" }
    ],
    "panels": [{ "id": "wordcount", "title": "Word Count" }]
  },
  "source": "plugin.registerFunction('SLUG', (text) => …)"
}
```

| Field | Rules |
|---|---|
| `format`, `formatVersion` | exactly `"spreadsheet-app-plugin"` and `1` |
| `id` | reverse-DNS, lower case, 2–8 labels (`[a-z][a-z0-9-]*`), ≤ 128 characters. Its **last label** is the function prefix (`texttools` → `TEXTTOOLS`): 2–24 letters/digits, hyphens dropped, not a reserved name (RISK, XLFN, AI, SQL, …) |
| `name` | 1–40 characters: letters, digits, spaces and plain punctuation; never `<` or `>` |
| `version` | semantic version (`1.2.3`, `2.0.0-beta.1`) |
| `author` | optional, ≤ 80 characters, plain text |
| `description` | ≤ 500 characters, plain text (no `<` `>`, no control or bidi characters) |
| `permissions` | any of `read-workbook`, `write-workbook`, `network`, `ui`; unknown values are refused |
| `contributes.functions` | ≤ 50: `name` (letters, digits, `_`; may be given with the plugin's own prefix), optional `description`, `params` (≤ 30: `name`, `description`, `optional`, `repeat` for the last one). No params declared means "any number of values" |
| `contributes.commands` | ≤ 20: `id` (`[a-z][A-Za-z0-9-]*`), `title` (≤ 40), `shortName` (≤ 20, shown on the ribbon), `tooltip` (≤ 120), optional `icon`, optional `tab`: Home (or its earlier name, Start), Insert, Data, Formulas, Review, View, Developer or Plugins (default) |
| `contributes.panels` | ≤ 5: `id`, `title` (≤ 40) |
| `source` | JavaScript, ≤ 512 KB; no `import`/`export`, no `import()` |

Commands and panels need the `ui` permission. The whole file may be at most 1 MB. Fields not
listed are ignored (dropped). Every manifest read from a workbook or from browser storage is
checked again; a bad one is dropped, never the workbook.

**Icons** are 16×16 SVG *path data* only (the `d` of a `<path>`), drawn by the app with a
1.2 px stroke in the current text colour. The grammar is strict: path commands
(`MmLlHhVvCcSsQqTtAaZz`), numbers between −64 and 64, spaces and commas; it must start with a
move, each command must have whole sets of arguments, arc flags must be 0 or 1, ≤ 1000
characters. Raw SVG, markup, `url()`, units or entities are refused.

## Permissions

| Permission | In plain language | What it allows |
|---|---|---|
| `read-workbook` | Read your workbooks | the script API's read calls (`getValues`, `getFormulas`, `getFormat`, `calculate`, …) |
| `write-workbook` | **Change your workbooks** | the write calls (`setValues`, `setFormat`, `clear`, `sort`, sheets, rows, columns, selection) |
| `network` | **Use the internet** | `fetch`, `XMLHttpRequest`, `WebSocket` in its sandbox, once you allow it |
| `ui` | Add buttons and panels | commands (ribbon + palette) and panels |

- The checks are made **on the main thread**, where the calls are carried out
  (`src/plugins/permissions.ts`), not in the plugin. A refused call fails with a message
  naming the missing permission, and stops the plugin (see Limits).
- Describing a range (`getAddress`, sheet names) needs either workbook permission; a plugin
  with neither cannot touch the workbook at all.
- A plugin may use the workbook **only while one of its commands or panels is being used**.
  Each use is **one undo step**, labelled `plugin:<name>`. A call at any other time (from a
  timer, after the handler returned) is refused.
- **Network** is never on by default. When a plugin that asks for it starts, a bar offers
  "Allow for this session"; the manager has the same switch plus "Remember for this version",
  which is stored in this browser (`localStorage spreadsheet.plugins.network`) keyed by
  id + version + SHA-256 of the source, so any other code is asked again. Without the grant,
  the sandbox is created with `network: false`: the lockdown removes the network APIs and the
  server serves the worker with `connect-src 'none'` (`server/sandbox-csp.mjs`). Even with it,
  the sandbox cannot call the app's own `/api` (the page token, `server/page-token.mjs`).

## Functions

Functions are registered on both formula engines (UI thread and formula worker) as
`PREFIX.NAME` — `=TEXTTOOLS.WORDCOUNT(A1)`. A name a built-in or another plugin (or a workbook
script) already has is refused and shown in the manager ("Not added (the name is taken)").
Calls go formula worker → UI thread → the plugin's sandbox; arguments are numbers, text,
booleans, `null` (empty) or rows of them (ranges); return the same, or rows of them to spill.
A function that throws gives `#VALUE!`. Turning the plugin off or removing it makes formulas
show `#NAME?`.

## The plugin API

The source runs once, when the plugin starts, with one object, `plugin`, and `console`:

```js
plugin.id; plugin.name; plugin.version; plugin.permissions   // read-only

plugin.registerFunction('SLUG', (text) => …)                  // a declared function (bare name)

plugin.onCommand('titleCase', async ({ workbook, console, showPanel }) => { … })

plugin.onPanel('wordcount', {
  open:  async ({ workbook, panel }) => panel.show({ body: [ … ] }),
  event: async (event, { workbook, panel }) => { … },        // a click or change in the panel
})
```

- Register everything at the top level; registering later throws. Registering a name the
  manifest does not declare throws (and the plugin does not start).
- `workbook` is the script API (`src/scripts/client.ts`, typed in `src/scripts/api-types.ts`):
  `workbook.getSelectedRange()`, `getActiveWorksheet()`, `getWorksheet(name)`,
  `range.getValues()/setValues()`, `getCell(r, c)`, `setFormat()` and so on. Calls return
  promises; un-awaited writes still happen in order before the use ends.
- `showPanel(panelId, ui)` lets a command fill one of the plugin's panels while it is open.
- The sandbox is the scripts' (`src/scripts/sandbox.ts`): no DOM, no storage, no `eval` or
  `Function`, `setTimeout` only with a function, no `importScripts`, no `import()`.

## Panels

Panels are drawn **by the app** from a description the plugin sends with `panel.show(ui)`.
No HTML, CSS or script from a plugin ever reaches the page: the description is checked
(`src/plugins/panel-schema.ts`) and rendered as text by React (`src/plugins/ui/PanelView.tsx`).

```js
panel.show({ body: [
  { type: 'heading', text: 'Selection', level: 2 },                  // level 1–3
  { type: 'text', text: '12 words', tone: 'muted' },                  // normal | muted | error | success
  { type: 'input', id: 'q', label: 'Find', value: '', placeholder: 'word', multiline: false },
  { type: 'number', id: 'n', label: 'Top', value: 5, min: 1, max: 50, step: 1 },
  { type: 'select', id: 'unit', label: 'Count', value: 'words', options: ['words', { value: 'characters', label: 'Characters' }] },
  { type: 'button', id: 'refresh', label: 'Refresh', variant: 'primary' },
  { type: 'table', caption: 'Per cell', columns: ['Text', 'Words'], rows: [['a b', 2]] },
  { type: 'chart', chartType: 'column', title: 'Words', data: [['Cell', 'Words'], ['A1', 2], ['A2', 5]] },
  { type: 'divider' },
  { type: 'row', children: [ /* elements side by side; rows nest at most 2 deep */ ] },
] })
```

- `chartType`: `column`, `bar`, `line`, `area`, `pie`; `data` is a header row plus 1–200 rows
  of up to 10 values, drawn by the app's own chart builder (no tooltip).
- Limits: 400 elements, text ≤ 2000 characters, labels ≤ 80, tables ≤ 500 rows × 20 columns,
  ≤ 200 select options, the description ≤ 512 KB. Ids: a letter, then letters, digits, `_`
  or `-`, each used once. Unknown element types, non-finite numbers and non-plain data refuse
  the whole description (the panel shows why).
- Events: `{ type: 'click' | 'change', id, value?, values }`, where `values` holds every
  input, number and select by id. Buttons send `click`; selects send `change` at once; text
  and number fields on Enter or when they lose focus.

## Limits and failures

| | Limit |
|---|---|
| Loading (the top level) | 10 s |
| One command or panel use | 30 s |
| One function call | 10 s |

A plugin that throws from its top level or from a command or panel handler, runs past a
limit, makes a refused workbook call, or whose worker fails, is **stopped**: its worker is
terminated, changes it already made stay (one undo step), its functions give `#VALUE!`, and
the app shows a message and logs it to the local error log (kind `plugin`, scrubbed;
Help › Error Log). The manager shows the reason; **Reload** starts it again. Nothing a plugin
does can stop the app or another plugin: each has its own worker.

## Ribbon

Commands go on the tab their manifest names (Plugins by default; that tab appears only while
a plugin puts something on it), in a group captioned "Plugins: <name>", as small buttons with
their `shortName`; panels get a button on the Plugins tab. The Excel ribbon's layout table
(`src/univer/ribbon-layout.ts`) takes these groups at run time (`setDynamicRibbonGroups`), so
they get the same short-name layout and pass the Excel-labels test. Every command is also in
the command palette under "Plugins › Plugins: <name>".

## Writing one

1. Write the source (see `examples/plugins/text-tools.js`) and the manifest (see
   `examples/plugins/build.mjs`, which embeds the source: `node examples/plugins/build.mjs`).
2. Developer › Plugins… › Install from file… and pick the `.saplugin.json`.
3. Change the code, raise the version, install again (it updates in place).

`console.log` output is kept with the running plugin (the last 200 lines); in development
builds `await window.__plugins.manager()` gives the manager (`runtime(key).output`).
