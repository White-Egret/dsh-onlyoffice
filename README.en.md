# dsh-OnlyOffice

Turns the OnlyOffice capability bridge shipped inside DSH-Desktop into a standalone DSH plugin: fifteen `office_*` AI tools (six status / editing / conversion tools, six offline version-snapshot and soft-lock tools, and three offline Word/PowerPoint structure tools), a local document service, a right-sidebar Documents page, and one-click install/uninstall of the OnlyOffice Document Server. No DSH-Desktop required.

中文版本：[README.md](./README.md)

Changelog: [CHANGELOG.md](./CHANGELOG.md)

> **DSH compatibility**: from 1.2.3, `engines.dsh` is `>=0.2.0` with no upper bound, so later DSH versions are admitted by the manifest; rerun `npm run selftest:all` after upgrading DSH.

> **Provenance**: this plugin was originally the OnlyOffice capability bridge shipped inside [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) (the Host/Client halves in `src-tauri/resources/office-bridge-bundle` plus the install/uninstall/probe backend in `src-tauri/src/office.rs`). It is now standalone: the installer responsibilities that lived in the desktop app's "Install/Uninstall" dialog (Document Server probing, install, uninstall, cleanup, local.json merge, installer cache) are carried by the plugin itself. The bridge Host/Client and the install flow are adapted from upstream, with thanks.

## Features

Fifteen tools. Online editing / conversion (require the Document Server): `office_open`, `office_convert`, `office_read_text`, `office_forcesave`, `office_generate`; `office_status` also runs without a Document Server (returning `ok:false` / `docserverHealthy:false`); version snapshots and soft locks (offline, new in v1.1.0): `office_snapshot`, `office_snapshot_list`, `office_restore_snapshot`, `office_lock`, `office_unlock`, `office_lock_status`; Word/PPT structure tools (offline, new in v1.2.0, no Document Server required): `office_set_header_footer`, `office_merge_docs`, `office_split_doc`.

- **office_status** — whether the Document Server is reachable, its port, the documents folder, the registered document count, and each document's current session `key`, `generation`, `savedAt`, `lastStatus` (plus `lastCallback` for the latest callback outcome);
- **office_open** — open a local Office document (docx/xlsx/pptx etc.) with OnlyOffice, returns a browser-openable edit link and this session's `key` (for `office_forcesave`; re-opening mints a new key); edits are written back to the original file on save;
- **office_convert** — convert between 25+ formats (docx/xlsx/pptx → pdf/txt/csv/odt…);
- **office_read_text** — convert an Office document to plain text and read it back (texts over 20 000 chars are written to a file, returning path + preview);
- **office_forcesave** — force-save (forcesave) a document currently open in OnlyOffice; `key` comes from the latest `office_open` / `office_status` result;
- **office_generate** — headlessly generate docx/xlsx/pptx with the OnlyOffice document builder.
- **office_snapshot** — take an immutable version snapshot of a local file (optional `label`), returns `snapId`; pure local file operation, works offline;
- **office_snapshot_list** — list all snapshots of a document in creation order (oldest → newest) with `snapId` / `label` / `createTime` / `size` / `auto`;
- **office_restore_snapshot** — restore a document to a `snapId`: first backs up the current version as a new snapshot (`backupSnapId`), then atomically replaces the original file; rotates the edit-session key when the document has one (old editor page stops working); guarded by the soft lock;
- **office_lock** — take an application-level soft lock (`lockedBy` defaults to `'agent'`, optional `note`);
- **office_unlock** — release the soft lock; with `lockedBy` only the holder can release it, **without `lockedBy` it unlocks unconditionally**;
- **office_lock_status** — show the current lock holder, time and note;
- **office_set_header_footer** — set header, footer and automatic page numbers on a `.docx` (optional different first page); modifies in place by default (pre-edit auto snapshot, soft-lock guard, session key rotation when open) or saves to a new file with `output`; works offline;
- **office_merge_docs** — merge multiple `.docx` or multiple `.pptx` files in `paths` order into one new file; never modifies sources or overwrites existing outputs; works offline;
- **office_split_doc** — split a `.docx` by section (single-section fallback splits content into two halves) or a `.pptx` into one file per slide; never modifies the source; works offline.

There is also a **local document service** (127.0.0.1:3310, port configurable): `/file/<token>` for the Document Server to fetch files, `/editor/<token>` the editor host page, `/callback/<docId>` the save callback, plus `/docs`, `/upload`, `/status`, `/browse`. A right-sidebar "Documents (OnlyOffice)" page and an "Edit with OnlyOffice" file-preview action are registered too (Client half).

## Installation

```sh
dsh plugin --profile <name> add <dir|tarball|package-name>
```

### From npm (recommended)

```sh
dsh plugin --profile <name> add dsh-onlyoffice
```

Package page: <https://www.npmjs.com/package/dsh-onlyoffice>

### From GitHub

```sh
# pin a commit (recommended: reproducible)
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice#<commit>

# or the latest of the branch
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice
```

### From a tarball

```sh
dsh plugin --profile <name> add ./dsh-onlyoffice-1.2.3.tgz
```

### From a local directory (development)

```sh
dsh plugin --profile <name> add D:\path\to\dsh-OnlyOffice
```

## First use: install the OnlyOffice Document Server

After installing the plugin, open **Settings → OnlyOffice Document Service**:

1. (Optional) fill in the "Install location" (empty = official default `C:\Program Files\ONLYOFFICE\DocumentServer`; another drive such as D: works too; or click "Browse…" for a system folder dialog). Invalid values (system directories / Program Files root / drive root / UNC) are refused at save time.
2. Click **"Install OnlyOffice (Document Server + AI bridge)"**: downloads the official `onlyoffice-documentserver.exe` (~874 MB) → size + SHA-256 + Authenticode verification → elevated silent install (one UAC prompt) → merges `local.json` (JWT secret + private-IP allowance) and restarts the service (a second UAC prompt) → health check → writes this plugin's settings (jwtSecret / docserverUrl / docPort / workspaceDir) → all 15 `office_*` tools become available (snapshot/lock and structure tools keep working offline afterwards; registering tools requires jwtSecret to be configured).
3. Every step scrolls in the "Task" card (download / verify / install / config).

**Installer cache**: a verified installer is stored under **`dsh-office\` inside the npm cache directory** (same family as `dsh-python-office-tools`' `dsh-python\`), so the next install reuses it without downloading again (hit criterion = file size + SHA-256). Override with `installerCacheDir`.

> The install is machine-wide (four Windows services) and shows two UAC prompts: one when the install starts, and one near the end when `local.json` is merged and the service restarted. **Your documents are untouched.**

**The plugin works without OnlyOffice**: with no jwtSecret configured the plugin quietly registers no tools — it never blocks DSH startup.

## How to uninstall

- **Uninstall OnlyOffice**: click **"Uninstall OnlyOffice…"** on the settings page — runs the official uninstaller (silent, one UAC prompt) and clears this plugin's settings. The official uninstaller leaves ~33 MB of static files and `%ProgramData%\ONLYOFFICE` runtime data; click **"Clean leftovers"** afterwards to remove them.
- **Remove the plugin (takes OnlyOffice with it)**: just click the red "Uninstall" button on the plugin detail page. Once the plugin is gone from the profile it runs the official uninstaller, cleans up the leftovers, and then deletes its own settings directory (`<DSH_HOME>\dsh-onlyoffice`).
  - ⚠ **"Uninstalled" on the plugin page only means the plugin itself is deregistered** — the OnlyOffice uninstall itself happens afterwards in a background process and shows **two UAC prompts** (one for the uninstaller, one for the cleanup). The plugin sends system notifications: a warning that two UAC prompts are coming, and a completion notice **only after both elevations have finished** — trust that notice, not the plugin page state, for whether OnlyOffice is gone.
  - The decision comes from the real profile manifests: the host removes a plugin in the order "drop it from `dsh.profile.bundles` → unload its runtime contributions → run `pnpm remove`". This plugin **polls `dependencies` every 2 s (up to 120 s)** and starts the uninstall the moment `pnpm remove` lands (the first UAC typically appears within seconds of removal); if the dependency is still listed when the poll times out, this was a disable/reload and **nothing is touched** — disabling the plugin never deletes OnlyOffice.
  - **Only an OnlyOffice this plugin installed is removed**: the install pipeline records `installedByPlugin` on success. Without that marker (you installed OnlyOffice yourself, or the desktop app did), removing the plugin deletes only its own settings directory and leaves OnlyOffice alone.
  - The elevated steps (uninstaller + cleanup, one UAC each) run in a **detached process outside DSH**, so closing DSH right after removing the plugin does not interrupt them; the outcome is written to `<DSH_HOME>\dsh-onlyoffice\plugin.log` (on success that directory — log included — is deleted, and the system notification is the final receipt).
  - Want to keep an installed OnlyOffice and drop only the plugin? **Disable** it with `dsh plugin` instead of removing it, or reinstall within 120 seconds of removal (before the poll gives up).

## Where to configure

**Settings → OnlyOffice Document Service** (a top-level settings page, after the built-in pages). Everything is there: status, install location, install / uninstall / clean, task progress.
The plugin detail page (Plugins → this plugin) keeps a one-line summary pointing at the settings page.

## Configuration (cordis.patch.yml row config)

| Field | Default | Meaning |
|---|---|---|
| `docserverUrl` | empty = `http://127.0.0.1:8080` from `docserverPort` | Document Server URL |
| `jwtSecret` | empty = settings file (written at install) → then Document Server's `local.json` | JWT secret |
| `docPort` | `3310` | local document service port (bumps 3310..3319 when taken) |
| `workspaceDir` | `%USERPROFILE%\Documents\DSH-Office` | documents folder |
| `docserverPort` | `8080` | Document Server port |
| `installerCacheDir` | empty = `<npm cache root>\dsh-office\` | OnlyOffice installer cache |
| `settingsDir` | `<DSH_HOME>\dsh-onlyoffice` | plugin settings dir (plugin-settings.json / plugin.log) |
| `failOnStartupError` | `false` | startup failure never affects DSH |
| `callbackAuth` | `jwt` | save-callback verification: `jwt` requires a valid HS256 JWT signed with the same `jwtSecret` (default, recommended); `off` skips verification (fallback only when a self-hosted DS has JWT disabled — anyone who can reach the local port could forge a save callback) |
| `maxAutoSnapshots` | `20` | automatic snapshots kept per document (pre-save-callback backups, pre-restore backups and pre-edit header/footer backups all count as `auto`; oldest are pruned first); `0` = disable the pre-save-callback auto snapshot (pre-restore and pre-edit header/footer safety backups are still created and kept); manual snapshots are never pruned |

### Callback and origin security

- **Save callbacks are verified** (`callbackAuth: jwt`, default): `/callback/<docId>` only writes to disk with a valid HS256 JWT signed with the same `jwtSecret` (`Authorization: Bearer <token>`, bare `Authorization`, or a body `token`); a failed check returns 403 and writes nothing. If the secrets differ (`local.json` vs. the plugin's `jwtSecret`), callbacks are rejected with 403 and logged to `plugin.log`; `lastCallback` from `office_status` and `GET /status` shows the latest callback outcome (persisted to `<settingsDir>\last-callback.json`, survives restarts). Writes go through a same-directory temp file and an atomic rename; a failed write returns `{error:1}` and leaves the original file untouched.
- **Document-service origin checks**: `/open`, `/browse`, and `/upload` accept only local origins — any local DSH page port (`http://127.0.0.1:<port>` / `http://localhost:<port>`), the exact DSH Desktop app-shell origin `dsh-app://app` (even when the browser marks it `Sec-Fetch-Site: cross-site`), and server/script calls without origin headers pass; a non-local `Origin`/`Referer` or `Sec-Fetch-Site: cross-site` gets 403. The read-only `/docs` and `/status` do not reject origins (but only receive a CORS header for local origins and `dsh-app://app`, and trusted preflights receive `Access-Control-Allow-Private-Network: true` when requested).
- **JWT expiry check**: `verifyJwt` checks a numeric `exp` for expiry with a 60 s clock tolerance (matching the Document Server outbox `clockTolerance`); tokens without `exp`, or with a non-numeric `exp`, still pass.

### Edit-session keys and persistence

- **A fresh random key per open / re-render**: `office_open`, `GET /open`, `POST /browse`, and `POST /upload` each mint a new 32-character lowercase hex random `document.key` (`crypto.randomBytes(16)`); the first `GET /editor/<token>` uses that generation. Rendering the same edit link again (refresh / reopen) mints the next generation and the old key stops working immediately (callbacks carrying it are judged `stale key`, nothing is downloaded or written).
- **Saving never changes the key**: autosave / `office_forcesave` within one editing session keep the same key, and repeated saves all pass verification; `generation` only increases when a key is minted.
- **Session persistence**: the session table is written atomically to `<DSH_HOME>\dsh-onlyoffice\doc-sessions.json` (`version:1`, only `id/path/name/key/generation/renderCount/openedAt/savedAt/lastStatus/keyIssuedAt` — no secrets or tokens). After a bridge restart the sessions are restored and an old editor page can still save and write back with its current key; rendering the same edit link again after a restart also mints a new key. Only a never-registered docId is recorded as `unknown document`.

### Version snapshots and soft locks (offline, new in v1.1.0)

- **Where they live**: under `<settingsDir>` (default `<DSH_HOME>\dsh-onlyoffice\`) — `snapshots\<docId>\index.json` (index) + `snapshots\<docId>\<snapId>.<ext>` (immutable copies), and `locks.json` (soft locks). `docId` matches the edit session: first 16 hex of `sha256(absolute path)`; entries are whitelisted fields and never contain secrets or tokens.
- **Snapshots**: `office_snapshot` creates manual snapshots (`auto:false`, never pruned automatically). `snapId` = local time `YYYYMMDDHHmmssSSS` + three-digit sequence + 3 random hex bytes, and the index also carries an explicit incrementing `order`; `office_snapshot_list` sorts by `order` (oldest → newest), stable even for rapid same-millisecond snapshots. Copies are read-only.
- **Automatic snapshots**: for save callbacks (status 2/6), after the new content is downloaded to the temp file and before the original is replaced, the bridge snapshots the current old version (`auto:true`, label `保存回调前自动备份（status=…）`); a failed save-callback auto snapshot only logs a warning and **never blocks the save**. Only the latest `maxAutoSnapshots` `auto` snapshots per document are kept (default 20); older ones are pruned with their files. Manual snapshots are never pruned. In-place `office_set_header_footer` also writes an `auto:true` backup before overwriting (this safety backup is still created even with `maxAutoSnapshots:0`).
- **Restore**: `office_restore_snapshot` first backs up the current version as a new snapshot (`backupSnapId`, `auto:true`), then copies the snapshot to a same-directory temp file and `rename`s it over the original atomically. A missing or invalid `snapId` fails immediately without a backup or touching the file. If the document has an edit session in this bridge, a successful restore rotates the session key (`reopened:true`, `newKey`, `generation+1`) so the old editor page stops working and must be reopened with `office_open`; without a session it returns `reopened:false` and does not touch `doc-sessions.json`.
- **Soft-lock boundary**: the soft lock only guards **our own writes to the original file** (`office_restore_snapshot` and the **in-place mode of `office_set_header_footer`**) — a lock held by someone else makes the tool throw without writing; a caller-supplied `lockedBy` equal to the current holder is allowed; unlocking allows it. `office_set_header_footer` with `output` writes a new file without touching the original and is not blocked by the lock; `office_snapshot` only reads the original and is not blocked. **A soft lock cannot stop a person editing and saving inside the OnlyOffice editor**: save callbacks are always written (never rejected); when locked they only add `lastCallback.lockNotice` ("文档被 <lockedBy> 软锁（note）——此次保存仍已写盘"). `office_unlock` without `lockedBy` unlocks unconditionally; a mismatched `lockedBy` fails. The lock is an advisory coordination mechanism, not a security boundary (the holder name is self-reported).
- **office_status** additionally reports `locksCount` (number of entries in `locks.json`).

## Offline document structure tools (new in v1.2.0)

These three tools rewrite XML parts inside the OOXML zip package directly. They do **not** need a running Document Server (tools are registered once the bridge has `jwtSecret` configured), enforce a **128 MB** input file limit, and throw readable errors without partial outputs on failure. `jszip` is bundled under `lib/vendor/`, so they do not rely on `node_modules` in the profile.

| Tool | Parameters | Behaviour |
|---|---|---|
| `office_set_header_footer` | `path*` (.docx), `header?`, `footer?`, `pageNumber?`, `differentFirstPage?`, `output?`, `lockedBy?` | Writes header/footer references into every `w:sectPr` (including self-closing ones): replaces `default` references, preserves `even` designs; footer supports fixed text + automatic page number (`PAGE` field, centered "第 1 页"). `differentFirstPage:true` writes `titlePg` plus blank first header/footer references; `false` removes `titlePg`; omitted leaves first-page settings untouched |
| `office_merge_docs` | `paths*` (≥2, all `.docx` or all `.pptx`), `output?` | Merges in `paths` order into a new file (default `<first-name>-merged.docx` / `.pptx`, `-1` suffix on collision); an explicit `output` that already exists is rejected |
| `office_split_doc` | `path*` (`.docx` / `.pptx`), `mode?` (`auto` / `section` / `slide`), `outputDir?` | docx files `<stem>-part-01.docx`…, pptx files `<stem>-slide-01.pptx`…; default directory `<stem>-parts` (`-parts-1` suffix on collision), explicit `outputDir` never overwrites same-name files |

- **Safety and concurrency**: in-place `office_set_header_footer` first saves an `auto:true` snapshot of the old file (returned as `backupPath` / `backupSnapId`), then atomically replaces the original, checks the soft lock (`lockedBy` must match holder), and rotates the edit-session key when a session exists (`reopened:true, newKey` — reopen via `office_open`). With `output` the original is untouched, no snapshot is taken and the soft lock is not required. Merge and split never modify source files.
- **Example prompts**:
  - "Add header 'ACME Corp' and page numbers to every page of D:\docs\report.docx, but nothing on the first page" → `office_set_header_footer({ path, header: 'ACME Corp', pageNumber: true, differentFirstPage: true })`
  - "Merge these three Word files in order" → `office_merge_docs({ paths: ['D:\\docs\\a.docx', 'D:\\docs\\b.docx'] })`
  - "Split this PowerPoint into single-slide files" → `office_split_doc({ path: 'D:\\docs\\deck.pptx' })`
- **Known limits**:
  - docx merge: paragraph-level section properties are kept in place and headers/footers referenced by moved sections are copied with remapped references; **footnote/endnote and comment reference markers are removed (not carried over)**; `numbering.xml` is not merged across documents (list numbering from sources may fall back or be lost); charts, SmartArt and OLE objects are copied on a best-effort closure basis.
  - pptx merge: slides are appended in the source `p:sldIdLst` order with their layout/master/theme closure copied and masters registered; **sections (`p14:sectionLst`) are not merged and speaker notes are not carried over**; when slide sizes differ, the first document's slide size wins.
  - split: a single-section docx uses `mode:'section-fallback'` (two halves by top-level content elements, error if fewer than two); single-slide pptx files keep masters/layouts/theme and **their own speaker notes** (so they are not tiny), but hyperlinks to other pages break inside a one-page file and section/custom-show lists are removed.

## Relation to the DSH-Desktop bridge plugin

It collides with the desktop-shipped `@local/dsh-desktop-office-bridge` on the **six original editing / conversion tools** (same names), so they cannot coexist — disable/remove the old bridge before migrating. This plugin now has 15 `office_*` tools: besides the original six, six offline snapshot / soft-lock tools added in v1.1.0 and three offline structure tools added in v1.2.0 (`office_set_header_footer`, `office_merge_docs`, `office_split_doc`).

Known limitations: targets the Web GUI (`webServer` injection, not loaded in headless profiles); downloading the 874 MB installer needs the network (use `installerCacheDir` for a cached copy, or download manually from the [official install page](https://helpcenter.onlyoffice.com/docs/installation/docs-community-install-windows.aspx)).

Callback troubleshooting: check `lastCallback` from `office_status` (`error: "stale key"` means the callback's key is no longer the current session key; `unknown document` means the docId was never registered, or the session file was lost/corrupted and the bridge started with empty sessions) and `<settingsDir>\plugin.log`. **Editing the same file in several tabs keeps only the last session**: a later open/render supersedes the earlier key, so saves from the earlier page are judged `stale key` and not written (single-session model by design). Only use `callbackAuth: off` when a self-hosted DS has JWT disabled; anyone who can reach the local port can then forge save callbacks.

## Acknowledgements and third-party licenses

- Parts of the OOXML header/footer, merge/split and vendor resolver logic are ported from [lianghui-cmd/dsh-onlyoffice-bridge](https://github.com/lianghui-cmd/dsh-onlyoffice-bridge) (MIT License, Copyright (c) 2026 lianghui-cmd) with modifications, retaining its copyright notice.
- `lib/vendor/` bundles `jszip@3.10.2` (dual-licensed `MIT OR GPL-3.0-or-later`; this plugin distributes it under the **MIT** option) and its 12 transitive dependencies (MIT / ISC / Zlib licenses). Full license texts are in [THIRD-PARTY-NOTICES.md](./THIRD-PARTY-NOTICES.md) and `lib/vendor/<pkg>/LICENSE*`.

## License

MIT (same as upstream [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop), see [LICENSE](./LICENSE)).
