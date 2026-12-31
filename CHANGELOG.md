# Changelog

All notable changes to `dsh-onlyoffice` (formerly `dsh-OnlyOffice`) are recorded here. Versions follow [Semantic Versioning](https://semver.org/).

中文版本见下半部分。

## [1.2.3] — 2026-12-31

### Changed

- **Removed the DSH engine upper bound.** `engines.dsh` relaxes from `>=0.2.0 <0.5.0` to `>=0.2.0`, so DSH `0.4.0-rc.2` and all later releases are admitted by the manifest. Version bumped to **1.2.3**; no runtime behavior changed.

## [1.2.2] — 2026-12-30

### Fixed

- **Right-sidebar "Documents (OnlyOffice)" falsely reported "OnlyOffice 文档服务未运行" in DSH Desktop even though bridge (3310) and Document Server (8080) were healthy.** The sidebar's `discoverBase()` fetches `http://127.0.0.1:3310/status` from the `dsh-app://app` page, which is a cross-origin request (and marked `Sec-Fetch-Site: cross-site` by Chromium). The bridge's CORS allowlist only covered `http(s)://127.0.0.1` / `localhost`, so the browser blocked the response; and `isTrustedDocRequest` would have rejected `/open`, `/browse`, and `/upload` with 403 `untrusted origin`. The bridge now explicitly trusts only the exact origin `dsh-app://app` (not `dsh-app://shell` or lookalike hosts) for CORS and origin checks, and answers `Access-Control-Allow-Private-Network: true` on trusted preflights that request it. Version bumped to **1.2.2**.

### Tests

- Added `tests/callback.test.mjs` case `1.8` covering `dsh-app://app` `/status` CORS, preflight + private-network header, cross-site-flagged `/open` and `/upload`, and negative cases for `dsh-app://shell`, `dsh-app://app.evil.example`, and external origins.

## [1.2.1] — 2026-12-30

### Fixed

- **Settings POST routes rejected in DSH Desktop (`跨站请求已拒绝：Origin/Referer 缺失或与本服务地址不符`).** Desktop serves the UI from `dsh-app://app` and its `protocol.handle` forwarder (`forwardWebRequest`) strips `Origin` and `sec-fetch-site` while keeping `Referer: dsh-app://app/` and substituting the Desktop-private session cookie. `guardPost` now accepts requests with no `Origin` when `Referer` is absent, matches `Host`, or is `dsh-app://app`, still rejects non-`same-origin` `Sec-Fetch-Site`, and validates any supplied `Origin` against `Host`. Cross-site protection remains enforced by `SameSite=Strict` HttpOnly cookies plus the host's `isTrustedApiRequest` and cookie authentication on every `webServer` route.

### Tests

- Added `tests/settings-routes.test.mjs` (wired into `tests/run.mjs`), exercising the real `apply()` settings routes over HTTP for Desktop-forwarded, origin-less local, direct same-origin, and cross-site header shapes. Version bumped to **1.2.1**.

## [1.2.0] — 2026-12-30

### Added

- **Three offline OOXML structure tools (15 tools in total, v1.2.0).** `office_set_header_footer`, `office_merge_docs`, and `office_split_doc` rewrite OOXML package parts locally without calling `requireHealthy` or making network requests. They require only a registered bridge (`jwtSecret` configured) and work while the Document Server is offline.
  - `office_set_header_footer` writes header/footer references into every `w:sectPr` (self-closing `<w:sectPr/>` included), replaces `default` references (tolerating attribute order and omitted `w:type`), preserves `even` references, and supports footer text + centered `PAGE` field page numbers. `differentFirstPage:true` writes `titlePg` in schema-correct position (after `cols`, before `docGrid`) plus blank `first` header/footer references; `false` removes `titlePg`; omitted leaves first-page settings untouched.
  - Default in-place `office_set_header_footer` computes the output in memory first, checks the soft lock (`lockedBy` must match the holder), saves an `auto:true` pre-edit snapshot (kept even when `maxAutoSnapshots` is 0), atomically replaces the original via temp file + rename, and rotates the session key (`reopened:true`, `newKey`) when an edit session exists. With `output` it writes a new file without touching or snapshotting the original and never overwrites an existing `output` path.
  - `office_merge_docs` merges ≥2 `.docx` (all docx or all pptx, never mixed) in `paths` order into a new file (`<stem>-merged.<ext>` with `-1` suffix on collision; existing explicit `output` is refused). docx paragraph section breaks stay in `w:pPr`, moved sections' header/footer closures are copied and rIds remapped, and no dangling rIds are produced; pptx slides follow the source `p:sldIdLst` order, copy slide→layout→master→theme closures with cycle-safe caching and content types registered, and register newly copied masters in `p:sldMasterIdLst`.
  - `office_split_doc` splits docx by section (`<stem>-part-01.docx`, each output holding exactly one `sectPr`; single-section documents fall back to two halves `section-fallback` when there are at least two top-level elements) and pptx by slide (`<stem>-slide-01.pptx`, one `p:sldId` with `id="256"`, keeping only that slide, its own notes slide and the masters/layouts/theme; removed slides' notes slides and Content_Types Overrides are precisely removed). Neither source files nor existing output files are ever overwritten.
  - Documented limits (also returned in `notes`): docx merge removes footnote/endnote/comment reference markers and does not merge `numbering.xml` (list numbering may change); complex charts/SmartArt/OLE are best-effort; pptx merge does not merge sections or carry speaker notes and uses the first file's slide size; split single-slide pptx keeps layouts/masters and inter-slide hyperlinks to deleted pages do not work.
  - Input files are capped at 128 MB and must match their extension's real OOXML type. All validation and merging/splitting computation complete in memory before any output file is written.
- **Bundled `jszip` vendor closure with zero npm dependencies.** `lib/vendor/` ships `jszip@3.10.2` (used under its MIT license option) and its 12 transitive dependencies (~1.42 MiB uncompressed, with each package's LICENSE file and `lib/vendor/MANIFEST.json`). `lib/optional-deps.js` lazily loads it and `lib/vendor-resolver.js` resolves bare names only for modules inside `lib/vendor`, so other plugins' module resolution and the staged `.cleanup-runner` (which has no `lib/vendor`) are unaffected. Version bumped to **1.2.0** (`package.json`, `PKG_VERSION`, `package-lock.json`); UI descriptions updated to fifteen tools (values only).
- **License notices.** New `THIRD-PARTY-NOTICES.md` (also in npm `files`) retains the MIT copyright notice for portions adapted from [lianghui-cmd/dsh-onlyoffice-bridge](https://github.com/lianghui-cmd/dsh-onlyoffice-bridge) and includes the license texts of all 13 vendored packages.

### Tests

- Added `tests/ooxml.test.mjs` (pure Node programmatic docx/pptx fixtures via bundled jszip, run through real `apply()` bridges on unreachable DS, wired into `tests/run.mjs`) covering the three tools' structure invariants, header/footer `sectPr` edge cases, relationship closure without dangling rIds, `sldIdLst` ordering, split notes/Override cleanup, non-overwrite, soft-lock/snapshot/key-rotation rules, and the full error matrix. Existing boot / step1 / step2 / step3 / Step 4 suite assertions were minimally adapted from 12 to 15 tools and version 1.2.0.

## [1.1.0] — 2026-12-27

### Added

- **Version snapshots and soft locks — six new offline tools (12 tools in total, v1.1.0).** `office_snapshot`, `office_snapshot_list`, `office_restore_snapshot`, `office_lock`, `office_unlock`, and `office_lock_status` live in the new pure-Node modules `lib/snapshots.js` and `lib/locks.js`: plain local file/JSON operations that never call `requireHealthy` and work while the Document Server is unreachable.
  - Snapshots live under `<settingsDir>\snapshots\<docId>\` (`index.json` + immutable `<snapId>.<ext>` copies). `snapId` = local time `YYYYMMDDHHmmssSSS` + three-digit sequence + 3 random hex bytes, with an explicit incrementing `order` in the index so the list is oldest → newest even for rapid same-millisecond snapshots.
  - `office_restore_snapshot` always backs up the current version first (`backupSnapId`, `auto:true`), then atomically replaces the original through a same-directory temp file + rename. A missing/invalid `snapId` fails immediately without a backup or touching the file. When the document has an edit session, a successful restore rotates the session key (`reopened:true`, `newKey`, `generation+1`) and the old editor page stops working.
  - The soft lock (`locks.json`; `lockedBy` defaults to `agent`, `lockedAt` is epoch ms) only guards our own writes to the original file — currently `office_restore_snapshot`, via `assertWritable`. A lock held by another caller blocks the restore; the holder passes. `office_unlock` without `lockedBy` unlocks unconditionally; a mismatched `lockedBy` fails. The lock cannot stop saves from the OnlyOffice editor: save callbacks are never rejected and only record `lastCallback.lockNotice` when the document is locked.
  - Save callbacks (status 2/6) now take an automatic `auto:true` snapshot of the current old file after the download succeeds and before `renameSync` overwrites it (a failure only warns and never blocks the save). `maxAutoSnapshots` (default 20; 0 disables the pre-save-callback auto snapshot) bounds the kept `auto` snapshots per document; manual snapshots are never pruned.
  - `office_status` additionally reports `locksCount`; `lastCallback` gains `lockNotice` (always present, `null` when the document is unlocked).
  - `tool()` now accepts an explicit `required` list so optional parameters (`label`, `note`, `lockedBy`) are no longer marked required in the tool schema; the six original tools keep their schema.
  - Version bumped to **1.1.0** (`package.json` and `PKG_VERSION`); UI copy in `client.js` / `locale/*.json` now says twelve tools (values only, keys unchanged); READMEs updated; `cordis.patch.yml` gains `maxAutoSnapshots: 20`.

### Security

- **Save callbacks now require a valid HS256 JWT** signed with the same `jwtSecret` (`Authorization: Bearer`, bare `Authorization`, or body `token`; `alg` strictly `HS256`, constant-time signature check). Without a valid token `/callback/<docId>` returns 403 and writes nothing — previously anyone who knew the predictable `docId` could overwrite the file.
- **Writes go through a same-directory temp file and an atomic rename**; a download or rename failure cleans up the temp file, leaves the original untouched, and returns `{error:1}` (previously it still returned `error:0`, so the editor believed a save had landed when it had not).
- **`/open`, `/browse`, and `/upload` reject non-local browser origins** (non-loopback `Origin`/`Referer`, or `Sec-Fetch-Site: cross-site`) with 403. Local DSH pages on any port keep their CORS behavior; server/script calls without origin headers still pass.
- **`lastCallback` is persisted to `<settingsDir>\last-callback.json`** and exposed in `office_status` and `GET /status` (`/dsh-onlyoffice/status` includes it too): timestamp, docId, key, status + Chinese `statusText`, `userdata`, `url`, `error`, `saved`. It never contains the JWT, `Authorization`, or the secret. Valid-token callbacks that fail (unknown document after restart, stale key, missing url, unreachable save source) are recorded with their reason.
- New `callbackAuth` config option (default `jwt`; `off` disables verification only for a self-hosted Document Server with JWT turned off — logs a warning at startup).
- **JWT expiry is now enforced**: `verifyJwt` rejects a token whose numeric `exp` is in the past beyond a 60 s clock tolerance (matching the Document Server outbox `clockTolerance`); tokens without `exp`, or with a non-numeric `exp`, still pass.

### Changed

- **Editing-session keys are reworked.** A document's `document.key` is now a fresh random 32-character lowercase hex value (`crypto.randomBytes(16)`) minted on every `office_open`, `GET /open`, `POST /browse`, `POST /upload`, and on every re-render of the same `/editor/<token>` link; the first render after an open keeps the key the open minted. The old key stops working immediately (`stale key`, nothing downloaded or written). Saving no longer changes the key — repeated saves/forcesaves within one session reuse the same key; the old `computeDocKey`/`opens` scheme is gone and `generation` only increases when a key is minted.
- **Sessions are persisted** (new `lib/session-store.js`) to `<settingsDir>\doc-sessions.json` (`version:1`, atomic temp-file + rename, whitelist of `id/path/name/key/generation/renderCount/openedAt/savedAt/lastStatus/keyIssuedAt`, never secrets or tokens). The bridge restores sessions on start, so an editor page opened before a restart can still save with its current key; a `docId` that was never registered remains `unknown document`, and a corrupt file starts with empty sessions plus a warning.
- **Tool/route contract filled in**: `office_open` returns `key` and `generation`; `office_status.registered[]` carries `key`/`generation`/`savedAt`/`lastStatus` (replacing `opens`); `GET /docs` keeps its old fields and adds `key`/`generation`/`lastStatus`; `GET /open` and `POST /upload` also return `key`; `office_forcesave`'s key now really comes from `office_open`/`office_status`.

### Fixed

- **Remove-plugin auto-uninstall broke after Step 2 added `lib/session-store.js`**: `stageCleanupRunner` only copied `index.js` + `lib/office-install.js` into `.cleanup-runner`, so the detached `--cleanup-on-remove` process died at import with `ERR_MODULE_NOT_FOUND` and never ran the uninstaller (failure was only written to `plugin.log`). The stager now copies every `lib/*.js`, so future modules are carried automatically. Reproduced with a probe before/after and pinned by the new `tests/selftest-runner-stage.mjs`.

### Tests

- New dynamic self-test `tests/selftest-step1.mjs` (real HTTP servers, 20 cases) added to `selftest:all`.
- New dynamic self-test `tests/selftest-step2.mjs` (real HTTP servers, 14 cases) added to `selftest:all`; `tests/selftest-step1.mjs` case 13 and the `exp` assertions were adapted to the new semantics.
- New `tests/selftest-runner-stage.mjs` (dispose-time staging must copy every `lib/*.js` and the staged runner must import standalone) added to `selftest:all`.
- New dynamic self-test `tests/selftest-step3.mjs` (real HTTP servers, 14 cases) added to `selftest:all`; `scripts/selftest-boot.mjs`, `tests/selftest-step1.mjs` and `tests/selftest-step2.mjs` were adapted for 12 tools and the 1.1.0 version assertion.

## [1.0.4] — 2026-12-26

### Changed

- **README now points at the published npm package.** Both language versions list `dsh plugin --profile <name> add dsh-onlyoffice` as the recommended install, link the npm package page, and update the tarball example to `dsh-onlyoffice-1.0.4.tgz`. The "not published yet" note is gone.
- No runtime code changed; `package.json` and `index.js` `PKG_VERSION` moved together to 1.0.4 so npm shows the corrected README.

---

## [1.0.3] — 2026-12-25

### Fixed

- **First UAC prompt now arrives in seconds, not twenty-odd.** After the plugin is removed, the auto-uninstall no longer waits a fixed 20 seconds before checking whether the removal is real. It polls the profile manifests every 2 s (up to 120 s) and starts the moment `pnpm remove` lands. If the dependency is somehow still listed at the timeout, it concludes "disable" and touches nothing.
- **"Uninstalled" on the plugin page no longer looks like a lie.** That label only means the plugin itself is deregistered; the OnlyOffice uninstall runs afterwards and needs two UAC confirmations. The background cleanup process now sends Windows notifications: one up front warning that two UAC prompts are coming, and a completion notice only after both elevated steps have finished (failure gets its own notice pointing at the log).

### Changed

- **Package renamed to the npm-valid lowercase `dsh-onlyoffice`** (was `dsh-OnlyOffice`). The npm package name, the Cordis row `id`/`name`, the client module registration id and the `plugins.bundle.config` slot key all moved together; visible UI copy is unchanged.
- Notification uses a `NotifyIcon` balloon tip rather than a WinRT toast: on Windows 11 `ToastNotificationManager.CreateToastNotifier` rejects unpackaged processes (`0x80073D54`, no package identity), even from Windows PowerShell 5.1 with the classic PowerShell AUMID.
- New regression self-test `scripts/selftest-1.0.3.mjs` (polling, the three notifications, balloon implementation).

## [1.0.2] — 2026-12-24

### Added

- **Removing the plugin now takes OnlyOffice with it.** Uninstalling from the plugin detail page runs the official uninstaller, cleans leftovers, then deletes the plugin's own settings directory.
- **Task card moved under the install section** — it used to sit at the very top of the settings page, far from the button that produces it.

### How automatic removal decides

The host removes a plugin in order: drop it from `dsh.profile.bundles`, unload runtime contributions (`dispose`), then run `pnpm remove`. The plugin waits for `pnpm remove` to land and re-checks `dependencies`:

| After the wait | `dependencies` | Action |
|---|---|---|
| Real removal | package gone | uninstall OnlyOffice + clean leftovers |
| Disable / reload | package still listed | nothing — environment untouched |
| No manifest readable | unknown | nothing — keep the install rather than risk deleting it |

Two more guards: only an OnlyOffice **this plugin** installed is removed (`installedByPlugin`, written by the install pipeline), and the elevated steps run in a **detached process** so closing DSH right after removal does not interrupt them.

### Fixed

- **Cleanup process could not start.** The runner was spawned from the package's own `index.js` 20 s later, when `pnpm remove` had already deleted the package (`ENOENT`). It is now copied to `<DSH_HOME>\dsh-onlyoffice\.cleanup-runner\` synchronously during `dispose`, while the files still exist.
- **Pointless UAC prompt.** Cleanup probes for leftover directories first and skips the elevated call when there is nothing to delete.

### Tests

- New regression self-test `scripts/selftest-1.0.2.mjs` (task-card position, removal decision table, runner staging).

## [1.0.1] — 2026-12-24

### Fixed

- Settings page title is now **OnlyOffice 文档服务** / **OnlyOffice Document Service** (nav label, locale metadata, display name and cross references).
- **"Browse…"** picked directory fills the input immediately; "Save location" also echoes the server-normalised value.
- Install copy now says **two UAC prompts** (installer, then `local.json` merge + service restart), matching the real flow.
- **Right-sidebar editor now renders.** The editor view's root container had lost `height:100%`, collapsing the flex iframe container to zero height. Restored the original `docRoot` / `fill` / `iframe` styles.
- **"Clean leftovers" stays visible after uninstalling.** Status now carries a persistent `cleanupOffered` flag plus a leftover-directory probe.

### Tests

- New regression self-test `scripts/selftest-fixes.mjs`.

## [1.0.0] — 2026-12-24

### Added

- Initial standalone release, extracted from the OnlyOffice capability bridge shipped inside [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop).
- Six AI tools: `office_status`, `office_open`, `office_convert`, `office_read_text`, `office_forcesave`, `office_generate`.
- Local document service on `127.0.0.1:3310` (auto-bumps to 3319) plus the right-sidebar "Documents (OnlyOffice)" page and "Edit with OnlyOffice" preview action.
- Settings page **OnlyOffice 文档服务** with status, install location picker, one-click install / uninstall / clean, task log and installer cache.
- Installer pipeline: download (~874 MB, resumable) → size + SHA-256 + Authenticode checks → silent elevated install → `local.json` merge (JWT + private-IP allowance) → service restart → health check. Optional custom install directory; installer cached under `<npm cache>\dsh-office\`.
- MIT license.

---

# 更新记录（中文）

## [1.2.3] — 2026-12-31

### 变更

- **取消 DSH 版本上限。** `engines.dsh` 从 `>=0.2.0 <0.5.0` 放宽为 `>=0.2.0`，DSH `0.4.0-rc.2` 及以后版本都不再被清单拒绝。版本号升至 **1.2.3**；运行时行为无变化。

## [1.2.2] — 2026-12-30

### 问题修复

- **修复 DSH 桌面端右侧栏「文档（OnlyOffice）」误报「OnlyOffice 文档服务未运行」（实际桥接 3310 与 Document Server 8080 均健康）。** 右栏 `discoverBase()` 从 `dsh-app://app` 页面直接 `fetch` `http://127.0.0.1:3310/status`，对浏览器是跨源请求（且 `Sec-Fetch-Site` 被标为 `cross-site`）。桥接 CORS 只放行 `http(s)://127.0.0.1` / `localhost`，导致浏览器拦截响应；`isTrustedDocRequest` 也会把后续 `/open`、`/browse`、`/upload` 判为 403 `untrusted origin`。现在桥接只精确信任主界面源 `dsh-app://app`（不含 `dsh-app://shell` 和伪装域名），并在受信预检请求私有网络权限时回 `Access-Control-Allow-Private-Network: true`。版本号升至 **1.2.2**。

### 测试

- 在 `tests/callback.test.mjs` 新增用例 `1.8`，覆盖 `dsh-app://app` 的 `/status` CORS、预检与私有网络头、带 `cross-site` 标记的 `/open` 和 `/upload` 放行，以及 `dsh-app://shell`、伪装域名、外站来源拒绝。

## [1.2.1] — 2026-12-30

### 问题修复

- **修复 DSH 桌面端设置页 POST 全部被拦（`跨站请求已拒绝：Origin/Referer 缺失或与本服务地址不符`）。** 桌面端界面运行在 `dsh-app://app` 下，`protocol.handle` 的 `forwardWebRequest` 转发时会删掉 `Origin` 和 `sec-fetch-site`，保留 `Referer: dsh-app://app/`，并把 Cookie 换成桌面端私有凭据。`guardPost` 现在在 `Origin` 缺失时，允许 `Referer` 缺失、与 `Host` 一致或为 `dsh-app://app` 的请求；继续拒绝非 `same-origin` 的 `Sec-Fetch-Site`，且带了 `Origin` 时必须与 `Host` 一致。跨站防护仍由 `SameSite=Strict` HttpOnly Cookie 与宿主对每个 `webServer` 路由执行的 `isTrustedApiRequest` 和 Cookie 鉴权兜底。

### 测试

- 新增 `tests/settings-routes.test.mjs`（已接入 `tests/run.mjs`），通过真实 `apply()` 设置路由 + 真实 HTTP 覆盖桌面端转发、无来源头本机调用、浏览器同源直连和跨站拒绝。版本号升至 **1.2.1**。

## [1.2.0] — 2026-12-30

### 新增

- **三个离线 OOXML 结构工具（工具总数 12 → 15，v1.2.0）。** `office_set_header_footer`、`office_merge_docs`、`office_split_doc` 在本地直接改写 OOXML 部件，不调用 `requireHealthy`、不发网络请求；只要桥接已注册（配了 `jwtSecret`），Document Server 不在线也能用。
  - `office_set_header_footer` 给每个 `w:sectPr`（含自闭合 `<w:sectPr/>`）写页眉/页脚引用：替换 `default` 引用（兼容属性顺序和省略 `w:type`）、保留 `even`；页脚支持固定文字 + 居中 `PAGE` 域页码（「第 1 页」）。`differentFirstPage:true` 按 schema 顺序写入 `titlePg`（`cols` 之后、`docGrid` 之前）和空白首页页眉页脚引用；`false` 移除 `titlePg`；不传不动首页设置。
  - 默认原地修改的 `office_set_header_footer` 先在内存算好新字节、检查软锁（`lockedBy` 需与持有人一致），打 `auto:true` 修改前快照（`maxAutoSnapshots:0` 也仍保留这份安全备份），经同目录临时文件 + rename 原子替换；有编辑会话时轮换 key（`reopened:true`、`newKey`）。传 `output` 另存新文件时不动也不备份原文件，且绝不覆盖已存在的 `output`。
  - `office_merge_docs` 按 `paths` 顺序合并 ≥2 个全 `.docx` 或全 `.pptx`（不混格式）为新文件（默认 `<原名>-merged.<ext>` 冲突顺延 `-1`，显式 `output` 已存在则拒绝）。docx 段落级分节留在 `w:pPr` 内、被搬入分节引用的页眉页脚部件事一并复制并重映射 rId（不产生悬空 rId）；pptx 按源 `p:sldIdLst` 页序追加，防环闭包复制 slide→layout→master→theme 并登记内容类型、把新母版注册进 `p:sldMasterIdLst`。
  - `office_split_doc`：docx 按节拆分（输出 `<原名>-part-01.docx`，每份恰含 1 个 `sectPr`；只有一个分节且顶层内容元素 ≥2 时走 `section-fallback` 均分两份）；pptx 按页拆分（`<原名>-slide-01.pptx`，`sldId` 仅一项 `id="256"`，只保留该页 slide 与其自身备注页及母版/版式/主题，精确清除被删页的备注页与 Content_Types Override）。两者都不改源文件、不覆盖已有文件。
  - 限制（同时写进返回的 `notes`）：docx 合并会移除脚注/尾注与批注引用标记、不合并 `numbering.xml`（列表编号可能丢失或沿用基底），复杂图表/SmartArt/OLE 尽力复制；pptx 合并不合并分节、不搬运演讲者备注、页面尺寸沿用首个文档；拆成单页 pptx 保留母版版式主题与本页备注，但跨页超链接与分节/自定义放映列表不保留。
  - 输入上限 128 MB 且扩展名须与实际 OOXML 内容一致；所有校验与合并/拆分计算都在内存完成后才写输出文件，错误时零输出残留。
- **随包 vendor `jszip` 闭包，零 npm 依赖。** `lib/vendor/` 内置 `jszip@3.10.2`（按 MIT 许可选项分发）及其 12 个传递依赖（未压缩约 1.42 MiB，保留各包 LICENSE 与 `lib/vendor/MANIFEST.json`）。`lib/optional-deps.js` 懒加载，`lib/vendor-resolver.js` 只对 `lib/vendor` 内的模块兜底解析裸名，不影响其他插件解析，也不影响没有 `lib/vendor` 的 `.cleanup-runner` 副本。`package.json`、`PKG_VERSION` 与 `package-lock.json` 版本同步为 **1.2.0**；UI 文案更新为十五个工具（仅改值）。
- **许可声明。** 新增 `THIRD-PARTY-NOTICES.md`（并加入 npm `files`），保留参考项目 [lianghui-cmd/dsh-onlyoffice-bridge](https://github.com/lianghui-cmd/dsh-onlyoffice-bridge) 的 MIT 版权声明，并收录全部 13 个内置依赖包的许可证原文。

### 测试

- 新增 `tests/ooxml.test.mjs`（用内置 jszip 现场生成纯 Node docx/pptx 夹具，经真实 `apply()` 桥接在不可达 DS 下走公共工具接口测试，接入 `tests/run.mjs`）：覆盖页眉页脚各形态与顺序、合并关系闭包无悬空 rId、pptx `sldIdLst` 页序、拆分备注页与 Override 清理、不覆盖规则、软锁/快照/key 轮换、完整错误矩阵。既有 boot / step1 / step2 / step3 与 Step 4 套件中 12 工具数和 1.1.0 版本断言最小适配为 15 与 1.2.0。

## [1.1.0] — 2026-12-27

### 新增

- **版本快照与软锁：六个新的离线工具（共 12 个工具，v1.1.0）。** `office_snapshot`、`office_snapshot_list`、`office_restore_snapshot`、`office_lock`、`office_unlock`、`office_lock_status` 实现在新的纯 Node 模块 `lib/snapshots.js`、`lib/locks.js` 里：纯本地文件/JSON 操作，不调用 `requireHealthy`，Document Server 不可达时照常可用。
  - 快照存放在 `<settingsDir>\snapshots\<docId>\`（`index.json` + 不可变副本 `<snapId>.<ext>`）。`snapId` = 本地时间 `YYYYMMDDHHmmssSSS` + 三位序号 + 3 字节随机 hex，索引另带显式自增 `order`，列表按 `order` 升序（最旧→最新），同毫秒连续创建也稳定。
  - `office_restore_snapshot` 一定先备份当前版本（`backupSnapId`，`auto:true`），再经同目录临时文件 + rename 原子替换原文件；`snapId` 不存在/非法直接报错，不产生备份、不动文件。该文档有编辑会话时，回滚成功会轮换会话 key（`reopened:true`、`newKey`、`generation+1`），旧编辑页失效。
  - 软锁（`locks.json`；`lockedBy` 默认 `agent`，`lockedAt` 为毫秒时间戳）只拦我们自己的写原文件操作 —— 当前为 `office_restore_snapshot`（走 `assertWritable`）；他人持锁时回滚被拒，持有者放行。`office_unlock` 不传 `lockedBy` 为无条件解锁，传了不匹配的 `lockedBy` 会报错。软锁拦不住 OnlyOffice 编辑器里的用户保存：回调永不拒收，被锁时只在 `lastCallback.lockNotice` 提示。
  - 保存回调（status 2/6）在下载成功之后、`renameSync` 覆盖之前，自动给当前旧文件打一份 `auto:true` 快照（失败只 warn、不阻断保存）。`maxAutoSnapshots`（默认 20；0 = 关闭保存回调前自动快照）限制每个文档保留的 `auto` 份数；手工快照永不淘汰。
  - `office_status` 增加 `locksCount`；`lastCallback` 增加 `lockNotice`（始终存在，无锁时为 `null`）。
  - `tool()` 工厂支持显式 `required` 列表，`label`/`note`/`lockedBy` 等可选参数不再被标成必填；旧 6 个工具 schema 不变。
  - 版本升到 **1.1.0**（`package.json` 与 `PKG_VERSION` 同步）；`client.js` / `locale/*.json` 的「六个工具」文案改为十二个（只改值、不改键）；README 中英更新；`cordis.patch.yml` 增加 `maxAutoSnapshots: 20`。

### 安全

- **保存回调必须通过 HS256 JWT 验签才写回**（与编辑器配置同一把 `jwtSecret`；支持 `Authorization: Bearer`、裸 `Authorization`、body `token`；`alg` 严格 `HS256`、签名常量时间比较）。没有有效 token 的 `/callback/<docId>` 一律 403 且不写任何文件 —— 此前 docId 可预测，任何知道路径的进程都能覆盖原文件。
- **写回改为「同目录临时文件 → rename 原子替换」**；下载或 rename 失败会清掉临时文件、原文件原样不动，并回 `{error:1}`（此前失败也回 `error:0`，编辑器以为存上了）。
- **`/open`、`/browse`、`/upload` 拒绝非本机浏览器来源**（非回环 `Origin`/`Referer` 或 `Sec-Fetch-Site: cross-site`）回 403；本机任意端口的 DSH 页面 CORS 行为不变，不带来源头的服务器/脚本调用照常放行。
- **`lastCallback` 持久化到 `<settingsDir>\last-callback.json`**，并在 `office_status` 与 `GET /status`（含设置页 `/dsh-onlyoffice/status`）可见：时间、docId、key、status 与中文 `statusText`、`userdata`、`url`、`error`、`saved`。绝不包含 JWT、`Authorization` 或密钥。验签通过但失败的回调（重启后未知文档、stale key、缺 url、保存源不可达）同样记录原因。
- 新增 `callbackAuth` 配置项（默认 `jwt`；`off` 不验签，仅当自建 Document Server 关闭 JWT 时兜底，启动时打 WARN）。
- **JWT 过期校验**：`verifyJwt` 对带数值 `exp` 的 token 检查过期，允许 60 s 时钟容差（与 Document Server outbox 的 `clockTolerance` 对齐）；不带 `exp` 或 `exp` 非数值的照旧通过。

### 变更

- **编辑会话 key 重做**：文档的 `document.key` 改为每次 `office_open`、`GET /open`、`POST /browse`、`POST /upload` 以及同一 `/editor/<token>` 链接再次渲染时新生成的随机 32 位小写十六进制值（`crypto.randomBytes(16)`）；open 后的首次渲染沿用 open 生成的那一代。旧 key 立即失效（判 `stale key`，不下载不写盘）。**保存不再换 key** —— 同一会话内多次保存 / forcesave 复用同一 key；旧的 `computeDocKey`/`opens` 方案已删除，`generation` 只在换 key 时递增。
- **会话持久化**（新增 `lib/session-store.js`）：原子写盘到 `<settingsDir>\doc-sessions.json`（`version:1`，同目录临时文件 + rename，白名单字段 `id/path/name/key/generation/renderCount/openedAt/savedAt/lastStatus/keyIssuedAt`，绝不存密钥或 token）。桥接启动时恢复会话，重启前打开的编辑页仍可凭当前 key 保存；从未登记的 docId 仍是 `unknown document`；坏文件按空会话启动并打 WARN。
- **工具/路由契约补全**：`office_open` 返回 `key` 与 `generation`；`office_status.registered[]` 带 `key`/`generation`/`savedAt`/`lastStatus`（取代 `opens`）；`GET /docs` 保留旧字段并加 `key`/`generation`/`lastStatus`；`GET /open`、`POST /upload` 也返回 `key`；`office_forcesave` 的 key 现在真的能从 `office_open`/`office_status` 拿到。

### 修复

- **Step 2 引入 `lib/session-store.js` 后，移除插件时的自动卸载失效**：`stageCleanupRunner` 只把 `index.js` 与 `lib/office-install.js` 复制进 `.cleanup-runner`，脱离进程运行的 `--cleanup-on-remove` 在模块加载期 `ERR_MODULE_NOT_FOUND`，卸载器根本没跑（失败只写进 `plugin.log`，用户看不见）。现在改为复制 `lib/*.js` 整目录，以后新增的模块自动带上。已用探针前后复现/验证，并由新增的 `tests/selftest-runner-stage.mjs` 钉住。

### 测试

- 新增动态自检 `tests/selftest-step1.mjs`（真实 HTTP 服务，20 个用例），已加入 `selftest:all`。
- 新增动态自检 `tests/selftest-step2.mjs`（真实 HTTP 服务，14 个用例），已加入 `selftest:all`；`tests/selftest-step1.mjs` 的用例 13 与 `exp` 断言已按新语义适配。
- 新增 `tests/selftest-runner-stage.mjs`（dispose 时 stage 必须复制 `lib/` 下全部 `.js`，且副本能独立 import），已加入 `selftest:all`。
- 新增动态自检 `tests/selftest-step3.mjs`（真实 HTTP 服务，14 个用例），已加入 `selftest:all`；`scripts/selftest-boot.mjs`、`tests/selftest-step1.mjs`、`tests/selftest-step2.mjs` 已按 12 个工具与 1.1.0 版本断言适配。

## [1.0.4] — 2026-12-26

### 变更

- **README 改为指向已发布的 npm 包**：中英两份都把 `dsh plugin --profile <name> add dsh-onlyoffice` 列为推荐安装方式，附 npm 包主页链接，tarball 示例更新为 `dsh-onlyoffice-1.0.4.tgz`；删掉了「尚未发布」的说明。
- 运行时代码无改动；`package.json` 与 `index.js` 的 `PKG_VERSION` 一同步到 1.0.4，让 npm 展示修正后的 README。

---

## [1.0.3] — 2026-12-25

### 问题修复

- **第一次 UAC 从「二十多秒后」提前到「几秒内」。** 移除插件后，自动卸载原来死等固定 20 秒才复核；现在每 2 秒轮询 profile 清单（上限 120 秒），`pnpm remove` 一落盘立刻开卸。超时仍见依赖就判定为「停用」，什么都不动。
- **「已卸载」不再产生错觉。** 插件页的「完成」只代表插件本体注销成功，OnlyOffice 的卸载在其后进行、还要弹两次 UAC。后台清理进程现在发 Windows 系统通知：开始时提醒「将弹两次 UAC 提权确认」，两次提权都跑完才通知「卸载完成」（失败另有通知并指向日志）。

### 变更

- **包名改为符合 npm 规则的全小写 `dsh-onlyoffice`**（原 `dsh-OnlyOffice`）。npm 包名、Cordis 行的 `id`/`name`、客户端模块注册 id 与 `plugins.bundle.config` slot key 一并迁移；界面可见文案保持不变。
- 通知用 `NotifyIcon` 气球而不是 WinRT toast：Windows 11 上 `ToastNotificationManager.CreateToastNotifier` 对无包标识进程抛 `0x80073D54`，即使用 Windows PowerShell 5.1 的经典 AUMID 也不行。
- 新增回归自检 `scripts/selftest-1.0.3.mjs`（轮询、三条通知、气球实现）。

## [1.0.2] — 2026-12-24

### 新增

- **移除插件时连带卸载 OnlyOffice**：从插件详情页卸载会跑官方卸载器、清扫残余，最后删掉插件自己的设置目录。
- **任务卡挪到安装板块下面** —— 原先在设置页最顶部，离「安装」按钮很远。

### 自动卸载怎么判断

宿主移除插件的顺序是：先摘 `dsh.profile.bundles` → 卸载运行时贡献（`dispose`）→ 再跑 `pnpm remove`。插件等 `pnpm remove` 落盘后重新检查 `dependencies`：

| 等完之后 | `dependencies` | 动作 |
|---|---|---|
| 真卸载 | 包已不在 | 卸载 OnlyOffice + 清扫残余 |
| 停用/重载 | 包仍在清单里 | 什么都不做 —— 环境原封不动 |
| 读不到任何清单 | 判断不了 | 什么都不做 —— 宁可留着也不冒险 |

另外两道保险：只卸载**本插件装上的** OnlyOffice（`installedByPlugin`，安装流水线写入）；提权步骤跑在**脱离 DSH 的后台进程**里，卸完立刻关 DSH 也不会打断。

### 问题修复

- **清理进程根本起不来**：原先 20 秒后去 spawn 包自己的 `index.js`，那时 `pnpm remove` 已经把包删了（`ENOENT`）。现在 `dispose` 期间同步复制到 `<DSH_HOME>\dsh-onlyoffice\.cleanup-runner\`。
- **白弹一次 UAC**：清扫前先探测残余目录，没有就跳过提权调用。

### 测试

- 新增回归自检 `scripts/selftest-1.0.2.mjs`（任务卡位置、移除判定表、运行器复制）。

## [1.0.1] — 2026-12-24

### 问题修复

- 设置页标题改为 **OnlyOffice 文档服务** / **OnlyOffice Document Service**（导航标签、locale 元数据、显示名与各处引用同步）。
- **「浏览…」** 选中的目录立即回填输入框；「保存位置」也回显服务端规范化后的值。
- 安装说明改为**两次 UAC 提权确认**（安装器一次，合并 `local.json` 并重启服务再一次），与真实流程一致。
- **右侧栏编辑器能显示了**：编辑视图根容器漏了 `height:100%`，flex 的 iframe 容器高度塌成 0。已恢复原版 `docRoot` / `fill` / `iframe` 样式。
- **卸载后「清扫残余」仍可见**：status 持久带 `cleanupOffered` 标志并探测残留目录。

### 测试

- 新增回归自检 `scripts/selftest-fixes.mjs`。

## [1.0.0] — 2026-12-24

### 新增

- 首个独立版本，从 [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) 自带的 OnlyOffice 能力桥接中拆分而来。
- 六个 AI 工具：`office_status`、`office_open`、`office_convert`、`office_read_text`、`office_forcesave`、`office_generate`。
- 本地文档服务 `127.0.0.1:3310`（被占用顺延到 3319），以及右侧栏「文档（OnlyOffice）」页和「用 OnlyOffice 编辑」预览操作。
- 设置页 **OnlyOffice 文档服务**：状态、安装位置选择、一键安装 / 卸载 / 清扫、任务日志、安装包缓存。
- 安装流水线：下载（约 874 MB，可续传）→ 大小 + SHA-256 + Authenticode 校验 → 静默提权安装 → 合并 `local.json`（JWT + 私网 IP 放行）→ 服务重启 → 健康检查。支持自定义安装目录；安装包缓存在 `<npm cache>\dsh-office\`。
- MIT 许可。
