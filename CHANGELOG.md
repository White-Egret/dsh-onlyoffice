# Changelog

All notable changes to `dsh-onlyoffice` (formerly `dsh-OnlyOffice`) are recorded here. Versions follow [Semantic Versioning](https://semver.org/).

中文版本见下半部分。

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
