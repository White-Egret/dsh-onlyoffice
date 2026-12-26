# dsh-OnlyOffice

把 DSH-Desktop 自带的 OnlyOffice 能力桥接做成独立 DSH 插件：6 个 `office_*` AI 工具 + 本地文档服务 + 右侧栏「文档」页 + 一键安装/卸载 OnlyOffice Document Server。不依赖 DSH-Desktop。

English version: [README.en.md](./README.en.md)

更新记录：[CHANGELOG.md](./CHANGELOG.md)

> **溯源**：本插件原为 [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) 自带的 OnlyOffice 能力桥接（`src-tauri/resources/office-bridge-bundle` 的 Host/Client 半身 + `src-tauri/src/office.rs` 的安装/卸载/探测后端），现独立打包：桌面端「安装/卸载」弹窗里 OnlyOffice 块承担的安装器职责（Document Server 探测 / 安装 / 卸载 / 清扫 / local.json 合并 / 安装包缓存）已搬进插件本体。桥接 Host/Client 与安装流程逐条改写自上游，特此致谢。

## 功能

六个工具：`office_status`、`office_open`、`office_convert`、`office_read_text`、`office_forcesave`、`office_generate`。

- **office_status** — Document Server 是否可达、端口、文档目录、已打开文档数；
- **office_open** — 用 OnlyOffice 打开本地 Office 文档（docx/xlsx/pptx 等），返回可浏览器打开的编辑链接；保存时内容自动写回原文件；
- **office_convert** — 25+ 种格式互转（docx/xlsx/pptx → pdf/txt/csv/odt…）；
- **office_read_text** — 转成纯文本读回（正文超过 2 万字符落盘，只回路径 + 预览）；
- **office_forcesave** — 对正在 OnlyOffice 打开的文档强制保存（forcesave）；
- **office_generate** — 用 OnlyOffice 文档生成器无头生成 docx/xlsx/pptx。

另有一个**本地文档服务**（127.0.0.1:3310，端口可配）：`/file/<token>` 给 Document Server 回源取文件、`/editor/<token>` 编辑器宿主页、`/callback/<docId>` 保存回调、`/docs`、`/upload`、`/status`、`/browse`。右侧栏「文档（OnlyOffice）」页 + 文件预览工具栏的「用 OnlyOffice 编辑」按钮也随插件注册（Client 半身）。

## 安装

```sh
dsh plugin --profile <name> add <目录|tarball|包名>
```

### 从 npm 安装（推荐）

```sh
dsh plugin --profile <name> add dsh-onlyoffice
```

包主页：<https://www.npmjs.com/package/dsh-onlyoffice>

### 从 GitHub 安装

```sh
# 钉到某个 commit（推荐：可复现）
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice#<commit>

# 或装分支最新版
dsh plugin --profile <name> add github:White-Egret/dsh-OnlyOffice
```

### 从 tarball 安装

```sh
dsh plugin --profile <name> add ./dsh-onlyoffice-1.0.4.tgz
```

### 从本地目录安装（开发用）

```sh
dsh plugin --profile <name> add D:\path\to\dsh-OnlyOffice
```

## 首次使用：装 OnlyOffice Document Server

装好插件后，打开 **设置 →「OnlyOffice 文档服务」** 页面：

1. （可选）在「安装位置」里填自定义目录（留空 = 官方默认 `C:\Program Files\ONLYOFFICE\DocumentServer`，可改到 D 盘等目录；也可点「浏览…」用系统文件夹对话框选）。非法值（系统目录 / Program Files 根目录 / 盘根 / UNC）会被拒绝保存。
2. 点 **「安装 OnlyOffice（Document Server + AI 桥接）」**：自动下载官方 `onlyoffice-documentserver.exe`（约 874 MB）→ 大小 + SHA-256 + Authenticode 三道校验 → 提权静默安装（弹一次 UAC）→ 合并 `local.json`（JWT 密钥 + 私网 IP 放行）并重启服务（会再弹一次 UAC）→ 健康检查 → 写好本插件设置（jwtSecret / docserverUrl / docPort / workspaceDir）→ 6 个 `office_*` 工具可用。
3. 任务全程在「任务」卡逐行可见（下载 / 校验 / 安装 / 配置）。

**安装包缓存**：通过校验的安装包存到 **npm 缓存目录下的 `dsh-office\`**（与 `dsh-python-office-tools` 的 `dsh-python\` 同处一家），下次安装直接复用、不再下载（命中判据 = 文件大小 + SHA-256）。要改位置在配置填 `installerCacheDir`。

> 安装是整机级别的（4 个 Windows 服务），过程中会弹两次 UAC 提权确认：开始安装时一次，快完成时合并 `local.json` 配置并重启服务再一次。**你的文档不受影响**。

**没装 OnlyOffice 也能用插件**：没配 jwtSecret 时插件安静地不注册工具 —— 不阻塞 DSH 启动。

## 如何卸载

- **卸载 OnlyOffice**：设置页点 **「卸载 OnlyOffice…」** —— 跑官方卸载器（静默，UAC 一次）+ 清本插件的配置。官方卸载器会留 ~33 MB 静态资源 + `%ProgramData%\ONLYOFFICE` 运行数据，再点 **「清扫残余」** 清掉。
- **移除插件（连带卸载 OnlyOffice）**：直接点插件详情页右上角红色「卸载」按钮即可。插件被移出 profile 后会自动跑官方卸载器 + 清扫残余，然后再删掉自己的设置目录（`<DSH_HOME>\dsh-onlyoffice`）。
  - ⚠ **插件页的「已卸载」只代表插件本体注销完成** —— OnlyOffice 本体的卸载在其后的后台进程里进行，会弹**两次 UAC 提权确认**（卸载器一次、清扫一次）。插件会发系统通知：开始时提醒「将弹两次 UAC」，**两次提权都跑完才通知「卸载完成」** —— 以那条通知为准，别把插件页的状态当成 OnlyOffice 已卸载。
  - 判定依据是真实的 profile 清单：宿主移除顺序是「先摘 `dsh.profile.bundles` → 卸载运行时 → 再 `pnpm remove`」，本插件**每 2 秒轮询 `dependencies`**（上限 120 秒），pnpm 一落盘立刻开卸（第一次 UAC 通常在移除后几秒内出现）；超时仍见依赖 = 停用/重载，**一个字节都不动** —— 停用插件不会误删 OnlyOffice。
  - **只卸载本插件装上的**：安装流水线成功时会记 `installedByPlugin`；没有这个标记（你自己装的、或桌面端装的 OnlyOffice）时插件只删自己的设置目录，不碰 OnlyOffice。
  - 提权步骤（卸载器 + 清扫，各一次 UAC）在一个**脱离 DSH 的后台进程**里跑，所以卸完插件立刻关 DSH 也不会打断它；结果写在 `<DSH_HOME>\dsh-onlyoffice\plugin.log`（卸载成功时该目录连同日志一起删除，系统通知是最后的凭据）。
  - 想保留已装的 OnlyOffice 只删插件？用 `dsh plugin` **停用**而不是移除即可；或移除后 120 秒内重新装回（轮询还没超时，判定会回到「仍在安装」）。

## 在哪里设置

**设置页 →「OnlyOffice 文档服务」**（首层页面，排在所有内置设置页之后）。所有操作都在这里：状态、安装位置、安装 / 卸载 / 清扫、任务进度。
插件详情页（左栏 **Plugins → 本插件**）保留一行摘要并指向设置页。

## 配置（cordis.patch.yml 行配置）

| 字段 | 默认 | 说明 |
|---|---|---|
| `docserverUrl` | 空 = 从 `docserverPort` 拼 `http://127.0.0.1:8080` | Document Server 地址 |
| `jwtSecret` | 空 = 读设置文件（安装时写入）→ 再读 Document Server 的 `local.json` | JWT 密钥 |
| `docPort` | `3310` | 本地文档服务端口（被占用会顺延 3310..3319） |
| `workspaceDir` | `%USERPROFILE%\Documents\DSH-Office` | 文档落盘目录 |
| `docserverPort` | `8080` | Document Server 端口 |
| `installerCacheDir` | 空 = npm 缓存根下 `dsh-office\` | OnlyOffice 安装包缓存目录 |
| `settingsDir` | `<DSH_HOME>\dsh-onlyoffice` | 插件自管设置目录（plugin-settings.json / plugin.log） |
| `failOnStartupError` | `false` | 启动失败不影响 DSH |

## 与 DSH-Desktop 桥接插件的关系

与桌面端自带的 `@local/dsh-desktop-office-bridge` 注册**同名 6 个工具**，不可共存；迁移请先停用/移除旧桥接。

已知限制：面向 Web GUI（`webServer` 注入，headless profile 不加载）；下载 874 MB 的安装器需要网络（可用 `installerCacheDir` 复用缓存；也可到 [官方安装页](https://helpcenter.onlyoffice.com/docs/installation/docs-community-install-windows.aspx) 手动下载）。

## 许可

MIT（与上游 [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) 一致，详见 [LICENSE](./LICENSE)）。
