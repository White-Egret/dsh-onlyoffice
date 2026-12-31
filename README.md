# dsh-OnlyOffice

把 DSH-Desktop 自带的 OnlyOffice 能力桥接做成独立 DSH 插件：15 个 `office_*` AI 工具（6 个状态/编辑/转换工具 + 6 个离线的版本快照与软锁工具 + 3 个离线的 Word/PPT 结构工具）+ 本地文档服务 + 右侧栏「文档」页 + 一键安装/卸载 OnlyOffice Document Server。不依赖 DSH-Desktop。

English version: [README.en.md](./README.en.md)

更新记录：[CHANGELOG.md](./CHANGELOG.md)

> **DSH 兼容性**：1.2.3 起 `engines.dsh` 为 `>=0.2.0`（不设上限），后续 DSH 版本不再被清单拒绝；升级 DSH 后请自行重跑 `npm run selftest:all`。

> **溯源**：本插件原为 [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) 自带的 OnlyOffice 能力桥接（`src-tauri/resources/office-bridge-bundle` 的 Host/Client 半身 + `src-tauri/src/office.rs` 的安装/卸载/探测后端），现独立打包：桌面端「安装/卸载」弹窗里 OnlyOffice 块承担的安装器职责（Document Server 探测 / 安装 / 卸载 / 清扫 / local.json 合并 / 安装包缓存）已搬进插件本体。桥接 Host/Client 与安装流程逐条改写自上游，特此致谢。

## 功能

十五个工具。在线编辑 / 转换（需要 Document Server 在线）：`office_open`、`office_convert`、`office_read_text`、`office_forcesave`、`office_generate`；`office_status` 在 DS 不在线时也能调用（只返回 `ok:false` / `docserverHealthy:false` 等状态）；版本快照与软锁（离线，v1.1.0 新增）：`office_snapshot`、`office_snapshot_list`、`office_restore_snapshot`、`office_lock`、`office_unlock`、`office_lock_status`；Word/PPT 结构工具（离线，v1.2.0 新增，不需要 Document Server）：`office_set_header_footer`、`office_merge_docs`、`office_split_doc`。

- **office_status** — Document Server 是否可达、端口、文档目录、已登记文档数，以及每个文档的当前会话 `key`、`generation`、`savedAt`、`lastStatus`（另有 `lastCallback` 看最近一次回调）；
- **office_open** — 用 OnlyOffice 打开本地 Office 文档（docx/xlsx/pptx 等），返回可浏览器打开的编辑链接与本次会话的 `key`（用于 `office_forcesave`；重新打开会换新 key）；保存时内容自动写回原文件；
- **office_convert** — 25+ 种格式互转（docx/xlsx/pptx → pdf/txt/csv/odt…）；
- **office_read_text** — 转成纯文本读回（正文超过 2 万字符落盘，只回路径 + 预览）；
- **office_forcesave** — 对正在 OnlyOffice 打开的文档强制保存（forcesave）；`key` 取自最近一次 `office_open` / `office_status` 的返回；
- **office_generate** — 用 OnlyOffice 文档生成器无头生成 docx/xlsx/pptx。
- **office_snapshot** — 给一份本地文件打一个不可变版本快照（可带 `label`），返回 `snapId`；纯本地文件操作，离线可用；
- **office_snapshot_list** — 列出某文档全部快照（按创建顺序：最旧→最新），含 `snapId` / `label` / `createTime` / `size` / `auto`；
- **office_restore_snapshot** — 回滚到指定 `snapId`：先把当前版本自动备份成一份新快照（`backupSnapId`），再原子替换原文件；有编辑会话时轮换会话 key（旧编辑页失效）；受软锁保护；
- **office_lock** — 加应用层软锁（`lockedBy` 默认 `'agent'`，可带 `note`）；
- **office_unlock** — 解锁；传 `lockedBy` 时只有持有者能解，**不传 `lockedBy` 是无条件解锁**；
- **office_lock_status** — 查当前锁持有人、时间、说明；
- **office_set_header_footer** — 给 `.docx` 设置页眉、页脚与自动页码（可设首页不同），默认原地修改（先自动快照备份、受软锁保护、有会话则轮换 key）或传 `output` 另存新文件，纯本地离线可用；
- **office_merge_docs** — 把多份 `.docx` 或多份 `.pptx`（按 `paths` 顺序，不可混格式）合并成一份新文件，不改源文件、不覆盖已有文件，离线可用；
- **office_split_doc** — 把 `.docx` 按分节拆成多份（单节自动按内容均分 2 份兜底）或把 `.pptx` 按页拆成多个单页文件，不改源文件，离线可用。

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
dsh plugin --profile <name> add ./dsh-onlyoffice-1.2.3.tgz
```

### 从本地目录安装（开发用）

```sh
dsh plugin --profile <name> add D:\path\to\dsh-OnlyOffice
```

## 首次使用：装 OnlyOffice Document Server

装好插件后，打开 **设置 →「OnlyOffice 文档服务」** 页面：

1. （可选）在「安装位置」里填自定义目录（留空 = 官方默认 `C:\Program Files\ONLYOFFICE\DocumentServer`，可改到 D 盘等目录；也可点「浏览…」用系统文件夹对话框选）。非法值（系统目录 / Program Files 根目录 / 盘根 / UNC）会被拒绝保存。
2. 点 **「安装 OnlyOffice（Document Server + AI 桥接）」**：自动下载官方 `onlyoffice-documentserver.exe`（约 874 MB）→ 大小 + SHA-256 + Authenticode 三道校验 → 提权静默安装（弹一次 UAC）→ 合并 `local.json`（JWT 密钥 + 私网 IP 放行）并重启服务（会再弹一次 UAC）→ 健康检查 → 写好本插件设置（jwtSecret / docserverUrl / docPort / workspaceDir）→ 15 个 `office_*` 工具可用（其中快照/软锁/页眉页脚/合并/拆分工具在 DS 之后离线时也能用，注册工具本身需要已配置 jwtSecret）。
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
| `callbackAuth` | `jwt` | 保存回调验签：`jwt` 必须带与 `jwtSecret` 一致的 HS256 JWT（默认，推荐）；`off` 不验签（仅当自建 DS 关闭 JWT 时兜底，有被伪造回写的风险） |
| `maxAutoSnapshots` | `20` | 每个文档保留的自动快照份数（保存回调前自动备份、回滚前备份、页眉页脚原地修改前备份都算 `auto`，超出按最旧淘汰）；`0` = 关闭「保存回调前自动快照」（回滚前与页眉页脚原地修改前的安全备份仍会创建并保留）；手工快照永不淘汰 |

### 回调与来源安全

- **保存回调强制验签**（`callbackAuth: jwt`，默认）：`/callback/<docId>` 必须带与 `jwtSecret` 一致的 HS256 JWT（`Authorization: Bearer <token>`、裸 `Authorization` 或 body `token`）才允许写盘；验签失败回 403，不写任何文件。密钥不一致（`local.json` 的 secret 与插件 `jwtSecret` 不匹配）时回调被拒 403 并写入 `plugin.log`，`office_status` 的 `lastCallback` 与 `GET /status` 可看最近一次回调状态（`<settingsDir>\last-callback.json` 持久化，重启后仍在）。写回走「同目录临时文件 → rename 原子替换」，失败回 `{error:1}`，原文件不动。
- **文档服务来源校验**：`/open`、`/browse`、`/upload` 只接受本机来源 —— 本机任意端口的 DSH 页面（`http://127.0.0.1:<端口>` / `http://localhost:<端口>`）、DSH 桌面端主界面精确源 `dsh-app://app`（即使被浏览器标为 `Sec-Fetch-Site: cross-site`）以及不带来源头的服务器/脚本调用放行；非本机 `Origin`/`Referer` 或 `Sec-Fetch-Site: cross-site` 回 403。只读的 `/docs`、`/status` 不拒绝任何来源（但只对上述本机 Origin 与 `dsh-app://app` 回 CORS 放行头，且受信预检回 `Access-Control-Allow-Private-Network: true`）。
- **JWT 过期校验**：`verifyJwt` 对带数值 `exp` 的 token 检查过期，允许 60 s 时钟容差（与 Document Server outbox 的 `clockTolerance` 对齐）；不带 `exp` 或 `exp` 非数值的照旧通过。

### 编辑会话 key 与持久化

- **每次打开 / 再次渲染换一代随机 key**：`office_open`、`GET /open`、`POST /browse`、`POST /upload` 各生成一个新的 32 位小写十六进制随机 `document.key`（`crypto.randomBytes(16)`），浏览器首次 `GET /editor/<token>` 沿用这一代；同一个编辑链接被再次渲染（刷新/重开）就换下一代，旧 key 立即失效（之后带旧 key 的回调判 `stale key`，不写盘不下载）。
- **保存不换 key**：一次编辑会话里的自动保存 / `office_forcesave` 都使用同一个 key，连续多次保存都能通过校验；`generation` 只在换 key 时递增。
- **会话持久化**：会话表原子写盘到 `<DSH_HOME>\dsh-onlyoffice\doc-sessions.json`（`version:1`，只含 `id/path/name/key/generation/renderCount/openedAt/savedAt/lastStatus/keyIssuedAt`，不含密钥或 token）。桥接重启后恢复会话，旧编辑页仍可凭当前 key 保存写盘；重启后再次渲染同一编辑链接同样换新 key。从未登记的 docId 才记 `unknown document`。

### 版本快照与软锁（离线，v1.1.0 新增）

- **存储位置**：都在 `<settingsDir>`（默认 `<DSH_HOME>\dsh-onlyoffice\`）下 —— `snapshots\<docId>\index.json`（索引）+ `snapshots\<docId>\<snapId>.<ext>`（不可变副本）、`locks.json`（软锁）。`docId` 与编辑会话一致 = `sha256(绝对路径)` 前 16 位；条目只含白名单字段，不含密钥或 token。
- **快照**：`office_snapshot` 手工创建（`auto:false`，永不自动淘汰）；`snapId` = 本地时间 `YYYYMMDDHHmmssSSS` + 三位序号 + 3 字节随机 hex，索引另带显式自增 `order`，列表按 `order` 升序（最旧→最新），同毫秒连续创建也稳定。副本只读不改。
- **自动快照**：保存回调（status 2/6）把新内容下载到临时文件之后、覆盖原文件之前，自动给「当前旧版本」打一份 `auto:true` 快照（label「保存回调前自动备份（status=…）」）；保存回调的自动快照失败只 warn、**不阻断保存**。每个文档只保留最近 `maxAutoSnapshots` 份 `auto` 快照（默认 20），超出按 `order` 淘汰并删副本文件；手工快照不淘汰。`office_set_header_footer` 原地修改前也会先打一份 `auto:true` 备份（安全备份不受 `maxAutoSnapshots:0` 关闭影响）。
- **回滚**：`office_restore_snapshot` 先把当前版本自动备份成一份新快照（`backupSnapId`，`auto:true`），再复制到同目录临时文件并 `rename` 原子替换原文件；`snapId` 不存在/非法直接报错，不产生备份、不动原文件。若该文档有本桥接的编辑会话，回滚成功后轮换会话 key（`reopened:true`、`newKey`、`generation+1`），旧编辑页失效需重新 `office_open`；没有会话则 `reopened:false`、不动 `doc-sessions.json`。
- **软锁边界**：软锁只拦**我们自己的写原文件操作**（`office_restore_snapshot`，以及 `office_set_header_footer` 的**原地修改模式**）——被他人锁住时抛错且不写盘；调用方自报的 `lockedBy` 与当前持有人一致才放行；解锁后放行。`office_set_header_footer` 传 `output` 另存新文件不改原文件，不受锁限制；`office_snapshot` 只读原文件、不受锁影响。**软锁拦不住人在 OnlyOffice 编辑器里改并保存**：保存回调永远写盘（不拒收），被锁时只在 `lastCallback.lockNotice` 里提示「文档被 <lockedBy> 软锁（note）——此次保存仍已写盘」。`office_unlock` 不传 `lockedBy` 是无条件解锁；传了不匹配的 `lockedBy` 会报错。软锁是建议性协作锁，不是安全边界（持有者名由调用方自报）。
- **office_status** 额外带 `locksCount`（当前 `locks.json` 里的锁数量）。

## 文档结构工具（离线，v1.2.0 新增）

三个工具直接改写 OOXML 包里的 XML 部件，**不需要 Document Server 运行**（只要插件配置了 `jwtSecret` 让桥接注册工具即可），单文件上限 **128 MB**，失败抛可读中文错误且不产生半成品输出。它们随包内置了精简的 `jszip` 依赖（`lib/vendor/`），不依赖 profile 的 `node_modules`。

| 工具 | 参数 | 说明 |
|---|---|---|
| `office_set_header_footer` | `path*`（.docx）、`header?`、`footer?`、`pageNumber?`、`differentFirstPage?`、`output?`、`lockedBy?` | 给文档每个分节（含自闭合 `<w:sectPr/>`）写页眉/页脚引用；替换 `default` 引用，保留 `even` 设计；页脚支持固定文字 + 自动页码（`PAGE` 域，居中「第 1 页」）。`differentFirstPage:true` 写 `titlePg` 与空白首页页眉页脚引用；`false` 移除 `titlePg`；不传不动首页设置 |
| `office_merge_docs` | `paths*`（≥2，全 `.docx` 或全 `.pptx`）、`output?` | 按 `paths` 顺序合并为新文件（默认 `<第一份名>-merged.docx` / `.pptx`，重名顺延 `-1`）；显式 `output` 若已存在则报错拒绝覆盖 |
| `office_split_doc` | `path*`（`.docx`/`.pptx`）、`mode?`（`auto`/`section`/`slide`）、`outputDir?` | docx 输出 `<原名>-part-01.docx`…，pptx 输出 `<原名>-slide-01.pptx`…；默认目录 `<原名>-parts`（重名顺延 `-parts-1`），显式 `outputDir` 也不覆盖同名文件 |

- **安全与并发保护**：`office_set_header_footer` 默认原地修改时，先打 `auto:true` 自动备份（返回 `backupPath` / `backupSnapId`）再原子替换原文件，受软锁保护，若该文档有本桥接的编辑会话则轮换会话 key（返回 `reopened:true, newKey`，旧编辑页需重新打开）；传 `output` 时原文件不动、不打快照、不查软锁。合并与拆分永不修改源文件。
- **使用示例**：
  - 「给 `D:\docs\报告.docx` 每页加页眉『XX 公司』和页码，首页不要页眉页脚」→ `office_set_header_footer({ path, header: 'XX 公司', pageNumber: true, differentFirstPage: true })`
  - 「把这三份 Word 按顺序合并成一份」→ `office_merge_docs({ paths: ['D:\\docs\\一.docx', 'D:\\docs\\二.docx', 'D:\\docs\\三.docx'] })`
  - 「把这份 PPT 按页拆成单独文件」→ `office_split_doc({ path: 'D:\\docs\\汇报.pptx' })`
- **已知限制**：
  - docx 合并：段落内的分节属性保留、源分节引用的页眉页脚部件会一并复制并重映射引用；**脚注/尾注与批注引用标记会移除不搬运**；`numbering.xml` 编号定义不跨文档合并（来源文档的列表编号可能丢失或沿用基底编号）；图表、SmartArt、OLE 等复杂对象按关系闭包尽力复制，不保证嵌入对象跨文档完整可用。
  - pptx 合并：按源演示文稿 `p:sldIdLst` 页序追加，母版/版式/主题闭包复制并注册母版；**不合并分节（`p14:sectionLst`）、演讲者备注不搬运**；源页面尺寸与首个文档不同时沿用首个文档尺寸。
  - 拆分：只有一个分节的 docx 走 `mode:'section-fallback'` 按正文内容均分两份（不足 2 个顶层元素时报错）；单页 pptx 保留母版/版式/主题与**本页备注**（所以单页文件体积不小），但指向其它页的跨页超链接在单页文件里会失效，原演示文稿的分节列表与自定义放映列表会被清理。

## 与 DSH-Desktop 桥接插件的关系

与桌面端自带的 `@local/dsh-desktop-office-bridge` 在**旧的 6 个编辑/转换工具上同名**，不可共存；迁移请先停用/移除旧桥接。本插件共 15 个 `office_*` 工具：除 6 个原有工具外，另有 6 个 v1.1.0 新增的离线版本快照 / 软锁工具和 3 个 v1.2.0 新增的离线结构工具（`office_set_header_footer`、`office_merge_docs`、`office_split_doc`）。

已知限制：面向 Web GUI（`webServer` 注入，headless profile 不加载）；下载 874 MB 的安装器需要网络（可用 `installerCacheDir` 复用缓存；也可到 [官方安装页](https://helpcenter.onlyoffice.com/docs/installation/docs-community-install-windows.aspx) 手动下载）。

回调排障：看 `office_status` 的 `lastCallback`（`error` 为 `stale key` = 回调带的 key 已不是当前会话的 key；`unknown document` = 该 docId 从未登记，或会话文件丢失/损坏后按空会话启动）与 `<settingsDir>\plugin.log`。**同一文件在多个标签页同时编辑只保留最后一个会话**：后打开/后渲染的顶掉先前的 key，先开页面的保存会被判 `stale key` 而不写盘（单会话模型，不另做多会话）。`callbackAuth: off` 只应在自建 DS 关闭 JWT 时使用，此时任何能访问本机端口的进程都能伪造保存回调。

## 致谢与第三方许可

- 本版本 OOXML 页眉页脚、合并/拆分与 vendor 依赖解析的部分实现参考并移植自 [lianghui-cmd/dsh-onlyoffice-bridge](https://github.com/lianghui-cmd/dsh-onlyoffice-bridge)（MIT License，Copyright (c) 2026 lianghui-cmd），移植处已做修正并保留版权归属。
- `lib/vendor/` 内置 `jszip@3.10.2`（双许可 `MIT OR GPL-3.0-or-later`，本插件按 **MIT** 许可选项分发）及其 12 个传递依赖包（MIT / ISC / Zlib 许可）。各包完整许可证文本见 [THIRD-PARTY-NOTICES.md](./THIRD-PARTY-NOTICES.md) 与 `lib/vendor/<包>/LICENSE*`。

## 许可

MIT（与上游 [White-Egret/DSH-Desktop](https://github.com/White-Egret/DSH-Desktop) 一致，详见 [LICENSE](./LICENSE)）。
