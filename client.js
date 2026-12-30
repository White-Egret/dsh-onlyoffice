// dsh-OnlyOffice —— Client 插件（Web UI）
//
// 两半：
//   ① 设置页首层页面（settings.section）：状态 / 安装位置 / 安装 / 卸载 / 清扫 / 任务进度。
//      原 DSH-Desktop「安装/卸载」弹窗的 OnlyOffice 块，现在搬进 Settings →「OnlyOffice 文档」。
//   ② 右侧栏「文档（OnlyOffice）」页 + 文件预览工具栏的「用 OnlyOffice 编辑」按钮
//      （原样取自 DSH-Desktop 的 office-bridge-bundle/client.js）。
//
// 数据来源是宿主的 same-origin 路由（index.js 注册）：
//   GET  /dsh-onlyoffice/status
//   GET  /dsh-onlyoffice/job
//   POST /dsh-onlyoffice/install | /uninstall | /cleanup | /install-dir | /pick-dir
//
// 模块格式：window.__ModuleLoader__.load（与 dst-python-office-tools 一致）；
// React 来自浏览器模块表，零第三方依赖。
//
// 注意：Client 半身拿不到 Host 的 config，文档服务的发现靠浏览器侧探端口
// （http://127.0.0.1:3310..3319/status，见 discoverBase）—— 原办公室桥接的做法。

window.__ModuleLoader__.load({
  id: 'dsh-onlyoffice',
  factory(require) {
    const React = require('react')
    const h = React.createElement

    const BASE = '/dsh-onlyoffice'
    const PKG_ID = 'dsh-onlyoffice'
    const KIND = 'office-docs'
    // 与 Host 半身的 DOC_TYPES 保持一致（含 pdf —— Document Server 10.x 有 pdfeditor）
    const OFFICE_EXTS = ['docx', 'doc', 'odt', 'rtf', 'txt', 'epub', 'xlsx', 'xls', 'ods', 'csv', 'pptx', 'ppt', 'odp', 'pdf']

    const NS = 'dshOnlyOffice'
    const DICT = {
      zh: {
        'nav.label': 'OnlyOffice 文档服务',
        'page.loading': '加载中…',
        'page.statusFailed': '状态获取失败：{msg}（宿主路由不可达？）',
        'page.refresh': '刷新',
        'page.refreshTitle': '重新探测 OnlyOffice 状态',
        'page.office': 'OnlyOffice 文档服务',
        'page.installed': '已安装 {version}',
        'page.notInstalled': '未安装',
        'page.services': '服务',
        'page.servicesOk': '{n}/{total} 运行中',
        'page.healthOk': '健康检查通过',
        'page.healthFail': '健康检查未通过',
        'page.docserverPort': 'Document Server 端口',
        'page.installDir': '安装位置',
        'page.installDirPlaceholder': '留空 = 官方默认 C:\\Program Files\\ONLYOFFICE\\DocumentServer',
        'page.saveDir': '保存位置',
        'page.saving': '保存中…',
        'page.browse': '浏览…',
        'page.browsing': '打开选择器…',
        'page.install': '安装 OnlyOffice（Document Server + AI 桥接）',
        'page.installing': '安装中…（看下方任务卡）',
        'page.seeTaskCard': '下载 → 校验 → 安装 → 配置，逐行进度见「任务」卡',
        'page.uninstall': '卸载 OnlyOffice…',
        'page.uninstalling': '卸载中…',
        'page.cleanup': '清扫残余',
        'page.cleaning': '清扫中…',
        'page.packagesHtml': '将下载并静默安装 OnlyOffice Docs 社区版（AGPLv3，约 874 MB，仅监听本机 127.0.0.1:8080，不对外网开放；哈希与数字签名校验不通过会直接中止），随后部署「AI 文档桥接」插件（转换 / 读取 / 生成 / 强制保存 / 打开编辑 + 离线版本快照 / 回滚 / 软锁 + 离线页眉页脚 / 合并 / 拆分，共十五个工具）。安装是整机级别的，过程中会弹两次 UAC 提权确认：开始安装时一次，快完成时合并 local.json 配置并重启服务一次。卸载不会删除你的任何文档。',
        'page.task': '任务',
        'page.taskState': '状态',
        'page.taskRunning': '进行中…',
        'page.taskDone': '完成',
        'page.taskFailed': '失败（exit {code}）',
        'page.taskNoOutput': '（暂无输出）',
        'page.taskInstall': '安装 OnlyOffice',
        'page.taskUninstall': '卸载 OnlyOffice',
        'page.taskCleanup': '清扫残余',
        'page.bridge': 'AI 文档桥接',
        'page.bridgeActive': '运行中（已注册 {n} 个工具）',
        'page.bridgeInactive': '未启动（需要先安装 OnlyOffice 或填写 jwtSecret）',
        'page.bridgeUrl': '文档服务地址',
        'page.workspaceDir': '文档目录',
        'page.docsCount': '已登记文档',
        'page.bridgeLastError': '最近一次启动失败：{msg}',
        'page.installerCache': '安装包缓存',
        'page.cacheHit': '已有安装包（{size} MB）—— 下次安装直接复用，不再下载',
        'page.cacheEmpty': '暂无缓存（首次安装会下载官方安装包，校验通过后存到这里）',
        'page.uninstallHint': '卸载会运行 OnlyOffice 官方卸载器（静默，会弹一次 UAC）并摘除 AI 文档桥接插件。官方卸载器会残留约 33 MB 静态资源与 %ProgramData%\\ONLYOFFICE 运行数据 —— 可用「清扫残余」清掉；也可以直接点插件详情页的红色「卸载」，插件消失时会自动跑完卸载器 + 清扫残余。',
        'page.uninstallKeeps': '你的任何文档、DSH 家目录、DSH 插件数据都不会被删除。',
        'page.summary': 'OnlyOffice 文档桥接：15 个 office_* 工具（含版本快照、软锁与离线页眉页脚 / 合并 / 拆分）/ 右侧栏「文档」页 / 一键安装 Document Server',
        'page.pluginPageHint': '完整的安装、卸载与状态在 设置 →「OnlyOffice 文档服务」里。',
        'page.jobStartFailed': '任务启动失败',
        'page.doc': '文档（OnlyOffice）',
        'page.guideTitle': '文档（OnlyOffice）',
        'page.guideDesc': '打开、上传并编辑 docx / xlsx / pptx / pdf',
        'page.openLocal': '打开本地文档…',
        'page.refreshDocs': '刷新',
        'page.docsDir': '目录：{dir}',
        'page.refreshedAt': '已刷新 {time}',
        'page.docsEmpty': '文档目录里还没有文件。点上面「打开本地文档」上传一份，或让 AI 用 office_open 打开工作区里的文档。',
        'page.docsNone': '加载中…',
        'page.edit': '编辑',
        'page.browser': '浏览器',
        'page.backToList': '← 文档列表',
        'page.openInBrowser': '在浏览器打开',
        'page.connecting': '正在连接 OnlyOffice 文档服务…',
        'page.notRunning': 'OnlyOffice 文档服务未运行。',
        'page.notRunningHint': '请在 设置 →「OnlyOffice 文档服务」里确认 OnlyOffice 已安装且服务在运行。',
        'page.retry': '重试',
        'page.editorFail': '编辑器报错：{detail}',
        'page.editWithOffice': '用 OnlyOffice 编辑',
        'page.opening': '打开中…',
        'page.uploadFail': '上传失败',
        'page.openFail': '打开失败',
        'page.browserFail': '没能拉起浏览器：{msg}',
      },
      en: {
        'nav.label': 'OnlyOffice Document Service',
        'page.loading': 'Loading…',
        'page.statusFailed': 'Could not read the status: {msg} (is the host route reachable?)',
        'page.refresh': 'Refresh',
        'page.refreshTitle': 'Re-probe the OnlyOffice status',
        'page.office': 'OnlyOffice Document Server',
        'page.installed': 'installed {version}',
        'page.notInstalled': 'not installed',
        'page.services': 'Services',
        'page.servicesOk': '{n}/{total} running',
        'page.healthOk': 'health check passed',
        'page.healthFail': 'health check failed',
        'page.docserverPort': 'Document Server port',
        'page.installDir': 'Install location',
        'page.installDirPlaceholder': 'Empty = official default C:\\Program Files\\ONLYOFFICE\\DocumentServer',
        'page.saveDir': 'Save location',
        'page.saving': 'Saving…',
        'page.browse': 'Browse…',
        'page.browsing': 'Opening…',
        'page.install': 'Install OnlyOffice (Document Server + AI bridge)',
        'page.installing': 'Installing… (watch the task card below)',
        'page.seeTaskCard': 'Download → verify → install → config, step by step in the "Task" card',
        'page.uninstall': 'Uninstall OnlyOffice…',
        'page.uninstalling': 'Uninstalling…',
        'page.cleanup': 'Clean leftovers',
        'page.cleaning': 'Cleaning…',
        'page.packagesHtml': 'Downloads and silently installs OnlyOffice Docs community edition (AGPLv3, ~874 MB, listening on 127.0.0.1:8080 only — never exposed to the network; the download is aborted unless its hash and Authenticode signature verify), then deploys the “AI document bridge” plugin (fifteen tools: convert / read / generate / force-save / open-in-editor plus offline snapshot / restore / lock tools and offline header-footer / merge / split tools). This is a machine-level install and will show two UAC prompts: one when the install starts, and one near the end when local.json is merged and the service restarted. Uninstalling never touches your documents.',
        'page.task': 'Task',
        'page.taskState': 'State',
        'page.taskRunning': 'running…',
        'page.taskDone': 'done',
        'page.taskFailed': 'failed (exit {code})',
        'page.taskNoOutput': '(no output yet)',
        'page.taskInstall': 'Install OnlyOffice',
        'page.taskUninstall': 'Uninstall OnlyOffice',
        'page.taskCleanup': 'Clean leftovers',
        'page.bridge': 'AI document bridge',
        'page.bridgeActive': 'running ({n} tools registered)',
        'page.bridgeInactive': 'not started (install OnlyOffice or set jwtSecret first)',
        'page.bridgeUrl': 'Document service URL',
        'page.workspaceDir': 'Documents folder',
        'page.docsCount': 'Registered documents',
        'page.bridgeLastError': 'last start failed: {msg}',
        'page.installerCache': 'Installer cache',
        'page.cacheHit': 'installer cached ({size} MB) — the next install reuses it, no download',
        'page.cacheEmpty': 'nothing cached yet (the first install downloads the official installer and stores it here after verification)',
        'page.uninstallHint': 'Uninstalling runs the official OnlyOffice uninstaller (silent, one UAC prompt) and removes the AI document bridge plugin. The official uninstaller leaves ~33 MB of static files and %ProgramData%\\ONLYOFFICE runtime data — use “Clean leftovers” to remove those too, or just click the red “Uninstall” on the plugin page: when the plugin goes away it runs the uninstaller and the cleanup automatically.',
        'page.uninstallKeeps': 'None of your documents, the DSH home directory or DSH plugin data is touched.',
        'page.summary': 'OnlyOffice document bridge: 15 office_* tools (incl. version snapshots, soft locks & offline header/footer, merge, split) / right-sidebar Documents page / one-click Document Server install',
        'page.pluginPageHint': 'Installing, uninstalling and the full status live in Settings → OnlyOffice Document Service.',
        'page.jobStartFailed': 'Could not start the job',
        'page.doc': 'Documents (OnlyOffice)',
        'page.guideTitle': 'Documents (OnlyOffice)',
        'page.guideDesc': 'Open, upload and edit docx / xlsx / pptx / pdf',
        'page.openLocal': 'Open a local document…',
        'page.refreshDocs': 'Refresh',
        'page.docsDir': 'Folder: {dir}',
        'page.refreshedAt': 'refreshed {time}',
        'page.docsEmpty': 'The documents folder is empty. Use “Open a local document” above, or let the AI open a workspace document with office_open.',
        'page.docsNone': 'Loading…',
        'page.edit': 'Edit',
        'page.browser': 'Browser',
        'page.backToList': '← Documents list',
        'page.openInBrowser': 'Open in browser',
        'page.connecting': 'Connecting to the OnlyOffice document service…',
        'page.notRunning': 'The OnlyOffice document service is not running.',
        'page.notRunningHint': 'Check Settings → OnlyOffice Document Service that OnlyOffice is installed and its service is running.',
        'page.retry': 'Retry',
        'page.editorFail': 'Editor error: {detail}',
        'page.editWithOffice': 'Edit with OnlyOffice',
        'page.opening': 'Opening…',
        'page.uploadFail': 'upload failed',
        'page.openFail': 'open failed',
        'page.browserFail': 'Could not launch the browser: {msg}',
      },
    }

    function makeTranslator(ctx) {
      let bound = null
      try {
        if (ctx.locale && typeof ctx.locale.bind === 'function') bound = ctx.locale.bind(NS)
      } catch { /* no locale service */ }
      const localLang = (() => {
        try {
          const l = String((navigator && navigator.language) || 'en').toLowerCase()
          return l.startsWith('zh') ? 'zh' : 'en'
        } catch { return 'en' }
      })()
      try {
        if (ctx.locale && typeof ctx.locale.register === 'function') {
          ctx.effect(() => ctx.locale.register(NS, DICT), 'dsh-onlyoffice: locale')
        }
      } catch { /* ignore */ }
      return (key, vars) => {
        let s = null
        if (bound) { try { s = bound(key) } catch { s = null } }
        if (typeof s !== 'string' || !s) {
          const dict = DICT[localLang] || DICT.en
          s = (dict && dict[key]) || DICT.en[key] || key
        }
        if (!vars) return s
        return s.replace(/\{(\w+)\}/g, (m, name) => (name in vars ? String(vars[name]) : m))
      }
    }

    const styles = {
      root: { display: 'flex', flexDirection: 'column', gap: 12, fontSize: 13, color: 'inherit' },
      // 右侧栏 tab body 的根：必须撑满 tab 的高度（height:100%），否则里面 flex:1 的 iframe 容器
      // 高度 = 0 —— 工具栏看得见、编辑器永远不出画面（原 office-bridge-bundle 的 S.root 同款）。
      docRoot: { height: '100%', display: 'flex', flexDirection: 'column', fontFamily: 'inherit' },
      fill: { flex: 1, position: 'relative', minHeight: 0 },
      iframe: { position: 'absolute', inset: 0, width: '100%', height: '100%', border: '0' },
      card: { border: '1px solid rgba(128,128,128,0.35)', borderRadius: 8, padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 6 },
      head: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 },
      h: { margin: 0, fontSize: 13, fontWeight: 600 },
      row: { display: 'flex', alignItems: 'baseline', gap: 8, flexWrap: 'wrap' },
      label: { opacity: 0.65, flexShrink: 0 },
      mono: { fontFamily: 'ui-monospace, SFMono-Regular, Consolas, monospace', fontSize: 12, wordBreak: 'break-all', opacity: 0.9 },
      btn: { padding: '4px 14px', borderRadius: 6, cursor: 'pointer', fontSize: 13, border: '1px solid rgba(128,128,128,0.45)', background: 'transparent', color: 'inherit' },
      btnDisabled: { opacity: 0.45, cursor: 'default' },
      btnSmall: { padding: '2px 10px', fontSize: 12 },
      btnPrimary: { borderColor: 'rgba(90,140,220,0.7)' },
      input: { padding: '3px 8px', borderRadius: 6, fontSize: 12, flex: 1, minWidth: 140, border: '1px solid rgba(128,128,128,0.45)', background: 'transparent', color: 'inherit', fontFamily: 'ui-monospace, SFMono-Regular, Consolas, monospace' },
      pre: { margin: 0, padding: '8px 10px', borderRadius: 6, fontSize: 11.5, lineHeight: 1.5, background: 'rgba(128,128,128,0.12)', maxHeight: 180, overflow: 'auto', fontFamily: 'ui-monospace, SFMono-Regular, Consolas, monospace', whiteSpace: 'pre-wrap', wordBreak: 'break-all' },
      ok: { color: '#2e9e5b' },
      bad: { color: '#d05656' },
      muted: { opacity: 0.6 },
      name: { flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
    }

    const logErr = (...a) => { try { console.error('[dsh-onlyoffice][client]', ...a) } catch { /* ignore */ } }

    async function httpJson(url, opts) {
      const res = await fetch(url, opts)
      let body = null
      try { body = await res.json() } catch { /* not json */ }
      if (!res.ok) throw new Error((body && body.error) ? body.error : `HTTP ${res.status}`)
      return body
    }

    const TContext = React.createContext((k) => k)
    const useT = () => React.useContext(TContext)

    function StatusRow({ label, children }) {
      return h('div', { style: styles.row }, h('span', { style: styles.label }, label), h('span', null, children))
    }

    function useStatus() {
      const [status, setStatus] = React.useState(null)
      const [error, setError] = React.useState('')
      const refresh = React.useCallback(async () => {
        try { const s = await httpJson(`${BASE}/status`); setStatus(s); setError('') } catch (e) { setError(String(e.message || e)) }
      }, [])
      React.useEffect(() => { refresh() }, [refresh])
      return { status, error, refresh }
    }

    function useJobPolling(active, onUpdate) {
      React.useEffect(() => {
        if (!active) return undefined
        let stop = false
        let timer = setTimeout(tick, 1000)
        async function tick() {
          try {
            const { job } = await httpJson(`${BASE}/job`)
            if (stop) return
            if (job && job.status === 'running') { onUpdate(job); timer = setTimeout(tick, 2000); return }
            onUpdate(job ?? null)
          } catch { if (!stop) timer = setTimeout(tick, 2000) }
        }
        return () => { stop = true; clearTimeout(timer) }
      }, [active, onUpdate])
    }

    // ------------------------------------------------------------------
    // 设置页：OnlyOffice 文档（安装 / 卸载 / 状态）
    // ------------------------------------------------------------------

    function SettingsBody() {
      const t = useT()
      const { status, error, refresh } = useStatus()
      const [busy, setBusy] = React.useState('')
      const [actionError, setActionError] = React.useState('')
      const [job, setJob] = React.useState(null)
      const [dirDraft, setDirDraft] = React.useState(null)

      const running = job && job.status === 'running'
      useJobPolling(running, (j) => {
        if (!j) return
        setJob(j)
        if (j.status !== 'running') { setBusy(''); refresh() }
      })

      const post = async (path, body) => {
        setActionError(''); setBusy(path)
        try {
          const r = await httpJson(`${BASE}${path}`, body === undefined ? { method: 'POST' } : {
            method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
          })
          if (r && r.ok === false) { setActionError(r.error || t('page.jobStartFailed')); setBusy(''); return null }
          return r
        } catch (e) { setActionError(String(e.message || e)); setBusy(''); return null }
      }

      const startJob = async (kind) => {
        setActionError(''); setBusy(kind)
        try {
          const r = await httpJson(`${BASE}/${kind}`, { method: 'POST' })
          if (r && r.ok === false) { setActionError(r.error || t('page.jobStartFailed')); setBusy(''); return }
          setJob({ id: r.jobId, kind, status: 'running', lines: [] })
        } catch (e) { setActionError(String(e.message || e)); setBusy('') }
      }

      const saveDir = async () => {
        const r = await post('/install-dir', { dir: dirDraft ?? '' })
        // 用服务端规范化后的值立即回填（不等 /status）：输入框当帧就显示保存结果
        if (r) { if (typeof r.dir === 'string') setDirDraft(r.dir); refresh() }
        setBusy('')
      }

      const browseDir = async () => {
        setActionError(''); setBusy('browse')
        try {
          const r = await httpJson(`${BASE}/pick-dir`, { method: 'POST' })
          if (!r.cancelled) {
            // 选中的目录立即回填输入框（不等 /status 往返：之前只 refresh()，方框要再点一下才显示）
            if (r.dir) setDirDraft(r.dir)
            else setDirDraft(null)
            refresh()
          }
        } catch (e) { setActionError(String(e.message || e)) }
        setBusy('')
      }

      if (!status) return h('div', { style: styles.root },
        error && h('div', { style: styles.bad }, t('page.statusFailed', { msg: error })),
        !error && h('div', { style: styles.muted }, t('page.loading')))

      const s = status
      const bridge = s.bridge || {}
      const cache = s.installerCache

      return h('div', { style: styles.root },
        // ---- 1. OnlyOffice 文档服务 ----
        h('div', { style: styles.card },
          h('div', { style: styles.head },
            h('p', { style: styles.h }, t('page.office')),
            h('button', { style: { ...styles.btn, ...styles.btnSmall }, onClick: refresh, title: t('page.refreshTitle') }, t('page.refresh'))),
          h(StatusRow, { label: t('page.services') },
            s.installed
              ? h('span', { style: styles.ok }, t('page.installed', { version: s.version || '?' }))
              : h('span', { style: styles.muted }, t('page.notInstalled'))),
          s.installed && h(StatusRow, { label: t('page.services') },
            h('span', { style: s.servicesRunning === s.servicesTotal ? styles.ok : styles.muted },
              t('page.servicesOk', { n: s.servicesRunning, total: s.servicesTotal })),
            h('span', { style: s.healthcheckOk ? styles.ok : styles.bad },
              s.healthcheckOk ? t('page.healthOk') : t('page.healthFail'))),
          s.installed && s.installDir && h(StatusRow, { label: t('page.installDir') }, h('span', { style: styles.mono }, s.installDir)),
          h(StatusRow, { label: t('page.docserverPort') }, String(s.docserverPort)),

          // 安装位置输入（未安装时）
          !s.installed && h('div', { style: styles.row },
            h('span', { style: styles.label }, t('page.installDir')),
            h('input', { type: 'text', style: styles.input, spellcheck: false,
              placeholder: t('page.installDirPlaceholder'),
              value: dirDraft ?? (s.settings && s.settings.installDir) ?? '',
              onChange: (e) => setDirDraft(e.target.value) }),
            h('button', { style: { ...styles.btn, ...styles.btnSmall, ...(busy === 'install-dir' ? styles.btnDisabled : null) }, disabled: busy === 'install-dir', onClick: saveDir },
              busy === 'install-dir' ? t('page.saving') : t('page.saveDir')),
            s.picker === 'native' && h('button', { style: { ...styles.btn, ...styles.btnSmall, ...(busy === 'browse' ? styles.btnDisabled : null) }, disabled: busy === 'browse', onClick: browseDir },
              busy === 'browse' ? t('page.browsing') : t('page.browse'))),

          h('div', { style: styles.muted }, t('page.packagesHtml')),
          !s.installed && h('div', { style: styles.row },
            h('button', { style: { ...styles.btn, ...styles.btnPrimary, ...(busy ? styles.btnDisabled : null) }, disabled: !!busy, onClick: () => startJob('install') },
              busy === 'install' ? t('page.installing') : t('page.install')),
            h('span', { style: styles.muted }, t('page.seeTaskCard'))),
          s.installed && h('div', { style: styles.row },
            h('button', { style: { ...styles.btn, ...(busy ? styles.btnDisabled : null) }, disabled: !!busy, onClick: () => startJob('uninstall') },
              busy === 'uninstall' ? t('page.uninstalling') : t('page.uninstall'))),
          // 「清扫残余」：卸载成功过（cleanupOffered）且还留着安装目录记录 → 卸载后也露出
          // （旧版把按钮放在 s.installed 里 → 卸载后按钮消失，见测试机反馈）
          s.cleanupOffered && h('div', { style: styles.row },
            h('button', { style: { ...styles.btn, ...(busy ? styles.btnDisabled : null) }, disabled: !!busy, onClick: () => startJob('cleanup') },
              busy === 'cleanup' ? t('page.cleaning') : t('page.cleanup'))),
          h('div', { style: styles.muted }, t('page.uninstallHint')),
          h('div', { style: styles.muted }, t('page.uninstallKeeps')),
          actionError && h('div', { style: styles.bad }, actionError)),

        // ---- 任务卡（紧跟安装板块下面）----
        job && h('div', { style: styles.card },
          h('p', { style: styles.h }, t('page.task')),
          h(StatusRow, { label: t('page.taskState') },
            h('span', { style: job.status === 'running' ? styles.muted : job.status === 'done' ? styles.ok : styles.bad },
              job.status === 'running' ? t('page.taskRunning') : job.status === 'done' ? t('page.taskDone') : t('page.taskFailed', { code: job.exitCode })),
            h('span', { style: styles.muted },
              job.kind === 'install' ? t('page.taskInstall') : job.kind === 'uninstall' ? t('page.taskUninstall') : job.kind === 'cleanup' ? t('page.taskCleanup') : job.kind)),
          h('pre', { style: styles.pre }, (job.lines && job.lines.length ? job.lines : [t('page.taskNoOutput')]).slice(-12).join('\n'))),

        // ---- 2. AI 文档桥接 ----
        h('div', { style: styles.card },
          h('p', { style: styles.h }, t('page.bridge')),
          h(StatusRow, { label: t('page.services') },
            bridge.active
              ? h('span', { style: styles.ok }, t('page.bridgeActive', { n: bridge.toolsRegistered }))
              : h('span', { style: styles.muted }, t('page.bridgeInactive'))),
          bridge.docServiceUrl && h(StatusRow, { label: t('page.bridgeUrl') }, h('span', { style: styles.mono }, bridge.docServiceUrl)),
          h(StatusRow, { label: t('page.workspaceDir') }, h('span', { style: styles.mono }, bridge.docsDir || s.workspaceDir || '')),
          bridge.active && h(StatusRow, { label: t('page.docsCount') }, String(bridge.docsCount || 0)),
          bridge.lastError && h('div', { style: styles.bad }, t('page.bridgeLastError', { msg: bridge.lastError }))),

        // ---- 3. 安装包缓存 ----
        cache && h('div', { style: styles.card },
          h('p', { style: styles.h }, t('page.installerCache')),
          cache.files && cache.files.length
            ? h('span', { style: styles.ok }, t('page.cacheHit', { size: (cache.totalBytes / 1048576).toFixed(1) }))
            : h('span', { style: styles.muted }, t('page.cacheEmpty')),
          h('div', { style: styles.mono }, cache.dir || '')))
    }

    // ------------------------------------------------------------------
    // 右侧栏「文档（OnlyOffice）」页（原 office-bridge-bundle/client.js）
    // ------------------------------------------------------------------

    let baseCache = { base: undefined, at: 0 }
    function discoverBase() {
      if (typeof baseCache.base === 'string' && Date.now() - baseCache.at < 5 * 60_000) return Promise.resolve(baseCache.base)
      if (baseCache.base === null && Date.now() - baseCache.at < 15_000) return Promise.resolve(null)
      baseCache.at = Date.now()
      const tryPort = (port) => fetch(`http://127.0.0.1:${port}/status`, { signal: AbortSignal.timeout(1200) })
        .then((r) => (r.ok ? r.json() : null))
        .then((j) => (j && typeof j.docserverHealthy === 'boolean' ? `http://127.0.0.1:${port}` : null))
        .catch(() => null)
      return tryPort(3310).then((hit) => {
        if (hit) return hit
        const rest = []
        for (let port = 3311; port <= 3319; port++) rest.push(tryPort(port))
        return Promise.all(rest).then((rs) => rs.find(Boolean) || null)
      }).then((found) => { baseCache.base = found || null; return baseCache.base })
    }

    function openInSystemBrowser(base, docPath, fallbackUrl, onError) {
      const openWindow = () => { try { window.open(fallbackUrl, '_blank', 'noopener,noreferrer') } catch (e) { /* ignore */ } }
      if (!base || !docPath) { openWindow(); return }
      fetch(base + '/browse?path=' + encodeURIComponent(docPath), { method: 'POST' })
        .then((r) => r.json())
        .then((j) => { if (!j || !j.ok) throw new Error((j && j.error) || tr('page.openFail')) })
        .catch((e) => { openWindow(); if (onError) onError(tr('page.browserFail', { msg: String((e && e.message) || e) })) })
    }

    function extOf(p) {
      const i = String(p || '').lastIndexOf('.')
      return i >= 0 ? p.slice(i + 1).toLowerCase() : ''
    }

    // 翻译器引用：sidebar 组件由宿主在 Provider 树外渲染，所以用模块级引用传 t。
    let trRef = null
    const tr = (k, v) => (trRef ? trRef(k, v) : k)

    // （OfficeDocsBody 从 office-bridge-bundle 的 client.js 原样搬来，文案走字典）
    function OfficeDocsBody(props) {
      const useTabInfo = props && props.useTabInfo
      const info = typeof useTabInfo === 'function' ? useTabInfo() : null
      const nav = info && info.tab ? info.tab.navigation : null
      const params = nav ? nav.params : null
      const revision = nav ? nav.revision : 0

      const [base, setBase] = React.useState(undefined)
      const [docs, setDocs] = React.useState(null)
      const [editor, setEditor] = React.useState(null)
      const [error, setError] = React.useState(null)
      const [editorMsg, setEditorMsg] = React.useState(null)
      const [docsDir, setDocsDir] = React.useState('')
      const [refreshedAt, setRefreshedAt] = React.useState(0)

      React.useEffect(() => {
        let dead = false
        discoverBase().then((b) => { if (!dead) setBase(b) })
        return () => { dead = true }
      }, [])

      const refreshDocs = React.useCallback(() => {
        if (!base) return
        let dead = false
        fetch(base + '/docs').then((r) => r.json())
          .then((j) => {
            if (dead) return
            setDocs(j.docs || [])
            setDocsDir(j.docsDir || '')
            setRefreshedAt(Date.now())
            setError(null)
          })
          .catch((e) => { if (!dead) setError(String((e && e.message) || e)) })
        return () => { dead = true }
      }, [base])
      React.useEffect(() => refreshDocs(), [refreshDocs])

      const navPath = params && params.path
      React.useEffect(() => {
        if (!base || !navPath) return
        let dead = false
        fetch(base + '/open?path=' + encodeURIComponent(navPath))
          .then((r) => r.json())
          .then((j) => {
            if (dead) return
            if (j && j.editorUrl) { setEditor({ url: j.editorUrl, name: j.name, path: j.path }); setError(null) }
            else setError((j && j.error) || 'open failed')
          })
          .catch((e) => { if (!dead) setError(String((e && e.message) || e)) })
        return () => { dead = true }
      }, [base, navPath, revision])

      React.useEffect(() => {
        const onMsg = (ev) => {
          const d = ev && ev.data
          if (d && d.source === 'dsh-office' && d.type === 'error') {
            setEditorMsg(tr('page.editorFail', { detail: JSON.stringify(d.detail).slice(0, 160) }))
          }
        }
        window.addEventListener('message', onMsg)
        return () => window.removeEventListener('message', onMsg)
      }, [])

      if (base === undefined) return h('div', { style: styles.card }, tr('page.connecting'))
      if (base === null) {
        return h('div', { style: styles.card },
          h('div', null, tr('page.notRunning')),
          h('div', { style: styles.muted }, tr('page.notRunningHint')),
          h('button', { style: Object.assign({}, styles.btn, { marginTop: 10 }), onClick: () => { baseCache.at = 0; setBase(undefined); discoverBase().then(setBase) } }, tr('page.retry')))
      }

      if (editor) {
        return h('div', { style: styles.docRoot },
          h('div', { style: styles.row },
            h('button', { style: styles.btn, onClick: () => setEditor(null) }, tr('page.backToList')),
            h('span', { style: Object.assign({}, styles.name, { fontWeight: 600 }) }, editor.name || ''),
            h('button', { style: styles.btn, onClick: () => openInSystemBrowser(base, editor.path, editor.url, setEditorMsg) }, tr('page.openInBrowser'))),
          editorMsg ? h('div', { style: styles.bad }, editorMsg) : null,
          h('div', { style: styles.fill },
            h('iframe', { src: editor.url, style: styles.iframe, title: editor.name || 'OnlyOffice 编辑器' })))
      }

      const onUpload = (ev) => {
        const file = ev.target.files && ev.target.files[0]
        ev.target.value = ''
        if (!file) return
        setError(null)
        file.arrayBuffer().then((buf) =>
          fetch(base + '/upload?name=' + encodeURIComponent(file.name), { method: 'POST', body: buf })
            .then((r) => r.json())
            .then((j) => {
              if (j && j.editorUrl) { setEditor({ url: j.editorUrl, name: j.name, path: j.path }); refreshDocs() }
              else setError((j && j.error) || tr('page.uploadFail'))
            })
            .catch((e) => setError(String((e && e.message) || e))))
      }
      const openDoc = (d) => {
        setError(null)
        fetch(base + '/open?path=' + encodeURIComponent(d.path))
          .then((r) => r.json())
          .then((j) => { if (j && j.editorUrl) setEditor({ url: j.editorUrl, name: j.name, path: j.path }); else setError((j && j.error) || tr('page.openFail')) })
          .catch((e) => setError(String((e && e.message) || e)))
      }

      return h('div', { style: styles.docRoot },
        h('div', { style: styles.row },
          h('label', { style: styles.btnPrimary }, tr('page.openLocal'),
            h('input', { type: 'file', accept: '.' + OFFICE_EXTS.join(',.'), style: { display: 'none' }, onChange: onUpload })),
          h('button', { style: styles.btn, onClick: refreshDocs }, tr('page.refreshDocs'))),
        h('div', { style: Object.assign({}, styles.muted, { padding: '2px 12px 4px' }) },
          (docsDir ? tr('page.docsDir', { dir: docsDir }) : '') +
          (refreshedAt ? (docsDir ? ' ｜ ' : '') + tr('page.refreshedAt', { time: new Date(refreshedAt).toLocaleTimeString() }) : '')),
        error ? h('div', { style: Object.assign({}, styles.bad, { padding: '0 12px' }) }, error) : null,
        h('div', { style: { flex: 1, minHeight: 0, overflow: 'auto' } },
          docs === null ? h('div', { style: styles.muted }, tr('page.docsNone'))
            : docs.length === 0 ? h('div', { style: styles.muted }, tr('page.docsEmpty'))
              : docs.map((d) => h('div', { key: d.path, style: Object.assign({}, styles.row, { padding: '7px 4px', borderBottom: '1px solid rgba(127,127,127,.15)' }) },
                h('span', { style: Object.assign({}, styles.name, { flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }), title: d.path }, d.name),
                h('span', { style: styles.muted }, (d.size / 1024).toFixed(1) + ' KB'),
                h('button', { style: styles.btn, onClick: () => openDoc(d) }, tr('page.edit')),
                h('button', { style: styles.btn, onClick: () => openInSystemBrowser(base, d.path, d.editorUrl, setError) }, tr('page.browser'))))))
    }

    function EditWithOfficeAction(props) {
      const absolutePath = props && props.absolutePath
      if (!absolutePath || !OFFICE_EXTS.includes(extOf(absolutePath))) return null
      const [base, setBase] = React.useState(undefined)
      const [busy, setBusy] = React.useState(false)
      React.useEffect(() => {
        let dead = false
        discoverBase().then((b) => { if (!dead) setBase(b) })
        return () => { dead = true }
      }, [])
      if (base === undefined || base === null) return null
      const onClick = () => {
        if (busy) return
        setBusy(true)
        fetch(base + '/open?path=' + encodeURIComponent(absolutePath))
          .then((r) => r.json())
          .then((j) => { if (j && j.editorUrl && j.path && openTabRef) openTabRef(KIND, { params: { path: j.path } }) })
          .catch(() => {})
          .finally(() => setBusy(false))
      }
      return h('button', { style: styles.btn, onClick, disabled: busy, title: '在右侧栏「文档」页中用 OnlyOffice 编辑此文件' },
        busy ? tr('page.opening') : tr('page.editWithOffice'))
    }

    let openTabRef = null

    return {
      inject: ['slots', 'locale', 'sidebarRightTabs', 'sidebarRight'],
      apply(ctx) {
        const t = makeTranslator(ctx)
        trRef = t

        // ① 设置页首层页面（主入口）
        const SettingsSection = () => h(TContext.Provider, { value: t }, h(SettingsBody, null))
        ctx.slots.inject('settings.section', () => ctx.slots.register({
          name: 'settings.section', id: 'dsh-onlyoffice', order: 41, label: () => t('nav.label'),
        }, SettingsSection))

        // ② 插件详情页（摘要）
        ctx.slots.inject('plugins.bundle.config', () => ctx.slots.register({
          name: 'plugins.bundle.config', id: PKG_ID, key: PKG_ID, order: 100, label: () => t('page.office'),
        }, (props) => h(TContext.Provider, { value: t },
          props && props.view === 'summary'
            ? h('span', { style: styles.muted }, t('page.summary'))
            : h('div', { style: styles.root }, h('div', { style: styles.muted }, t('page.pluginPageHint'))))))

        // ③ 右侧栏 tab 类型（含「开始」页胶囊）
        try {
          const d = ctx.sidebarRightTabs.register({
            id: PKG_ID,
            kind: KIND,
            title: () => t('page.doc'),
            keepMounted: true,
            guide: [{ id: 'office-docs', order: 50, title: () => t('page.guideTitle'), description: () => t('page.guideDesc') }],
          })
          ctx.effect(() => d, 'dsh-onlyoffice: tab type')
        } catch (e) { logErr('tab type 注册失败', e) }

        // ④ 面板体
        try {
          const d = ctx.slots.inject('sidebar.right.pane.tab', () => ctx.slots.register({ name: 'sidebar.right.pane.tab', key: PKG_ID }, OfficeDocsBody))
          ctx.effect(() => d, 'dsh-onlyoffice: tab body')
        } catch (e) { logErr('tab body 注册失败', e) }

        // ⑤ 预览工具栏按钮
        try {
          const d = ctx.slots.inject('sidebar.right.tab.document.actions', () => ctx.slots.register({ name: 'sidebar.right.tab.document.actions', id: 'office-bridge-edit' }, EditWithOfficeAction))
          ctx.effect(() => d, 'dsh-onlyoffice: preview action')
        } catch (e) { logErr('preview action 注册失败', e) }

        // ⑥ openTab 接线
        try { openTabRef = (kind, opts) => ctx.sidebarRight.openTab(kind, opts) } catch (e) { logErr('openTab 接线失败', e) }
      },
    }
  },
})
