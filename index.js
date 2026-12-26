// dsh-OnlyOffice —— Host 插件主体
//
// 溯源：本插件原为 DSH-Desktop（https://github.com/White-Egret/DSH-Desktop）自带的
// OnlyOffice 能力桥接（src-tauri/resources/office-bridge-bundle 的 Host 半身 +
// src-tauri/src/office.rs 的安装/卸载/探测后端），现独立打包：桌面端「安装/卸载」弹窗
// 承担的安装器职责（Document Server 探测 / 安装 / 卸载 / 清扫 / local.json 合并 /
// 安装包缓存）搬进插件本体，见 ./lib/office-install.js。
//
// 职责：
//   ① 起一个只绑 127.0.0.1 的文档服务（原样保留自 office-bridge-bundle）：
//        GET  /file/<token>       Document Server 回源取文件
//        GET  /editor/<token>     编辑器宿主页（加载 api.js，config 内嵌 JWT）
//        POST /callback/<docId>   保存回调（status 2/6 → 下载新版本 → 写回原文件）
//        GET  /docs               已注册文档列表
//        POST /upload?name=…      上传到文档目录
//        GET  /status             健康摘要
//        POST /browse?path=…      用系统默认浏览器打开该文档
//   ② 注册六个 AI 工具：office_status / office_open / office_convert /
//      office_read_text / office_forcesave / office_generate
//   ③ 设置页 HTTP 路由（/dsh-onlyoffice/*）：状态 / 任务 / 安装 / 卸载 / 清扫 /
//      安装位置 / 浏览目录
//
// ⚠ 零顶层运行时 import（@deepseek-ai/*）—— 这是 py-bridge-bundle 用真机故障换来的
//   架构约束：profile 的 node_modules 里没有 @deepseek-ai/*，顶层 import 裸包名会让
//   整个插件在模块加载期 ERR_MODULE_NOT_FOUND，apply() 从未被调用、一个工具都不注册，
//   而日志里只有一句 failed to import。`node:` 前缀的内置模块不受此限。
// ⚠ 手写 tool 对象直接 ctx.tools.register，不走 defineTool（同上：不可用）。
// ⚠ 桥接没配好（无 jwtSecret / Document Server 不可达）时**安静降级**：DSH 必须照常
//   可用，插件不是 DSH 的启动依赖。

import { execFile, spawn } from 'node:child_process'
import { createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto'
import {
  appendFileSync, copyFileSync, createReadStream, createWriteStream, existsSync, mkdirSync,
  readFileSync, readdirSync, rmSync, statSync, unlinkSync, writeFileSync,
} from 'node:fs'
import http from 'node:http'
import https from 'node:https'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

import {
  DEFAULT_DOC_PORT,
  DEFAULT_DOCSERVER_PORT,
  OFFICE_SERVICES,
  cleanupOnlyOffice,
  describeInstallerCache,
  encodePowershellCommand,
  existingSecretOf,
  healthcheckOk,
  installOnlyOffice,
  probeInstall,
  probeServices,
  uninstallOnlyOffice,
  validateOfficeInstallDir,
} from './lib/office-install.js'

const PKG_NAME = 'dsh-onlyoffice'
const PKG_VERSION = '1.0.3'

const LOG_PREFIX = '[dsh-onlyoffice]'
/** 文件/编辑器链接有效期：12 小时，够一次工作会话。 */
const TOKEN_TTL_MS = 12 * 60 * 60 * 1000
/** office_read_text 的正文上限：超过就落盘只回路径+预览（与 py-bridge 同一条纪律）。 */
const MAX_TEXT_CHARS = 20000
/** 上传体积上限：100 MB。 */
const MAX_UPLOAD_BYTES = 100 * 1024 * 1024
/** 认得出编辑器的扩展名 → Document Server 的 documentType。 */
const DOC_TYPES = {
  docx: 'word', doc: 'word', odt: 'word', rtf: 'word', txt: 'word', epub: 'word',
  xlsx: 'cell', xls: 'cell', ods: 'cell', csv: 'cell',
  pptx: 'slide', ppt: 'slide', odp: 'slide',
  // PDF 是 Document Server 10.x 的**一等编辑器**（web-apps/apps/pdfeditor，
  // documentType = 'pdf'）。真机教训 2026-11-05：缺这一条时，上传能进目录、
  // 列表里也看得见，但「编辑」「浏览器」两个按钮都会被扩展名校验拒掉。
  pdf: 'pdf',
}
const OFFICE_EXTS = Object.keys(DOC_TYPES)

/** 设置页 HTTP 路由前缀（same-origin，由 webServer 挂载）。 */
const BASE = '/dsh-onlyoffice'
/** 插件自管设置文件（<DSH_HOME>/dsh-onlyoffice/plugin-settings.json）。 */
const SETTINGS_FILE = 'plugin-settings.json'

const isStr = (v) => typeof v === 'string'
const str = (v) => (isStr(v) ? v.trim() : '')

// ---------------------------------------------------------------------------
// 插件设置（plugin-settings.json）
// ---------------------------------------------------------------------------

/** DSH_HOME（或 ~/.dsh）—— profile 清单与插件设置都在它下面。 */
export function homeDir() {
  return str(process.env.DSH_HOME) || path.join(os.homedir(), '.dsh')
}

export function resolveSettingsDir(config = {}) {
  return str(config.settingsDir) || path.join(homeDir(), 'dsh-onlyoffice')
}

export function loadSettings(dir) {
  try {
    const j = JSON.parse(readFileSync(path.join(dir, SETTINGS_FILE), 'utf8'))
    return j && typeof j === 'object' ? j : {}
  } catch {
    return {}
  }
}

export function saveSettings(dir, settings) {
  mkdirSync(dir, { recursive: true })
  writeFileSync(path.join(dir, SETTINGS_FILE), JSON.stringify(settings, null, 2), 'utf8')
}

// ---------------------------------------------------------------------------
// 纯函数（原始 office-bridge-bundle Host 半身，逐段保留）
// ---------------------------------------------------------------------------

const b64url = (buf) => Buffer.from(buf).toString('base64url')

/** 编辑器宿主页里那种「密文令牌」：payload + HMAC，用途是让 URL 自带鉴权。 */
function issueToken(secret, payload, ttlMs = TOKEN_TTL_MS) {
  const raw = b64url(JSON.stringify({ ...payload, e: Date.now() + ttlMs }))
  const sig = createHmac('sha256', secret).update(raw).digest('base64url')
  return `${raw}.${sig}`
}

/** 校验令牌；过期、签名不符、结构损坏一律 null（调用方回 403，不区分原因）。 */
function verifyToken(secret, token) {
  if (typeof token !== 'string') return null
  const i = token.lastIndexOf('.')
  if (i <= 0) return null
  const raw = token.slice(0, i)
  const sig = token.slice(i + 1)
  const want = createHmac('sha256', secret).update(raw).digest('base64url')
  if (sig.length !== want.length || !timingSafeEqual(Buffer.from(sig), Buffer.from(want))) return null
  try {
    const obj = JSON.parse(Buffer.from(raw, 'base64url').toString('utf8'))
    if (!obj || typeof obj.e !== 'number' || obj.e < Date.now()) return null
    return obj
  } catch {
    return null
  }
}

/** Document Server 的 JWT：header.payload.HS256。 */
function signJwt(secret, payload) {
  const h = b64url(JSON.stringify({ alg: 'HS256', typ: 'JWT' }))
  const p = b64url(JSON.stringify(payload))
  const sig = createHmac('sha256', secret).update(`${h}.${p}`).digest('base64url')
  return `${h}.${p}.${sig}`
}

/** 后缀 → documentType；不认识的按 word 处理（DS 自己会拒）。 */
function docTypeFor(ext) {
  return DOC_TYPES[String(ext || '').toLowerCase()] || 'word'
}

/**
 * document.key：同一次「打开」在服务端是同一个编辑器缓存，保存后必须换新值，
 * 否则重开会命中旧缓存、表现为「版本已变化」或内容不更新。
 */
function computeDocKey(absPath, opens) {
  const st = statSync(absPath)
  return createHash('sha256')
    .update(`${absPath}|${st.mtimeMs}|${st.size}|${opens}`)
    .digest('hex')
    .slice(0, 20)
}

/** 断言路径是存在的普通文件，返回绝对路径。 */
function requireFile(p) {
  if (typeof p !== 'string' || !p.trim()) throw new Error('path 不能为空')
  const abs = path.resolve(p)
  if (!existsSync(abs)) throw new Error(`文件不存在：${abs}`)
  if (!statSync(abs).isFile()) throw new Error(`不是普通文件：${abs}`)
  return abs
}

function basenameSansExt(absPath) {
  return path.basename(absPath, path.extname(absPath))
}

/** 唯一输出路径：同名已存在时加 -1 / -2 …… */
function uniquePath(dir, name) {
  const ext = path.extname(name)
  const stem = name.slice(0, name.length - ext.length)
  let candidate = path.join(dir, name)
  let i = 1
  while (existsSync(candidate)) {
    candidate = path.join(dir, `${stem}-${i}${ext}`)
    i += 1
  }
  return candidate
}

/** 读请求体（带体积上限；超限直接 destroy 并抛错）。 */
function readBody(req, limit = 8 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = []
    let size = 0
    req.on('data', (c) => {
      size += c.length
      if (size > limit) {
        reject(new Error(`请求体超过上限 ${limit} 字节`))
        req.destroy()
        return
      }
      chunks.push(c)
    })
    req.on('end', () => resolve(Buffer.concat(chunks)))
    req.on('error', reject)
  })
}

/** 用系统默认浏览器打开 URL（内嵌 webview 里 window.open 是静默空操作）。 */
function launchBrowser(target) {
  return new Promise((resolve) => {
    let settled = false
    const settle = (v) => { if (!settled) { settled = true; resolve(v) } }
    let child
    try {
      child = spawn('rundll32.exe', ['url.dll,FileProtocolHandler', target], {
        detached: true, stdio: 'ignore', windowsHide: true,
      })
    } catch (e) {
      settle({ ok: false, error: e.message })
      return
    }
    child.once('error', (e) => settle({ ok: false, error: e.message }))
    setTimeout(() => settle({ ok: true }), 120)
    child.unref()
  })
}

/** 跟随重定向下载到本地文件（Document Server 的 fileUrl 可能 302 到 cache）。 */
function downloadTo(url, destPath, hops = 0) {
  return new Promise((resolve, reject) => {
    if (hops > 5) return reject(new Error('重定向过多'))
    let u
    try { u = new URL(url) } catch { return reject(new Error(`非法 URL：${url}`)) }
    const lib = u.protocol === 'https:' ? https : http
    const req = lib.get(u, (res) => {
      const sc = res.statusCode || 0
      if (sc >= 300 && sc < 400 && res.headers.location) {
        res.resume()
        return downloadTo(new URL(res.headers.location, u).href, destPath, hops + 1).then(resolve, reject)
      }
      if (sc !== 200) {
        res.resume()
        return reject(new Error(`下载失败 HTTP ${sc}：${url}`))
      }
      const out = createWriteStream(destPath)
      res.pipe(out)
      out.on('finish', () => resolve(destPath))
      out.on('error', reject)
    })
    req.on('error', reject)
    req.setTimeout(120_000, () => { req.destroy(new Error('下载超时')) })
  })
}

/** POST JSON，返回解析后的 JSON（非 2xx 也尝试解析，交给调用方看 error 字段）。 */
function postJson(url, payload, timeoutMs = 120_000) {
  return new Promise((resolve, reject) => {
    let u
    try { u = new URL(url) } catch { return reject(new Error(`非法 URL：${url}`)) }
    const lib = u.protocol === 'https:' ? https : http
    const body = Buffer.from(JSON.stringify(payload), 'utf8')
    const req = lib.request({
      protocol: u.protocol, hostname: u.hostname, port: u.port, path: u.pathname + u.search,
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'Content-Length': body.length, Accept: 'application/json' },
    }, (res) => {
      const chunks = []
      res.on('data', (c) => chunks.push(c))
      res.on('end', () => {
        const text = Buffer.concat(chunks).toString('utf8')
        try { resolve({ status: res.statusCode, json: JSON.parse(text) }) } catch {
          reject(new Error(`响应不是 JSON（HTTP ${res.statusCode}）：${text.slice(0, 200)}`))
        }
      })
    })
    req.on('error', reject)
    req.setTimeout(timeoutMs, () => { req.destroy(new Error('请求超时')) })
    req.end(body)
  })
}

/** GET 文本（健康检查用）。 */
function getText(url, timeoutMs = 15_000) {
  return new Promise((resolve, reject) => {
    let u
    try { u = new URL(url) } catch { return reject(new Error(`非法 URL：${url}`)) }
    const lib = u.protocol === 'https:' ? https : http
    const req = lib.get(u, (res) => {
      const chunks = []
      res.on('data', (c) => chunks.push(c))
      res.on('end', () => resolve({ status: res.statusCode, text: Buffer.concat(chunks).toString('utf8') }))
    })
    req.on('error', reject)
    req.setTimeout(timeoutMs, () => { req.destroy(new Error('请求超时')) })
  })
}

function stripBom(s) {
  return s.charCodeAt(0) === 0xfeff ? s.slice(1) : s
}

/**
 * 把生成脚本规范化成「一行一条语句」。
 * DS 10.0.0 的 docbuilder 对脚本的换行极其敏感：多行脚本正常产出；全部挤在一行
 * 会静默返回空 urls；一行里多条语句会 error=-3。
 */
function normalizeScript(script) {
  const src = String(script || '').replace(/\r\n?/g, '\n')
  let out = ''
  let quote = null
  let escaped = false
  for (const ch of src) {
    if (escaped) { out += ch; escaped = false; continue }
    if (ch === '\\') { out += ch; escaped = true; continue }
    if (quote) { out += ch; if (ch === quote) quote = null; continue }
    if (ch === '"' || ch === "'" || ch === '`') { out += ch; quote = ch; continue }
    if (ch === ';') { out += ';\n'; continue }
    out += ch
  }
  return out.split('\n').map((l) => l.trimEnd()).filter((l, i, arr) => l.trim() !== '' || (i > 0 && arr[i - 1].trim() !== '')).join('\n')
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]))
}

// ---------------------------------------------------------------------------
// 目录选择能力（同 dsh-python-office-tools 的 getDirectoryPickerCapability）
// ---------------------------------------------------------------------------

export function getDirectoryPickerCapability(ctx) {
  try {
    let p
    try { p = ctx.reflect?.get?.('directoryPicker') } catch { p = undefined }
    if (!p) { try { p = ctx.directoryPicker } catch { p = null } }
    if (!p || typeof p.capability !== 'function') return null
    const cap = p.capability()
    return cap && (cap.kind === 'native' || cap.kind === 'browse') ? cap : null
  } catch {
    return null
  }
}

export function pickerCapabilityKind(ctx) {
  return getDirectoryPickerCapability(ctx)?.kind ?? null
}

// ---------------------------------------------------------------------------
// 「插件是否仍被某个 profile 安装着」的判据（同 dsh-python-office-tools）
// ---------------------------------------------------------------------------
//
// 为什么需要延后复核：宿主移除插件的顺序是
//   ① 从 `dsh.profile.bundles` 摘掉 → ② 卸载运行时贡献（= 调我们的 dispose）
//   → ③ 跑 `pnpm remove`（plugin-manager README 的 Failure behavior 明写）。
// 而「停用插件」只动 bundles、不动 dependencies —— 两者在 dispose 那一刻长得一模一样。
// 唯一可靠的分辨点：等 pnpm remove 落盘后再看 dependencies 里还有没有本包。

/** true = 仍有 profile 依赖本包（停用/重载/退出，环境必须留着）。 */
export function manifestsStillInstall(manifests, name) {
  return manifests.some((m) => {
    if (!m || typeof m !== 'object') return false
    const deps = m.dependencies
    return !!deps && typeof deps === 'object' && Object.prototype.hasOwnProperty.call(deps, name)
  })
}

/** 读 <DSH_HOME>/profiles/<名>/package.json 与 <DSH_HOME>/profiles/package.json；读不到的跳过。 */
export function readProfileManifests(home) {
  const out = []
  const profileRoot = path.join(home, 'profiles')
  const push = (file) => {
    try { out.push(JSON.parse(readFileSync(file, 'utf8'))) } catch { /* 读不到就跳过 */ }
  }
  push(path.join(profileRoot, 'package.json'))
  let dirs = []
  try { dirs = readdirSync(profileRoot, { withFileTypes: true }) } catch { /* 没有 profiles 目录 */ }
  for (const d of dirs) {
    if (d.isDirectory()) push(path.join(profileRoot, d.name, 'package.json'))
  }
  return out
}

// ---------------------------------------------------------------------------
// 插件主体
// ---------------------------------------------------------------------------

/**
 * @param {import('@deepseek-ai/dsh').Context} ctx
 * @param {{ docserverUrl?: string, jwtSecret?: string, docPort?: number, workspaceDir?: string,
 *           docserverPort?: number, installerCacheDir?: string, settingsDir?: string }} config
 */
export function apply(ctx, config = {}) {
  const settingsDir = resolveSettingsDir(config)
  const logFile = path.join(settingsDir, 'plugin.log')

  let logDirReady = false
  const ensureLogDir = () => {
    if (logDirReady) return
    try { mkdirSync(settingsDir, { recursive: true }); logDirReady = true } catch { /* ignore */ }
  }
  try {
    ensureLogDir()
    if (existsSync(logFile) && statSync(logFile).size > 1_048_576) rmSync(logFile, { force: true })
  } catch { /* ignore */ }

  const logRaw = (level, message) => {
    const fn = level === 'ERROR' ? 'error' : level === 'WARN' ? 'warn' : 'info'
    ctx.logger?.[fn]?.(`${LOG_PREFIX} ${message}`)
    try {
      ensureLogDir()
      appendFileSync(logFile, `[${new Date().toISOString()}] [${level}] ${message}\n`)
    } catch { /* 日志失败不反噬功能 */ }
  }

  const getSettings = () => loadSettings(settingsDir)

  function docserverPortOf(s) {
    for (const raw of [config.docserverUrl, s.docserverUrl]) {
      if (str(raw)) {
        try { const u = new URL(str(raw)); if (u.port) return Number(u.port) } catch { /* ignore */ }
      }
    }
    const p = Number(s.docserverPort) || Number(config.docserverPort) || 0
    return p > 0 ? p : DEFAULT_DOCSERVER_PORT
  }
  function docPortOf(s) {
    const p = Number(config.docPort) || Number(s.docPort) || 0
    return p > 0 ? p : DEFAULT_DOC_PORT
  }
  function docserverUrlOf(s) {
    const raw = str(config.docserverUrl) || str(s.docserverUrl)
    if (raw) return raw.replace(/\/+$/, '')
    return `http://127.0.0.1:${docserverPortOf(s)}`
  }
  function workspaceDirOf(s) {
    return str(config.workspaceDir) || str(s.workspaceDir)
      || path.join(process.env.USERPROFILE || process.env.HOME || '.', 'Documents', 'DSH-Office')
  }

  // ---- 桥接运行时（原 office-bridge-bundle index.js 的主体） ----
  let rt = null
  let registeredCount = 0
  let lastStartupError = ''

  function startBridge(conf) {
    const docserverUrl = conf.docserverUrl
    const secret = conf.secret
    const wantedPort = conf.docPort
    const docsDir = conf.workspaceDir
    let actualPort = wantedPort
    const baseUrlFor = (port) => `http://127.0.0.1:${port}`
    const log = (level, msg) => logRaw(level === 'warn' ? 'WARN' : level === 'error' ? 'ERROR' : 'INFO', msg)

    /** @type {Map<string, { id: string, path: string, opens: number, name: string, openedAt: number }>} */
    const docs = new Map()
    let server = null

    function registerDoc(absPath) {
      const id = createHash('sha256').update(absPath).digest('hex').slice(0, 16)
      const prev = docs.get(id)
      const entry = {
        id, path: absPath, name: path.basename(absPath),
        opens: prev ? prev.opens + 1 : 1, openedAt: Date.now(),
      }
      docs.set(id, entry)
      return entry
    }

    function fetchUrlFor(absPath) {
      const token = issueToken(secret, { k: 'file', p: absPath, n: path.basename(absPath) })
      return `${baseUrlFor(actualPort)}/file/${token}`
    }

    function editorUrlFor(entry) {
      const token = issueToken(secret, { k: 'editor', d: entry.id })
      return `${baseUrlFor(actualPort)}/editor/${token}`
    }

    function renderEditorPage(entry) {
      const ext = path.extname(entry.path).slice(1).toLowerCase()
      const key = computeDocKey(entry.path, entry.opens)
      entry.key = key
      const cfg = {
        documentType: docTypeFor(ext),
        width: '100%',
        height: '100%',
        document: {
          fileType: ext, key, title: entry.name,
          url: fetchUrlFor(entry.path),
          permissions: { edit: true, download: true, print: true },
        },
        editorConfig: {
          mode: 'edit', lang: 'zh',
          callbackUrl: `${baseUrlFor(actualPort)}/callback/${entry.id}`,
          user: { id: 'dsh-user', name: 'DSH 用户' },
          customization: { forcesave: true, compactHeader: true, help: false, chat: false, comments: true, autosave: true },
        },
      }
      const signed = { ...cfg }
      signed.token = signJwt(secret, cfg)
      const cfgJson = JSON.stringify(signed).replace(/</g, '\\u003c')
      return `<!DOCTYPE html>
<html lang="zh">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(entry.name)}</title>
<script src="${docserverUrl}/web-apps/apps/api/documents/api.js"></script>
<style>html,body{margin:0;height:100%;overflow:hidden}#placeholder{height:100%}</style>
</head>
<body>
<div id="placeholder"></div>
<script>
var config = ${cfgJson};
config.events = {
  onError: function (e) { try { parent.postMessage({ source: 'dsh-office', type: 'error', detail: e }, '*') } catch (_) {} },
  onDocumentStateChange: function (e) { try { parent.postMessage({ source: 'dsh-office', type: 'dirty', dirty: !!(e && e.data) }, '*') } catch (_) {} },
  onDocumentReady: function () { try { parent.postMessage({ source: 'dsh-office', type: 'ready' }, '*') } catch (_) {} },
};
try { new DocsAPI.DocEditor('placeholder', config) } catch (e) { document.body.textContent = '编辑器加载失败：' + e; }
</script>
</body>
</html>`
    }

    function handleCallback(req, res, docId, sendJson) {
      readBody(req, 4 * 1024 * 1024).then(async (buf) => {
        let body = {}
        try { body = JSON.parse(buf.toString('utf8') || '{}') } catch { body = {} }
        const status = body.status
        const entry = docs.get(docId)
        log('info', `callback doc=${docId} status=${status} url=${body.url ? '有' : '无'}${entry ? '' : '（未知文档）'}`)
        // status: 1=编辑中 2=准备保存 3=保存出错 4=关闭无修改 6=强制保存 7=强制保存出错
        if (entry && (status === 2 || status === 6) && typeof body.url === 'string' && body.url) {
          try {
            await downloadTo(body.url, entry.path)
            entry.opens += 1
            entry.savedAt = Date.now()
            log('info', `已写回 ${entry.path}（${statSync(entry.path).size} bytes）`)
          } catch (e) {
            log('error', `写回失败 ${entry.path}：${e.message}`)
          }
        }
        // 任何分支都必须回 error:0 —— 返回非 0 会让编辑器对用户弹「保存异常」
        sendJson(200, { error: 0 })
      }).catch((e) => {
        log('error', `回调读取失败：${e.message}`)
        try { sendJson(200, { error: 0 }) } catch { /* 已发出 */ }
      })
    }

    function handleUpload(req, res, url, sendJson) {
      const rawName = String(url.searchParams.get('name') || '').trim()
      const name = rawName ? path.basename(rawName) : `upload-${Date.now()}.docx`
      const ext = path.extname(name).slice(1).toLowerCase()
      if (!DOC_TYPES[ext]) return sendJson(400, { error: `不支持的扩展名 .${ext}（支持：${OFFICE_EXTS.join(', ')}）` })
      readBody(req, MAX_UPLOAD_BYTES).then((buf) => {
        if (!buf.length) return sendJson(400, { error: '空文件' })
        const target = uniquePath(docsDir, name)
        writeFileSync(target, buf)
        const entry = registerDoc(target)
        sendJson(200, { path: target, name: entry.name, editorUrl: editorUrlFor(entry), bytes: buf.length })
      }).catch((e) => sendJson(413, { error: e.message }))
    }

    function listDocs() {
      const out = []
      const seen = new Set()
      for (const entry of docs.values()) {
        if (!existsSync(entry.path)) continue
        const st = statSync(entry.path)
        seen.add(entry.path)
        out.push({ id: entry.id, name: entry.name, path: entry.path, size: st.size, mtime: st.mtimeMs,
          editorUrl: editorUrlFor(entry), registered: true, openedAt: entry.openedAt, savedAt: entry.savedAt || null })
      }
      try {
        for (const name of readdirSync(docsDir)) {
          const abs = path.join(docsDir, name)
          if (seen.has(abs)) continue
          if (!OFFICE_EXTS.includes(path.extname(name).slice(1).toLowerCase())) continue
          let st
          try { st = statSync(abs) } catch { continue }
          if (!st.isFile()) continue
          const entry = registerDoc(abs)
          out.push({ id: entry.id, name, path: abs, size: st.size, mtime: st.mtimeMs,
            editorUrl: editorUrlFor(entry), registered: true, openedAt: entry.openedAt, savedAt: null })
        }
      } catch { /* 目录读不到就不列 */ }
      out.sort((a, b) => b.mtime - a.mtime)
      return out
    }

    async function docserverHealthy() {
      try {
        const r = await getText(`${docserverUrl}/healthcheck`, 8000)
        return r.status === 200 && /true/i.test(r.text)
      } catch { return false }
    }

    function requireHealthy() {
      return docserverHealthy().then((ok) => {
        if (!ok) throw new Error(`Document Server 不可达（${docserverUrl}）。请在 设置 → OnlyOffice 文档服务 里确认它已安装并运行。`)
      })
    }

    async function convertFile(absPath, outputtype) {
      const srcExt = path.extname(absPath).slice(1).toLowerCase()
      if (!srcExt) throw new Error(`无法判断源格式：${absPath}`)
      const key = createHash('sha256').update(`${absPath}|${statSync(absPath).mtimeMs}`).digest('hex').slice(0, 20)
      const payload = {
        async: false, filetype: srcExt,
        outputtype: String(outputtype).replace(/^\./, '').toLowerCase(),
        key, title: path.basename(absPath), url: fetchUrlFor(absPath),
      }
      payload.token = signJwt(secret, payload)
      const { json } = await postJson(`${docserverUrl}/converter`, payload)
      if (!json || typeof json !== 'object') throw new Error('转换响应格式异常')
      if (json.error) throw new Error(`转换失败 error=${json.error}（${describeConvertError(json.error)}）`)
      if (!json.fileUrl) throw new Error('转换响应里没有 fileUrl')
      const out = uniquePath(docsDir, `${basenameSansExt(absPath)}.${payload.outputtype}`)
      await downloadTo(json.fileUrl, out)
      return out
    }

    function describeConvertError(code) {
      const map = {
        '-1': '未知错误', '-2': '超时', '-3': '转换错误', '-4': '下载源文件出错（Document Server 取不到文件）',
        '-5': 'PDF 转换出错', '-6': '文件太大或参数异常', '-7': '未找到来源类型', '-8': '无效 token',
        '-9': '输出类型需要付费版', '-10': '请求参数错误', '-11': '磁盘空间不足',
      }
      return map[String(code)] || '参见官方错误码表'
    }

    async function generateDocument(filename, script) {
      const name = String(filename || '').trim() || `generated-${Date.now()}.docx`
      const outName = path.extname(name) ? name : `${name}.docx`
      const normalized = normalizeScript(script)
      const scriptPath = path.join(docsDir, `.gen-${Date.now()}-${randomBytes(4).toString('hex')}.js`)
      writeFileSync(scriptPath, normalized, 'utf8')
      const payload = { async: false, url: fetchUrlFor(scriptPath) }
      payload.token = signJwt(secret, payload)
      let json
      try {
        const r = await postJson(`${docserverUrl}/docbuilder`, payload, 180_000)
        json = r.json
      } finally {
        try { unlinkSync(scriptPath) } catch { /* ignore */ }
      }
      if (!json || typeof json !== 'object') throw new Error('生成响应格式异常')
      if (json.error) throw new Error(`生成失败 error=${json.error}`)
      const urls = json.urls || {}
      const names = Object.keys(urls)
      if (!names.length) {
        throw new Error('Document Server 没有产出任何文件（urls 为空）。'
          + '生成脚本必须满足：每条语句独立一行、以 builder.CreateFile(...) 开头、'
          + '以 builder.SaveFile(...) 与 builder.CloseFile() 结尾。'
          + `已规范化的脚本：\n${normalized.slice(0, 400)}`)
      }
      const picked = names.find((n) => n === outName) || names[0]
      const target = uniquePath(docsDir, path.basename(picked) || outName)
      await downloadTo(urls[picked], target)
      return { path: target, files: names }
    }

    function startServer() {
      if (!existsSync(docsDir)) {
        try { mkdirSync(docsDir, { recursive: true }) } catch (e) { log('error', `无法创建文档目录 ${docsDir}：${e.message}`); return }
      }

      server = http.createServer((req, res) => {
        const url = new URL(req.url || '/', baseUrlFor(actualPort))
        const p = url.pathname
        // 供浏览器侧跨源调用：只放行本机来源
        const origin = req.headers.origin
        if (typeof origin === 'string' && /^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?$/.test(origin)) {
          res.setHeader('Access-Control-Allow-Origin', origin)
          res.setHeader('Vary', 'Origin')
          res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
          res.setHeader('Access-Control-Allow-Headers', 'Content-Type')
        }
        if (req.method === 'OPTIONS') { res.writeHead(204).end(); return }

        const sendJson = (code, obj) => {
          const body = Buffer.from(JSON.stringify(obj), 'utf8')
          res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8', 'Content-Length': body.length })
          res.end(body)
        }

        try {
          if (p.startsWith('/file/')) {
            const claim = verifyToken(secret, p.slice('/file/'.length))
            if (!claim || claim.k !== 'file') return sendJson(403, { error: 'forbidden' })
            const abs = String(claim.p || '')
            if (!existsSync(abs) || !statSync(abs).isFile()) return sendJson(404, { error: 'not found' })
            const st = statSync(abs)
            res.writeHead(200, {
              'Content-Type': 'application/octet-stream',
              'Content-Length': st.size,
              'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(claim.n || path.basename(abs))}`,
            })
            createReadStream(abs).pipe(res)
            return
          }
          if (p.startsWith('/editor/')) {
            const claim = verifyToken(secret, p.slice('/editor/'.length))
            if (!claim || claim.k !== 'editor') return sendJson(403, { error: 'forbidden' })
            const entry = docs.get(String(claim.d || ''))
            if (!entry || !existsSync(entry.path)) return sendJson(404, { error: 'document not registered or file missing' })
            res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' })
            res.end(renderEditorPage(entry))
            return
          }
          if (p.startsWith('/callback/')) { handleCallback(req, res, p.slice('/callback/'.length), sendJson); return }
          if (p === '/open') {
            const raw = String(url.searchParams.get('path') || '').trim()
            if (!raw) return sendJson(400, { error: 'path 不能为空' })
            const abs = path.resolve(raw)
            if (!existsSync(abs) || !statSync(abs).isFile()) return sendJson(404, { error: `文件不存在：${abs}` })
            const ext = path.extname(abs).slice(1).toLowerCase()
            if (!DOC_TYPES[ext]) return sendJson(400, { error: `不支持的扩展名 .${ext}（支持：${OFFICE_EXTS.join(', ')}）` })
            const entry = registerDoc(abs)
            return sendJson(200, { ok: true, id: entry.id, path: abs, name: entry.name, editorUrl: editorUrlFor(entry) })
          }
          if (p === '/browse') {
            if (req.method !== 'POST') return sendJson(405, { error: '只接受 POST' })
            const raw = String(url.searchParams.get('path') || '').trim()
            if (!raw) return sendJson(400, { error: 'path 不能为空' })
            const abs = path.resolve(raw)
            if (!existsSync(abs) || !statSync(abs).isFile()) return sendJson(404, { error: `文件不存在：${abs}` })
            const ext = path.extname(abs).slice(1).toLowerCase()
            if (!DOC_TYPES[ext]) return sendJson(400, { error: `不支持的扩展名 .${ext}（支持：${OFFICE_EXTS.join(', ')}）` })
            const entry = registerDoc(abs)
            launchBrowser(editorUrlFor(entry)).then((launched) => {
              if (!launched.ok) return sendJson(500, { error: `没能拉起默认浏览器：${launched.error}` })
              return sendJson(200, { ok: true, name: entry.name })
            })
            return
          }
          if (p === '/docs') return sendJson(200, { docs: listDocs(), docsDir })
          if (p === '/upload') { handleUpload(req, res, url, sendJson); return }
          if (p === '/status') {
            getText(`${docserverUrl}/healthcheck`, 8000).then((r) => {
              sendJson(200, { docserver: docserverUrl, docserverHealthy: r.status === 200 && /true/i.test(r.text), docPort: actualPort, docsDir, registered: docs.size })
            }).catch((e) => sendJson(200, { docserver: docserverUrl, docserverHealthy: false, error: e.message, docPort: actualPort, docsDir, registered: docs.size }))
            return
          }
          sendJson(404, { error: 'not found' })
        } catch (e) {
          try { sendJson(500, { error: e?.message || String(e) }) } catch { /* 响应已发出 */ }
        }
      })

      let attempts = 0
      const tryListen = (port) => {
        const s = server
        if (!s) return
        const onError = (e) => {
          s.removeListener('listening', onListening)
          if ((e.code === 'EADDRINUSE' || e.code === 'EACCES') && attempts < 10) {
            attempts += 1
            log('warn', `端口 ${port} 不可用（${e.code}），改试 ${port + 1}`)
            tryListen(port + 1)
            return
          }
          log('error', `文档服务启动失败（127.0.0.1:${port}）：${e.message}`)
          server = null
        }
        const onListening = () => {
          s.removeListener('error', onError)
          actualPort = port
          s.on('error', (err) => log('error', `文档服务异常：${err.message}`))
          log('info', `文档服务已监听 127.0.0.1:${actualPort}；文档目录 ${docsDir}；Document Server ${docserverUrl}`)
        }
        s.once('error', onError)
        s.once('listening', onListening)
        s.listen(port, '127.0.0.1')
      }
      tryListen(wantedPort)
    }

    // ---- 六个工具（原样照搬 office-bridge-bundle） ----
    const tool = (name, description, parameters, execute) => ({
      name, description,
      parameters: { type: 'object', properties: parameters, required: Object.keys(parameters) },
      output: { schema: {}, render: (_a, v) => [{ type: 'text', text: JSON.stringify(v, null, 2) }] },
      execute,
    })

    function registerTools() {
      const disposers = []
      const specs = [
        tool('office_status',
          '查看 OnlyOffice 文档服务的状态：Document Server 是否可达、端口、文档目录、已打开文档数。排障或调用其他 office_* 工具前先跑它。',
          {}, async () => {
            const healthy = await docserverHealthy()
            return {
              ok: healthy, docserver: docserverUrl, docserverHealthy: healthy,
              docPort: actualPort, docPortConfigured: wantedPort,
              docServiceUrl: baseUrlFor(actualPort), docsDir, registeredDocs: docs.size,
              registered: [...docs.values()].map((d) => ({ name: d.name, path: d.path, opens: d.opens })),
              hint: healthy ? null : 'Document Server 未运行：请在 设置 → OnlyOffice 文档服务 里确认 OnlyOffice 已安装且服务在运行',
            }
          }),
        tool('office_open',
          '用 OnlyOffice 打开一个本地 Office 文档（docx/xlsx/pptx 等）进行编辑，返回可直接在浏览器打开的编辑链接。'
          + '用户说「打开/编辑这份 Word/Excel/PPT」时用它。保存时内容会自动写回原文件。',
          { path: { type: 'string', description: '文档的本地绝对路径' } },
          async ({ path: p }) => {
            const abs = requireFile(p)
            const ext = path.extname(abs).slice(1).toLowerCase()
            if (!DOC_TYPES[ext]) throw new Error(`不支持的扩展名 .${ext}（支持：${OFFICE_EXTS.join(', ')}）`)
            await requireHealthy()
            const entry = registerDoc(abs)
            return { ok: true, path: abs, name: entry.name, editorUrl: editorUrlFor(entry), tip: '在浏览器打开 editorUrl 即可编辑；关闭或强制保存后内容自动写回原文件。' }
          }),
        tool('office_convert',
          '把一个 Office 文档转换成另一种格式（docx/xlsx/pptx → pdf/txt/csv/odt… 共 25+ 种），返回转换后文件的路径。'
          + '用户要「转成 PDF」「导出 CSV」时用它。',
          { path: { type: 'string', description: '源文档的本地绝对路径' }, outputtype: { type: 'string', description: '目标格式，如 pdf / txt / csv / odt / pptx' } },
          async ({ path: p, outputtype }) => {
            if (!outputtype) throw new Error('outputtype 不能为空')
            const abs = requireFile(p)
            await requireHealthy()
            const out = await convertFile(abs, outputtype)
            return { ok: true, source: abs, output: out, bytes: statSync(out).size }
          }),
        tool('office_read_text',
          '把 Office 文档（docx/xlsx/pptx）转成纯文本后读回来，用于理解文档内容。'
          + '适合「这份文档讲了什么」「读一下这个 Excel」这类需要真正看到内容的请求。'
          + '正文超过 2 万字符时会落盘，只返回路径与预览。',
          { path: { type: 'string', description: '文档的本地绝对路径' } },
          async ({ path: p }) => {
            const abs = requireFile(p)
            await requireHealthy()
            const txtPath = await convertFile(abs, 'txt')
            const text = stripBom(readFileSync(txtPath, 'utf8'))
            const chars = text.length
            if (chars <= MAX_TEXT_CHARS) return { ok: true, source: abs, chars, text }
            return { ok: true, source: abs, chars, truncated: true, path: txtPath, preview: text.slice(0, MAX_TEXT_CHARS), tip: `正文 ${chars} 字符，已落盘到 path；用 read 工具按需读取。` }
          }),
        tool('office_forcesave',
          '对一份当前正被 OnlyOffice 打开的文档执行强制保存（forcesave），把编辑中的内容立刻落盘。'
          + 'key 来自 office_open/office_status 的返回。用户说「保存一下」「存盘」时用它。',
          { key: { type: 'string', description: '编辑器会话的 document.key' } },
          async ({ key }) => {
            if (!key) throw new Error('key 不能为空')
            await requireHealthy()
            const payload = { c: 'forcesave', key }
            payload.token = signJwt(secret, payload)
            const { json } = await postJson(`${docserverUrl}/command`, payload)
            return { ok: !json?.error, response: json, tip: json?.error ? 'key 失效或文档未打开；请先用 office_open 重新打开' : null }
          }),
        tool('office_generate',
          '用 OnlyOffice 文档生成器无头生成一份 docx/xlsx/pptx（不需要打开编辑器）。'
          + 'script 是一段 Office API JavaScript，例如：'
          + 'builder.CreateFile("docx"); var d=Api.GetDocument(); d.GetElement(0).AddText("你好"); builder.SaveFile("docx","报表.docx"); builder.CloseFile();',
          { filename: { type: 'string', description: '输出文件名，如 周报.docx' }, script: { type: 'string', description: 'Office API JavaScript 生成脚本（以 builder.CreateFile 开头、builder.CloseFile 结尾）' } },
          async ({ filename, script }) => {
            if (!script) throw new Error('script 不能为空')
            await requireHealthy()
            const out = await generateDocument(filename, script)
            return { ok: true, ...out, bytes: statSync(out.path).size }
          }),
      ]
      for (const spec of specs) {
        try { disposers.push(ctx.tools.register(spec)) } catch (e) { log('error', `注册工具 ${spec.name} 失败：${e?.message || e}`) }
      }
      log('info', `已注册 ${disposers.length}/${specs.length} 个工具`)
      return { dispose: () => { for (const d of disposers) { try { d() } catch { /* 已卸载 */ } } }, count: disposers.length }
    }

    startServer()
    const tools = registerTools()
    docserverHealthy().then((ok) => {
      log(ok ? 'info' : 'warn', ok
        ? `Document Server 健康检查通过（${docserverUrl}）`
        : `Document Server 不可达（${docserverUrl}）——工具会报错，DSH 照常可用`)
    })

    return {
      actualPort: () => actualPort,
      docsCount: () => docs.size,
      docsDir,
      toolCount: () => tools.count,
      // 返回 Promise：等 server.close 真把端口放掉 → 重载时不会 EADDRINUSE 顺延到 3311
      stop: () => new Promise((resolve) => {
        try { tools.dispose() } catch { /* */ }
        if (!server) return resolve()
        const s = server
        server = null
        try { s.close(() => resolve()) } catch { resolve() }
        try { s.closeAllConnections?.() } catch { /* node < 18.2 没有 */ }
        setTimeout(resolve, 1500).unref?.()
      }),
    }
  }

  // ---- 生命周期：按当前设置启动/重启桥接 ----

  async function reloadBridge(reason) {
    try { await rt?.stop?.() } catch { /* ignore */ }
    rt = null
    registeredCount = 0
    try {
      const s = getSettings()
      let secret = str(config.jwtSecret) || str(s.jwtSecret)
      if (!secret) {
        // 从 Document Server 的 local.json 里回读（重装/升级后保持配置稳定）
        let installDir = str(s.installDir)
        if (!installDir) { try { installDir = (await probeInstall()).installDir } catch { installDir = '' } }
        if (installDir) {
          try {
            const local = path.join(installDir, 'config', 'local.json')
            if (existsSync(local)) secret = existingSecretOf(readFileSync(local, 'utf8')) || ''
          } catch { /* ignore */ }
        }
      }
      if (!secret) {
        lastStartupError = ''
        logRaw('WARN', `未配置 jwtSecret（${reason}）：请在 设置 → OnlyOffice 文档服务 里安装 OnlyOffice，或在插件配置里填 jwtSecret`)
        return false
      }
      rt = startBridge({ docserverUrl: docserverUrlOf(s), secret, docPort: docPortOf(s), workspaceDir: workspaceDirOf(s) })
      registeredCount = rt ? rt.toolCount() : 0
      lastStartupError = ''
      logRaw('INFO', `OnlyOffice 文档桥接已启动（${reason}）`)
      return true
    } catch (e) {
      lastStartupError = String(e?.message ?? e)
      logRaw('ERROR', `OnlyOffice 文档桥接启动失败：${lastStartupError}`)
      return false
    }
  }

  // ---- 设置页路由 ----

  function sendJson(res, code, payload) {
    res.statusCode = code
    res.setHeader('Content-Type', 'application/json; charset=utf-8')
    res.setHeader('Cache-Control', 'no-store')
    res.end(JSON.stringify(payload))
  }

  function guardPost(req, res) {
    if ((req.method || 'GET').toUpperCase() !== 'POST') { sendJson(res, 405, { error: 'method not allowed' }); return false }
    const site = String(req.headers['sec-fetch-site'] || '').toLowerCase()
    if (site && site !== 'same-origin') { sendJson(res, 403, { error: `跨站请求已拒绝（sec-fetch-site=${site}）：该接口只接受 DSH 界面的 same-origin 调用` }); return false }
    if (!site) {
      const host = String(req.headers.host || '').toLowerCase()
      const origin = String(req.headers.origin || '').replace(/^https?:\/\//i, '').toLowerCase()
      let refererHost = ''
      try { refererHost = new URL(String(req.headers.referer || '')).host.toLowerCase() } catch { /* none */ }
      const claims = [origin, refererHost].filter(Boolean)
      if (claims.length === 0 || !claims.includes(host)) { sendJson(res, 403, { error: '跨站请求已拒绝：Origin/Referer 缺失或与本服务地址不符' }); return false }
    }
    return true
  }

  async function buildStatus() {
    const s = getSettings()
    let probe = { installed: false, version: '', installDir: '', uninstaller: '' }
    try { probe = await probeInstall() } catch { /* ignore */ }
    let servicesRunning = 0
    try { servicesRunning = await probeServices() } catch { /* ignore */ }
    const docserverPort = docserverPortOf(s)
    const healthy = probe.installed && servicesRunning > 0 ? await healthcheckOk(docserverPort, 5000) : false
    const cache = await describeInstallerCache(str(config.installerCacheDir) || undefined)
    // 「清扫残余」的可见性（用户反馈：卸载后按钮不见了）：卸载成功后 cleanupOffered 置位，
    // 并且实际看看有没有残余（记录的安装目录 / %ProgramData%\ONLYOFFICE 还在）——
    // 老版本卸载过的状态（没有 cleanupOffered 字段）也能凭残留事实把按钮露出来。
    const leftoverDirs = []
    const recDir = str(s.installDir)
    if (recDir && existsSync(recDir)) leftoverDirs.push(recDir)
    const programDataDir = path.join(process.env.ProgramData || 'C:\\ProgramData', 'ONLYOFFICE')
    if (existsSync(programDataDir)) leftoverDirs.push(programDataDir)
    const cleanupOffered = !!s.cleanupOffered && !!recDir
    const leftoverPresent = !probe.installed && leftoverDirs.length > 0
    return {
      plugin: { name: PKG_NAME, version: PKG_VERSION },
      installed: probe.installed,
      version: probe.version,
      installDir: probe.installDir,
      uninstaller: probe.uninstaller || '',
      docserverPort,
      docPort: docPortOf(s),
      servicesRunning,
      servicesTotal: OFFICE_SERVICES.length,
      healthcheckOk: healthy,
      bridge: {
        active: !!rt,
        toolsRegistered: rt ? registeredCount : 0,
        docServiceUrl: rt ? `http://127.0.0.1:${rt.actualPort()}` : '',
        actualPort: rt ? rt.actualPort() : null,
        docsDir: rt ? rt.docsDir : workspaceDirOf(s),
        docsCount: rt ? rt.docsCount() : 0,
        lastError: lastStartupError,
      },
      settings: { installDir: str(s.installDir), jwtSecretSet: !!str(s.jwtSecret) },
      // 卸载后亮「清扫残余」：官方卸载器必留残余（DSH-Desktop 的 officeCleanupOffered 同款，
      // 这里持久在 plugin-settings.json，刷新/重开页面后仍可见，直到清扫成功才清掉）
      cleanupOffered: cleanupOffered || leftoverPresent,
      leftoverDirs,
      workspaceDir: workspaceDirOf(s),
      installerCache: cache,
      picker: pickerCapabilityKind(ctx),
    }
  }

  // ---- 任务器（同一时刻一个任务，行滚动保留 200 行） ----

  const tasks = { seq: 0, current: null, last: null }
  const pushTaskLine = (entry, line) => { entry.lines.push(String(line)); if (entry.lines.length > 200) entry.lines.shift() }

  function startTask(kind, work) {
    if (tasks.current) return { ok: false, error: `已有任务在运行（${tasks.current.kind}），请等它结束`, jobId: tasks.current.id }
    const entry = { id: ++tasks.seq, kind, status: 'running', lines: [], startedAt: new Date().toISOString(), endedAt: null, exitCode: null }
    tasks.current = entry
    ;(async () => {
      const append = (line) => pushTaskLine(entry, line)
      try {
        await work(append)
        if (entry.status === 'running') { entry.status = 'done'; entry.exitCode = 0 }
      } catch (e) {
        entry.status = 'failed'
        entry.exitCode = -1
        append(`失败：${String(e?.message ?? e)}`)
        logRaw('ERROR', `任务失败（${kind}）：${e?.message ?? e}`)
      } finally {
        entry.endedAt = new Date().toISOString()
        if (tasks.current === entry) { tasks.last = entry; tasks.current = null }
      }
    })()
    return { ok: true, jobId: entry.id }
  }

  function startInstallJob() {
    return startTask('install', async (line) => {
      const s = getSettings()
      const targetDir = validateOfficeInstallDir(str(s.installDir))
      line(`安装 OnlyOffice Document Server（安装位置：${targetDir || '官方默认'}）…`)
      const res = await installOnlyOffice({
        targetDir, docserverPort: docserverPortOf(s), docPort: docPortOf(s),
        cacheRoot: str(config.installerCacheDir) || undefined,
        log: (m) => { line(m); logRaw('INFO', m) },
      })
      const next = { ...s, installDir: res.installDir || targetDir, jwtSecret: res.secret,
        docserverUrl: res.docserverUrl, docserverPort: res.docserverPort, docPort: res.docPort,
        cleanupOffered: false, installedByPlugin: true }
      saveSettings(settingsDir, next)
      await reloadBridge('安装完成')
      line(`完成 —— OnlyOffice ${res.version} 已安装（${res.docserverUrl}），6 个 office_* 工具已注册`)
    })
  }

  function startUninstallJob() {
    return startTask('uninstall', async (line) => {
      const s = getSettings()
      const res = await uninstallOnlyOffice({ log: (m) => { line(m); logRaw('INFO', m) } })
      for (const n of res.notes) line(n)
      // 卸载成功 = 官方卸载器必留残余（~33MB + %ProgramData%\ONLYOFFICE）→ 亮出「清扫残余」。
      // 与 DSH-Desktop 的 officeCleanupOffered 同款（那边只在会话内；这里持久到设置文件）。
      saveSettings(settingsDir, {
        ...s, jwtSecret: '', docserverUrl: '',
        ...(res.installDir ? { installDir: res.installDir } : {}),
        cleanupOffered: res.hadInstall ? true : !!s.cleanupOffered,
      })
      await reloadBridge('卸载完成')
    })
  }

  function startCleanupJob() {
    return startTask('cleanup', async (line) => {
      const s = getSettings()
      const res = await cleanupOnlyOffice({ installDir: str(s.installDir), log: (line) })
      line(`清扫完成：${res.paths.join(' , ')}`)
      saveSettings(settingsDir, { ...s, installDir: '', cleanupOffered: false })
    })
  }

  /**
   * 插件被从 profile 移除时的自动清理（用户 2026-12-24 拍板：点插件详情页红色「卸载」
   * 就应该把 OnlyOffice 一起卸掉并清扫残余，而不是只删插件文件、把几百 MB 的
   * Document Server 留在机器上）。
   *
   * 触发点：ctx.effect 的 disposer。那一刻「依赖还在」既可能是卸载（pnpm 还没跑）
   * 也可能是停用（只动 bundles）—— 当场判断必然误杀，故延后复核：
   *   · 仍在 dependencies = 停用/重载 → 一个字节都不动；
   *   · 已不在         = 真卸载       → 跑官方卸载器 + 清扫残余 + 删设置目录。
   *
   * 为什么清理不能进入交互：卸载器与清扫都要 UAC，且要在 DSH 进程可能退出的情况下跑完。
   * 用 spawn 起一个**脱离的**自身进程（`--cleanup-on-remove`）承接，主进程立刻返回，
   * 不受 DSH 退出影响。
   */
  function scheduleUninstallCleanup() {
    // ⚠ 先同步把运行器复制到设置目录 —— dispose 发生在 `pnpm remove` **之前**，
    // 包文件还在；等复核通过后包已经没了，再 spawn 包里的 index.js 会 ENOENT。
    // （1.0.2 真机验证时踩到：探测跑出 exit=1，日志里根本没有清理记录。）
    let runnerDir = ''
    try {
      runnerDir = stageCleanupRunner(settingsDir)
    } catch (e) {
      logRaw('WARN', `清理运行器复制失败：${e?.message ?? e} —— 插件移除后将无法自动卸载 OnlyOffice`)
    }

    // 复核不再等固定 20 秒（用户反馈：插件页显示「已卸载」后十几秒 UAC 才出现，
    // 这段死等很迷惑）：每 2 秒读一次 profile 清单，pnpm remove 一落盘（包从
    // dependencies 消失）就立刻开卸 —— UAC 通常在移除后几秒内出现。
    // 上限 120 秒：超时仍见依赖 = 停用（停用只动 bundles、不动 dependencies），
    // 环境原封不动；这也兜住「极慢的 pnpm」—— 最坏结果是没自动卸载，绝不会误卸。
    const started = Date.now()
    const POLL_MS = 2_000
    const MAX_MS = 120_000
    const timer = setInterval(() => {
      const finish = () => clearInterval(timer)
      try {
        const manifests = readProfileManifests(homeDir())
        // 一条清单都没读到 = 判断不了归属 → 保守不动（宁可留残留，也不误删用户环境）
        if (manifests.length === 0) {
          logRaw('WARN', `卸载复核跳过：读不到任何 profile 清单（${homeDir()}\\profiles），OnlyOffice 保持原样`)
          finish()
          return
        }
        if (manifestsStillInstall(manifests, PKG_NAME)) {
          if (Date.now() - started < MAX_MS) return // pnpm 还没落盘（或只是停用）—— 继续等
          logRaw('INFO', '卸载复核超时且依赖仍在：判定为停用/重载，OnlyOffice 保持原样')
          if (runnerDir) { try { rmSync(runnerDir, { recursive: true, force: true }) } catch { /* ignore */ } }
          finish()
          return
        }

        // 包已不在 = 真卸载
        const s = getSettings()
        // 只卸载**本插件装上的** OnlyOffice —— 用户自己装的（或用桌面端装的）不碰。
        // installedByPlugin 只有安装流水线跑成才会写。
        if (!s.installedByPlugin) {
          logRaw('INFO', '插件已从 profile 移除：OnlyOffice 不是本插件安装的，保持原样（只清理本插件自己的文件）')
          try { rmSync(settingsDir, { recursive: true, force: true }) } catch { /* 占着就留着 */ }
          finish()
          return
        }
        const instDir = str(s.installDir)
        logRaw('INFO', `插件已从 profile 移除：开始卸载 OnlyOffice 并清扫残余${instDir ? `（安装目录 ${instDir}）` : ''}`)
        spawnDetachedSelf(runnerDir, ['--cleanup-on-remove', '--install-dir', instDir], logRaw)
        finish()
      } catch (e) {
        logRaw('WARN', `卸载复核失败（不影响 DSH）：${e?.message ?? e}`)
        finish()
      }
    }, POLL_MS)
    // 不拖住进程退出（DSH 关掉时这次复核没跑成也没关系 —— 用户还能在设置页手动卸载）
    timer.unref?.()
  }

  /** 把清理运行器（index.js + lib/ + package.json）复制到设置目录，脱离包目录也能跑。 */
  function stageCleanupRunner(dir) {
    const dest = path.join(dir, '.cleanup-runner')
    rmSync(dest, { recursive: true, force: true })
    mkdirSync(path.join(dest, 'lib'), { recursive: true })
    const pkgDir = path.dirname(fileURLToPath(import.meta.url))
    copyFileSync(path.join(pkgDir, 'index.js'), path.join(dest, 'index.js'))
    copyFileSync(path.join(pkgDir, 'lib', 'office-install.js'), path.join(dest, 'lib', 'office-install.js'))
    // type: module —— 否则 .js 会被当成 CommonJS
    writeFileSync(path.join(dest, 'package.json'), JSON.stringify({ type: 'module' }, null, 2), 'utf8')
    return dest
  }

  /** 起一个脱离本进程的清理进程（从运行器副本跑，DSH 退出或包被删都不影响它）。 */
  function spawnDetachedSelf(runnerDir, args, log) {
    if (!runnerDir) {
      log('ERROR', '清理运行器未就绪 —— 请在重装插件后到设置页手动点「卸载 OnlyOffice」')
      return
    }
    const entry = path.join(runnerDir, 'index.js')
    try {
      const child = spawn(process.execPath, [entry, ...args], {
        detached: true,
        stdio: 'ignore',
        windowsHide: true,
        cwd: runnerDir,
        env: { ...process.env },
      })
      child.unref?.()
      log('INFO', `已启动后台清理进程（pid ${child.pid}）：卸载 OnlyOffice + 清扫残余（会弹 UAC）`)
    } catch (e) {
      log('ERROR', `后台清理进程启动失败：${e?.message ?? e} —— 请在设置页手动点「卸载 OnlyOffice」`)
    }
  }

  function registerRoutes() {
    const webServer = ctx.webServer
    if (!webServer || typeof webServer.register !== 'function') {
      logRaw('WARN', 'webServer 不可用：设置页路由未注册（6 个工具不受影响）')
      return () => {}
    }
    const disposers = []
    const push = (def) => { try { disposers.push(webServer.register(def)) } catch (e) { logRaw('WARN', `路由 ${def.path} 注册失败：${e.message}`) } }
    push({ kind: 'exact', path: `${BASE}/status`, handler: async (req, res) => {
      if ((req.method || 'GET').toUpperCase() !== 'GET') { sendJson(res, 405, { error: 'method not allowed' }); return }
      try { sendJson(res, 200, await buildStatus()) } catch (e) { sendJson(res, 500, { error: String(e?.message ?? e) }) }
    } })
    push({ kind: 'exact', path: `${BASE}/job`, handler: (_req, res) => sendJson(res, 200, { job: tasks.current ?? tasks.last ?? null }) })
    push({ kind: 'exact', path: `${BASE}/install`, handler: (req, res) => { if (!guardPost(req, res)) return; sendJson(res, 202, startInstallJob()) } })
    push({ kind: 'exact', path: `${BASE}/uninstall`, handler: (req, res) => { if (!guardPost(req, res)) return; sendJson(res, 202, startUninstallJob()) } })
    push({ kind: 'exact', path: `${BASE}/cleanup`, handler: (req, res) => { if (!guardPost(req, res)) return; sendJson(res, 202, startCleanupJob()) } })
    push({ kind: 'exact', path: `${BASE}/install-dir`, handler: async (req, res) => {
      if (!guardPost(req, res)) return
      let dir = ''
      try {
        const chunks = []
        for await (const c of req) chunks.push(c)
        const body = JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}')
        dir = String(body.dir ?? '')
      } catch { sendJson(res, 400, { ok: false, error: '请求体必须是 JSON，如 {"dir": "D:\\\\Programs\\\\ONLYOFFICE\\\\DocumentServer"}' }); return }
      try {
        const norm = validateOfficeInstallDir(dir)
        const s = getSettings(); s.installDir = norm; saveSettings(settingsDir, s)
        sendJson(res, 200, { ok: true, dir: norm })
      } catch (e) { sendJson(res, 400, { ok: false, error: String(e?.message ?? e) }) }
    } })
    push({ kind: 'exact', path: `${BASE}/pick-dir`, handler: async (req, res) => {
      if (!guardPost(req, res)) return
      const cap = getDirectoryPickerCapability(ctx)
      if (!cap || cap.kind !== 'native' || typeof cap.pick !== 'function') {
        sendJson(res, 501, { error: '当前宿主没有可用的系统目录选择器（远程部署或最小组合）——请在输入框里手动填写路径。' })
        return
      }
      let picked
      try { picked = await cap.pick(new AbortController().signal) } catch (e) { sendJson(res, 500, { error: `打开目录选择器失败：${e?.message ?? e}` }); return }
      if (picked === null || picked === undefined) { sendJson(res, 200, { ok: true, cancelled: true }); return }
      try {
        const norm = validateOfficeInstallDir(picked)
        const s = getSettings(); s.installDir = norm; saveSettings(settingsDir, s)
        sendJson(res, 200, { ok: true, dir: norm })
      } catch (e) { sendJson(res, 400, { ok: false, error: String(e?.message ?? e) }) }
    } })
    logRaw('INFO', `设置页路由已注册：${BASE}/status、${BASE}/job、${BASE}/install、${BASE}/uninstall、${BASE}/cleanup、${BASE}/install-dir、${BASE}/pick-dir`)
    return () => { for (const d of disposers) { try { d() } catch { /* 已卸载 */ } } }
  }

  // ---- 主体 ----
  return ctx.effect(async () => {
    logRaw('INFO', `${PKG_NAME} ${PKG_VERSION} 启动：settingsDir=${settingsDir}`)
    const disposeRoutes = registerRoutes()
    await reloadBridge('启动')
    return () => {
      try { disposeRoutes() } catch { /* ignore */ }
      try { rt?.stop?.() } catch { /* ignore */ }
      rt = null
      // 插件被移出 profile 时自动卸载 OnlyOffice + 清扫残余（延时复核，见函数注释）
      scheduleUninstallCleanup()
    }
  })
}

export const inject = ['tools', 'webServer']
export default { inject, apply }

// ---------------------------------------------------------------------------
// 独立清理进程入口：node index.js --cleanup-on-remove [--install-dir <路径>]
//
// 由 scheduleUninstallCleanup 以 detached 方式拉起 —— 插件已经被移出 profile，
// 主进程随时可能退出，所以卸载器与清扫必须在自己的进程里跑完。
// 失败只写日志，不影响任何东西（用户还可以重装插件后手动点「卸载」）。
//
// 用户反馈 2026-12-25：插件页的「已卸载」只是**插件本体注销**成功（宿主几秒内就
// 显示完），用户却读成「OnlyOffice 卸掉了」。而真正的卸载要再跑两次 UAC —— 于是
// 加系统通知把这条时间线讲清楚：开始卸载时提醒「将弹两次 UAC」，两次提权都跑完
// 才报「卸载完成」。插件已不在 profile，设置页不存在了，toast 是唯一能触达用户的信号。
// ---------------------------------------------------------------------------

/**
 * Windows 系统通知。失败静默（通知只是锦上添花，日志才是事实记录）。
 *
 * 用 NotifyIcon 气球通知而不是 WinRT Toast：真机（Windows 11，powershell.exe 5.1）
 * 实测 `ToastNotificationManager::CreateToastNotifier` 对无包标识进程直接抛
 * 0x80073D54 "no package identity"（新系统收紧了借用 AUMID 的老把戏）；气球通知
 * 同机验证可用，Win10/11 上以系统通知的形式出现在操作中心。
 * 脚本里 Start-Sleep 6 秒：图标存活期间气球才显示，进程不能立刻退。
 */
function showToast(title, message) {
  try {
    const esc = (s) => String(s).replace(/'/g, "''")
    const script = [
      'Add-Type -AssemblyName System.Windows.Forms',
      'Add-Type -AssemblyName System.Drawing',
      '$ni = New-Object System.Windows.Forms.NotifyIcon',
      '$ni.Icon = [System.Drawing.SystemIcons]::Information',
      '$ni.Visible = $true',
      `$ni.ShowBalloonTip(8000, '${esc(title)}', '${esc(message)}', [System.Windows.Forms.ToolTipIcon]::Info)`,
      'Start-Sleep -Seconds 6',
      '$ni.Dispose()',
    ].join('\n')
    execFile(
      'powershell.exe',
      ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', encodePowershellCommand(script)],
      { windowsHide: true, timeout: 20_000 },
      () => {},
    )
  } catch { /* 通知失败不影响卸载本身 */ }
}

async function runCleanupOnRemove(argv) {
  const at = argv.indexOf('--install-dir')
  const installDir = at >= 0 ? str(argv[at + 1]) : ''
  const dir = resolveSettingsDir({})
  const logFile = path.join(dir, 'plugin.log')
  const log = (level, message) => {
    try {
      mkdirSync(dir, { recursive: true })
      appendFileSync(logFile, `[${new Date().toISOString()}] [${level}] ${message}\n`)
    } catch { /* 日志失败不反噬 */ }
  }
  log('INFO', `${PKG_NAME} ${PKG_VERSION} 插件已移除：开始处理 OnlyOffice${installDir ? `（安装目录 ${installDir}）` : ''}`)
  showToast('OnlyOffice 文档服务', '正在卸载 OnlyOffice：将弹两次 UAC 提权确认，请在弹窗出现时选择「是」。')

  let failed = false
  let hadInstall = false
  try {
    const res = await uninstallOnlyOffice({ log: (m) => log('INFO', m) })
    hadInstall = res.hadInstall
    for (const n of res.notes) log('INFO', n)
    if (hadInstall && !res.notes.some((n) => /已卸载/.test(n))) failed = true
  } catch (e) {
    failed = true
    log('WARN', `卸载 OnlyOffice 失败：${e?.message ?? e}`)
  }

  // 只有真的可能留下残余时才提权清扫（避免为一堆不存在的路径白弹一次 UAC）
  const programData = path.join(process.env.ProgramData || 'C:\\ProgramData', 'ONLYOFFICE')
  const leftovers = [installDir, programData].filter((p) => p && existsSync(p))
  if (leftovers.length) {
    try {
      const res = await cleanupOnlyOffice({ installDir, log: (m) => log('INFO', m) })
      log('INFO', `清扫残余完成：${res.paths.join(' , ')}`)
    } catch (e) {
      failed = true
      log('WARN', `清扫残余失败：${e?.message ?? e}`)
    }
  } else {
    log('INFO', '没有发现残余目录，跳过清扫（不弹 UAC）。')
  }

  // 设置目录最后删：插件已不在，没有谁需要它了（先把日志写完再删）。
  // 失败时留着 —— 里面还有 plugin.log 可以排查。
  if (!failed) {
    showToast('OnlyOffice 文档服务', '卸载完成：OnlyOffice 已移除，残余已清扫。')
    try { rmSync(dir, { recursive: true, force: true }) } catch { /* 有进程占着就留着，纯磁盘占用 */ }
  } else {
    showToast('OnlyOffice 文档服务', '卸载未全部完成：可重装本插件后在设置页手动卸载，详情见 plugin.log。')
  }
  return failed ? 1 : 0
}

if (process.argv.includes('--cleanup-on-remove')) {
  runCleanupOnRemove(process.argv).then(
    (code) => { process.exitCode = code },
    () => { process.exitCode = 1 },
  )
}

// 模块可加载性自检（DSH_ONLYOFFICE_SELFTEST=1 时跑）
if (process.env.DSH_ONLYOFFICE_SELFTEST === '1') {
  const failures = []
  if (typeof apply !== 'function') failures.push('缺少 export apply')
  if (!Array.isArray(inject) || !inject.includes('tools')) failures.push("inject 必须含 'tools'")
  if (!inject.includes('webServer')) failures.push("inject 必须含 'webServer'")
  if (failures.length) {
    console.error('[dsh-onlyoffice] 自检失败:\n  ' + failures.join('\n  '))
    process.exitCode = 1
  } else {
    console.log('[dsh-onlyoffice] 自检通过：模块可加载、插件契约完整')
  }
}
