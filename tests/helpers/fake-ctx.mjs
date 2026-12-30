// tests/helpers/fake-ctx.mjs —— 极简 Cordis 风格 Context + 真实 apply() 桥接控制器 + 测试 HTTP/临时目录工具
//
// 设计：
//   · createFakeCtx 只提供真实 index.js 的 apply() 会碰到的字段（logger/tools/webServer/effect/reflect），
//     不是第三方 Cordis；测试走公共缝：真实 apply()、真实 HTTP 路由、ctx.tools.register 的 spec.execute()、落盘文件。
//   · startOfficeBridge 调真实 apply(ctx, config)，自动挑空闲 docPort，轮询 GET /status 确认监听；
//     返回控制器 callTool/request/status/dispose（dispose 幂等，等桥接端口真正释放）。
//   · 每次测试的临时目录都建在 tests/.tmp-step4/ 下（makeTempRoot），不写用户目录。
//   · 启动桥接时把 process.env.DSH_HOME 指向进程级隔离空目录（保存原值；finalizeTestEnvironment() 时恢复），
//     避免插件 dispose 时 scheduleUninstallCleanup 的 2s 轮询去读真实的 ~/.dsh。
//   · import 本模块不启动任何 server、不改环境变量。

import { randomBytes } from 'node:crypto'
import { existsSync, mkdirSync, readdirSync, rmSync } from 'node:fs'
import http from 'node:http'
import net from 'node:net'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const HELPERS_DIR = path.dirname(fileURLToPath(import.meta.url))
export const TESTS_DIR = path.resolve(HELPERS_DIR, '..')
export const TMP_BASE = path.join(TESTS_DIR, '.tmp-step4')

// ---------------------------------------------------------------------------
// 基础工具
// ---------------------------------------------------------------------------

export const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms))

/** 轮询 fn（可为 async）直到真值；超时抛错。 */
export async function waitFor(fn, { timeout = 5000, interval = 25, label = 'condition' } = {}) {
  const start = Date.now()
  let lastErr
  while (Date.now() - start < timeout) {
    try {
      const v = await fn()
      if (v) return v
    } catch (e) { lastErr = e }
    await sleep(interval)
  }
  const suffix = lastErr ? `（最后错误：${lastErr?.message || lastErr}）` : ''
  throw new Error(`waitFor 超时（${timeout}ms）：${label}${suffix}`)
}

/** 探一个 127.0.0.1 上的空闲端口（listen(0) → 取端口 → 关闭）。 */
export function freePort() {
  return new Promise((resolve, reject) => {
    const s = net.createServer()
    s.once('error', reject)
    s.listen(0, '127.0.0.1', () => {
      const { port } = s.address()
      s.close((err) => (err ? reject(err) : resolve(port)))
    })
  })
}

/** 端口当前是否可被重新监听（true = 没有进程监听/占用）。 */
export function isPortFree(port) {
  return new Promise((resolve) => {
    const s = net.createServer()
    s.once('error', () => resolve(false))
    s.listen(port, '127.0.0.1', () => s.close(() => resolve(true)))
  })
}

/** 发一次真实 HTTP 请求到 127.0.0.1:<port>；返回 {status, headers, text, json, buffer}。 */
export function request(port, method, pathname, { headers = {}, body, timeout = 10000 } = {}) {
  return new Promise((resolve, reject) => {
    let payload = null
    if (body !== undefined && body !== null) payload = Buffer.isBuffer(body) ? body : Buffer.from(typeof body === 'string' ? body : JSON.stringify(body), 'utf8')
    const h = { ...headers }
    if (payload) h['Content-Length'] = String(payload.length)
    const req = http.request({ host: '127.0.0.1', port, method, path: pathname, headers: h }, (res) => {
      const chunks = []
      res.on('data', (c) => chunks.push(c))
      res.on('error', reject)
      res.on('end', () => {
        const buffer = Buffer.concat(chunks)
        const text = buffer.toString('utf8')
        let json = null
        try { json = JSON.parse(text) } catch { /* 非 JSON */ }
        resolve({ status: res.statusCode, headers: res.headers, text, json, buffer })
      })
    })
    req.on('error', reject)
    req.setTimeout(timeout, () => { req.destroy(new Error(`request 超时（${timeout}ms）：${method} ${pathname}`)) })
    if (payload) req.write(payload)
    req.end()
  })
}

/**
 * 向桥接端口 POST 一条保存回调。token 可选：
 *   bearer=true（默认）→ Authorization: Bearer <token>；bearer=false → 原始 Authorization: <token>；
 *   不传 token → 不带 Authorization（body.token 形态由 bodyObj 自带）。
 */
export function postCallback(port, docId, { token, bodyObj, headers = {}, bearer = true } = {}) {
  const h = { 'Content-Type': 'application/json', ...headers }
  if (token !== undefined) h.Authorization = bearer ? `Bearer ${token}` : token
  return request(port, 'POST', `/callback/${docId}`, { headers: h, body: JSON.stringify(bodyObj ?? {}) })
}

// ---------------------------------------------------------------------------
// 临时目录（全部在 tests/.tmp-step4 下）
// ---------------------------------------------------------------------------

let tmpCounter = 0

/** 建一个本用例专属的临时根目录：tests/.tmp-step4/<label>-<pid>-<n>-<rand>。 */
export function makeTempRoot(label = 'case') {
  mkdirSync(TMP_BASE, { recursive: true })
  tmpCounter += 1
  const safe = String(label).replace(/[^\w.-]/g, '_').slice(0, 40) || 'case'
  const dir = path.join(TMP_BASE, `${safe}-${process.pid}-${tmpCounter}-${randomBytes(3).toString('hex')}`)
  mkdirSync(dir, { recursive: true })
  return dir
}

/** 删除 makeTempRoot 建的目录（只允许 TMP_BASE 之内）；删不干净就抛错，不静默吞。 */
export function removeTempRoot(dir) {
  if (typeof dir !== 'string' || !dir) throw new Error('removeTempRoot: dir 不能为空')
  const resolved = path.resolve(dir)
  if (resolved !== TMP_BASE && !resolved.startsWith(TMP_BASE + path.sep)) throw new Error(`removeTempRoot 拒绝删除测试目录之外的路径：${resolved}`)
  if (!existsSync(resolved)) return
  try { rmSync(resolved, { recursive: true, force: true, maxRetries: 8, retryDelay: 60 }) } catch { /* 再查一次是否存在 */ }
  if (existsSync(resolved)) throw new Error(`临时目录未能删除：${resolved}`)
}

// ---------------------------------------------------------------------------
// DSH_HOME 隔离（进程级；只在启动桥接时设置，finalizeTestEnvironment 恢复）
// ---------------------------------------------------------------------------

let isolatedDshHome = ''
let savedDshHome = null // { wasSet: boolean, value: string|undefined }
let lastDisposeAt = 0

function ensureIsolatedDshHome() {
  if (isolatedDshHome && process.env.DSH_HOME === isolatedDshHome) return isolatedDshHome
  if (!savedDshHome) savedDshHome = { wasSet: Object.prototype.hasOwnProperty.call(process.env, 'DSH_HOME'), value: process.env.DSH_HOME }
  mkdirSync(TMP_BASE, { recursive: true })
  isolatedDshHome = path.join(TMP_BASE, `.dsh-home-${process.pid}-${randomBytes(3).toString('hex')}`)
  mkdirSync(isolatedDshHome, { recursive: true })
  process.env.DSH_HOME = isolatedDshHome
  return isolatedDshHome
}

/**
 * 测试全部结束后调用（run.mjs 的顶层 after）：等插件 dispose 时挂的 2s「卸载复核」轮询触发完
 * （它们此时读到的 DSH_HOME 是隔离空目录 → 自行结束，不碰真实 ~/.dsh），再恢复 DSH_HOME 并移除隔离目录。
 * TMP_BASE 里若还有未清理的用例目录会抛错（让清理失败可见）。
 */
export async function finalizeTestEnvironment() {
  if (lastDisposeAt > 0) {
    const wait = Math.max(0, 2200 - (Date.now() - lastDisposeAt))
    if (wait > 0) await sleep(wait)
  }
  if (isolatedDshHome && existsSync(isolatedDshHome)) {
    try { rmSync(isolatedDshHome, { recursive: true, force: true, maxRetries: 8, retryDelay: 60 }) } catch { /* 下面检查 */ }
    if (existsSync(isolatedDshHome)) throw new Error(`隔离 DSH_HOME 未能删除：${isolatedDshHome}`)
  }
  if (savedDshHome) {
    if (savedDshHome.wasSet) process.env.DSH_HOME = savedDshHome.value
    else delete process.env.DSH_HOME
    savedDshHome = null
  }
  isolatedDshHome = ''
  if (existsSync(TMP_BASE)) {
    const left = readdirSync(TMP_BASE)
    if (left.length === 0) rmSync(TMP_BASE, { recursive: true, force: true })
    else throw new Error(`临时目录未清理干净：${TMP_BASE} 仍有 ${left.join(', ')}`)
  }
}

// ---------------------------------------------------------------------------
// 假 Context
// ---------------------------------------------------------------------------

/**
 * 极简 Context：logger.info/warn/error/debug、tools.register、webServer.register、effect、reflect.get。
 * @param {{ logs?: string[] }} [options] logs 传入则直接写入该数组（字符串形如 "WARN [dsh-onlyoffice] …"）。
 */
export function createFakeCtx({ logs } = {}) {
  const logLines = Array.isArray(logs) ? logs : []
  const logEntries = []
  const push = (level, message) => {
    const msg = String(message)
    logLines.push(`${level.toUpperCase()} ${msg}`)
    logEntries.push({ level, message: msg })
  }
  const toolSpecs = []
  const routeDefs = []
  const effects = []
  const ctx = {
    logger: {
      info: (m) => push('info', m),
      warn: (m) => push('warn', m),
      error: (m) => push('error', m),
      debug: (m) => push('debug', m),
    },
    tools: { register: (spec) => { toolSpecs.push(spec); return () => { /* 记录保留；spec 已卸载由 rt.stop 负责 */ } } },
    webServer: { register: (def) => { routeDefs.push(def); return () => { /* 记录保留 */ } } },
    reflect: { get: () => undefined },
    effect: (fn) => {
      let promise
      try { promise = Promise.resolve(fn()) } catch (e) { promise = Promise.reject(e) }
      effects.push(promise)
      // 返回可调用的 disposer（Cordis 的 effect 也返回 disposer 句柄；apply() 把它返回给调用方）
      const dispose = () => promise.then((c) => (typeof c === 'function' ? c() : undefined))
      return dispose
    },
  }
  ctx._logs = logLines
  ctx._logEntries = logEntries
  ctx._tools = toolSpecs
  ctx._routes = routeDefs
  ctx._effects = effects
  ctx._dispose = async () => {
    const errors = []
    for (const p of effects) {
      try {
        const c = await p
        if (typeof c === 'function') await c()
      } catch (e) { errors.push(e) }
    }
    if (errors.length) throw new AggregateError(errors, `fake ctx dispose 失败：${errors.map((e) => e?.message || e).join('；')}`)
  }
  return ctx
}

// ---------------------------------------------------------------------------
// 真实桥接控制器
// ---------------------------------------------------------------------------

let pluginModulePromise = null
function loadPlugin() {
  if (!pluginModulePromise) pluginModulePromise = import('../../index.js')
  return pluginModulePromise
}

/**
 * 用真实 apply(ctx, config) 起一个属于本测试的桥接实例。
 *
 * @param {{
 *   jwtSecret?: string, docserverUrl: string, settingsDir?: string, workspaceDir?: string,
 *   docPort?: number, docport?: number, callbackAuth?: string, maxAutoSnapshots?: number,
 *   logs?: string[], apply?: Function
 * }} options
 * @returns {Promise<{
 *   ctx: object, logs: string[], logEntries: Array<{level:string,message:string}>,
 *   port: number, baseUrl: string, settingsDir: string, workspaceDir: string,
 *   tools: object[], routes: object[],
 *   callTool(name: string, args?: object): Promise<any>,
 *   request(method: string, pathname: string, opts?: object): Promise<any>,
 *   status(): Promise<any>,
 *   dispose(): Promise<void>
 * }>}
 */
export async function startOfficeBridge(options = {}) {
  if (!options || typeof options !== 'object') throw new Error('startOfficeBridge: options 不能为空')
  if (typeof options.docserverUrl !== 'string' || !options.docserverUrl) throw new Error('startOfficeBridge: 必须传 docserverUrl')

  // 端口：未指定（或 0）→ 自己探一个空闲端口；绝不把 0 传给 apply（会退回默认 3310）
  let port = options.docPort ?? options.docport
  if (!port) port = await freePort()
  if (!Number.isInteger(Number(port)) || Number(port) <= 0) throw new Error(`startOfficeBridge: 非法 docPort ${JSON.stringify(port)}`)
  port = Number(port)

  const ownedRoot = options.settingsDir ? null : makeTempRoot('bridge')
  const settingsDir = options.settingsDir ? path.resolve(options.settingsDir) : path.join(ownedRoot, 'settings')
  const workspaceDir = options.workspaceDir ? path.resolve(options.workspaceDir) : (ownedRoot ? path.join(ownedRoot, 'docs') : path.join(path.dirname(settingsDir), 'docs'))
  mkdirSync(settingsDir, { recursive: true })
  mkdirSync(workspaceDir, { recursive: true })

  ensureIsolatedDshHome()

  const logs = Array.isArray(options.logs) ? options.logs : []
  const ctx = createFakeCtx({ logs })
  const config = { jwtSecret: options.jwtSecret, docserverUrl: options.docserverUrl, settingsDir, workspaceDir, docPort: port }
  if (options.callbackAuth !== undefined) config.callbackAuth = options.callbackAuth
  if (options.maxAutoSnapshots !== undefined) config.maxAutoSnapshots = options.maxAutoSnapshots

  const cleanupAfterFailure = async () => {
    try { await ctx._dispose() } catch { /* ignore */ }
    try { await waitFor(() => isPortFree(port), { timeout: 2500, interval: 25, label: `端口 ${port} 释放（启动失败清理）` }) } catch { /* ignore */ }
    if (ownedRoot) { try { removeTempRoot(ownedRoot) } catch { /* ignore */ } }
  }

  let apply = options.apply
  if (!apply) apply = (await loadPlugin()).apply
  try {
    apply(ctx, config)
    await ctx._effects[0]
    await waitFor(async () => {
      try {
        const r = await request(port, 'GET', '/status', { timeout: 1500 })
        return r.status === 200 && r.json && r.json.docPort === port && typeof r.json.docserverHealthy === 'boolean'
      } catch { return false }
    }, { timeout: 6000, interval: 40, label: `桥接 127.0.0.1:${port} /status 就绪` })
  } catch (e) {
    await cleanupAfterFailure()
    const tail = logs.slice(-8).join('\n')
    const err = new Error(`startOfficeBridge 启动失败（port=${port}）：${e?.message || e}${tail ? `\n最近日志：\n${tail}` : ''}`)
    err.cause = e
    throw err
  }

  // 确认最终监听的端口就是选的端口（被占用时生产会顺延，测试必须知道真实端口）
  const first = await request(port, 'GET', '/status', { timeout: 2000 })
  const actualPort = first?.json?.docPort
  if (first?.status !== 200 || actualPort !== port) {
    await cleanupAfterFailure()
    throw new Error(`桥接没有监听在预期端口 ${port}（/status 报告 docPort=${actualPort}）`)
  }

  let disposePromise = null
  const controller = {
    ctx,
    logs,
    logEntries: ctx._logEntries,
    port,
    baseUrl: `http://127.0.0.1:${port}`,
    settingsDir,
    workspaceDir,
    tools: ctx._tools,
    routes: ctx._routes,
    get toolNames() { return ctx._tools.map((t) => t.name) },
    /** 调注册出的工具 spec.execute(args)；找不到工具给出明确错误；execute 的 reject 原样抛出。 */
    callTool(name, args = {}) {
      const spec = ctx._tools.find((t) => t.name === name)
      if (!spec) return Promise.reject(new Error(`工具未注册：${name}（已注册：${ctx._tools.map((t) => t.name).join(', ') || '无'}）`))
      return Promise.resolve().then(() => spec.execute(args || {}))
    },
    /** 向桥接端口发真实 HTTP 请求。 */
    request(method, pathname, opts) { return request(port, method, pathname, opts) },
    /** GET /status 的完整响应对象 {status, json, …}。 */
    status() { return request(port, 'GET', '/status', { timeout: 5000 }) },
    /**
     * 幂等 dispose：等 apply 的 effect 清理函数（→ rt.stop()）执行完，再轮询确认端口不再可监听；
     * 若本控制器自建了临时根目录则一并删除。失败会抛错（不静默吞）。
     */
    dispose() {
      if (disposePromise) return disposePromise
      disposePromise = (async () => {
        const errors = []
        try { await ctx._dispose() } catch (e) { errors.push(e) }
        try { await waitFor(() => isPortFree(port), { timeout: 5000, interval: 30, label: `端口 ${port} 释放` }) } catch (e) { errors.push(e) }
        lastDisposeAt = Date.now()
        if (ownedRoot) { try { removeTempRoot(ownedRoot) } catch (e) { errors.push(e) } }
        if (errors.length) throw new AggregateError(errors, `桥接 dispose 失败：${errors.map((e) => e?.message || e).join('；')}`)
      })()
      return disposePromise
    },
    async [Symbol.asyncDispose]() { await controller.dispose() },
  }
  return controller
}

/** 测试里常用于「等一小段，使时间戳严格递增」。 */
export function tick(ms = 12) { return sleep(ms) }
