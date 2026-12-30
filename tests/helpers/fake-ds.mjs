// tests/helpers/fake-ds.mjs —— 可复用的假 Document Server（真 HTTP，只绑 127.0.0.1:0）
//
// 只模拟生产代码实际调用的端点（以 index.js 为准）：
//   GET  /healthcheck           → 200 text/plain "true"（可切不健康：503 "false"）
//   POST /command               → 读 JSON {c,key,token}，默认回 200 {"key":…,"error":0}（可设 error）
//   GET  /saved/<id>            → publish(bytes) 发布的保存内容
//   POST /converter             → 回 {error:0, fileUrl: <本实例可下载的 URL>}（可设 error / 输出内容）
//   GET  /files/<id>[/<name>]   → converter 产出的可下载文件
// 未知路径 / 错误方法 → 404 JSON。绝不打印 token / 密钥；不访问真实 DS 或任何固定端口。
//
// 用法：
//   const ds = await startFakeDs({ healthy: true, commandError: 0 })
//   const url = ds.publish(Buffer.from('SAVED-BYTES'))
//   ds.requests / ds.setHealthy(false) / ds.setCommandError(4) / ds.setConverterError(-3) / ds.stop()

import { randomBytes } from 'node:crypto'
import http from 'node:http'

const MAX_BODY = 8 * 1024 * 1024

/**
 * 启动一个独立的假 Document Server 实例。
 * @param {{ healthy?: boolean, commandError?: number, converterError?: number, converterOutput?: Buffer|string|((json:object)=>Buffer|string) }} [options]
 */
export async function startFakeDs(options = {}) {
  const state = {
    healthy: options.healthy !== false,
    commandError: typeof options.commandError === 'number' && Number.isFinite(options.commandError) ? options.commandError : 0,
    converterError: typeof options.converterError === 'number' && Number.isFinite(options.converterError) ? options.converterError : 0,
    converterOutput: options.converterOutput,
  }
  /** @type {Array<{ at:number, method:string, path:string, search:string, url:string, headers:object, rawBody:Buffer, bytes:number, text:string, json:any }>} */
  const requests = []
  /** @type {Map<string, { bytes: Buffer, name: string }>} */
  const blobs = new Map()
  let nextId = 1
  let actualPort = 0
  let closingPromise = null

  const baseUrl = () => `http://127.0.0.1:${actualPort}`

  function send(res, status, type, body) {
    const buf = Buffer.isBuffer(body) ? body : Buffer.from(String(body), 'utf8')
    if (res.writableEnded) return
    try {
      res.writeHead(status, { 'Content-Type': type, 'Content-Length': buf.length, 'Cache-Control': 'no-store' })
      res.end(buf)
    } catch { try { res.destroy() } catch { /* ignore */ } }
  }
  const sendJson = (res, status, obj) => send(res, status, 'application/json; charset=utf-8', JSON.stringify(obj))

  function storeBlob(bytes, name) {
    const id = String(nextId++)
    const buf = Buffer.isBuffer(bytes) ? Buffer.from(bytes) : Buffer.from(bytes === undefined || bytes === null ? '' : String(bytes), 'utf8')
    blobs.set(id, { bytes: buf, name: String(name || 'file.bin').replace(/[^\w.-]/g, '_') })
    return id
  }

  function route(req, res, u, rec) {
    const pathname = u.pathname
    const method = req.method || 'GET'
    // GET /healthcheck
    if (method === 'GET' && pathname === '/healthcheck') {
      if (state.healthy) send(res, 200, 'text/plain; charset=utf-8', 'true')
      else send(res, 503, 'text/plain; charset=utf-8', 'false')
      return
    }
    // POST /command —— 生产 office_forcesave 走这里（不是 /coauthoring/CommandService.ashx）
    if (method === 'POST' && pathname === '/command') {
      const body = rec.json && typeof rec.json === 'object' ? rec.json : {}
      sendJson(res, 200, { key: body.key === undefined ? null : body.key, error: state.commandError })
      return
    }
    // POST /converter —— 生产 office_convert 走这里
    if (method === 'POST' && pathname === '/converter') {
      const body = rec.json && typeof rec.json === 'object' ? rec.json : {}
      if (state.converterError) { sendJson(res, 200, { error: state.converterError }); return }
      let out = state.converterOutput
      if (typeof out === 'function') out = out(body)
      if (out === undefined || out === null) out = Buffer.from(`CONVERTED-CONTENT:${String(body.filetype || '')}->${String(body.outputtype || '')}`, 'utf8')
      const outExt = String(body.outputtype || 'bin').replace(/[^\w.-]/g, '') || 'bin'
      const id = storeBlob(out, `${String(body.title || 'output').replace(/\.[^.]+$/, '')}.${outExt}`)
      sendJson(res, 200, { error: 0, fileUrl: `${baseUrl()}/files/${id}/${blobs.get(id).name}` })
      return
    }
    // GET /saved/<id>[/<name>] — publish() 发布的保存内容
    if (method === 'GET' && pathname.startsWith('/saved/')) {
      const id = pathname.slice('/saved/'.length).split('/')[0]
      const blob = blobs.get(id)
      if (!blob) { sendJson(res, 404, { error: 'saved content not found' }); return }
      send(res, 200, 'application/octet-stream', blob.bytes)
      return
    }
    // GET /files/<id>[/<name>] — converter 产出
    if (method === 'GET' && pathname.startsWith('/files/')) {
      const id = pathname.slice('/files/'.length).split('/')[0]
      const blob = blobs.get(id)
      if (!blob) { sendJson(res, 404, { error: 'file not found' }); return }
      send(res, 200, 'application/octet-stream', blob.bytes)
      return
    }
    sendJson(res, 404, { error: 'not found', path: pathname })
  }

  const server = http.createServer((req, res) => {
    const chunks = []
    let tooBig = false
    let size = 0
    req.on('data', (c) => {
      size += c.length
      if (size > MAX_BODY) { tooBig = true; return }
      chunks.push(c)
    })
    req.on('error', () => { /* 客户端中断，不挂住 */ })
    req.on('end', () => {
      try {
        if (tooBig) { sendJson(res, 413, { error: 'body too large' }); return }
        const raw = Buffer.concat(chunks)
        const text = raw.toString('utf8')
        let json = null
        if (text.trim()) { try { json = JSON.parse(text) } catch { json = null } }
        const u = new URL(req.url || '/', 'http://127.0.0.1')
        const rec = { at: Date.now(), method: req.method || 'GET', path: u.pathname, search: u.search, url: req.url || '/', headers: req.headers, rawBody: raw, bytes: raw.length, text, json }
        requests.push(rec)
        route(req, res, u, rec)
      } catch (e) {
        sendJson(res, 500, { error: String(e?.message || e) })
      }
    })
  })
  server.on('clientError', (_err, socket) => { try { socket.destroy() } catch { /* ignore */ } })

  await new Promise((resolve, reject) => {
    const onErr = (e) => { server.removeListener('listening', onUp); reject(e) }
    const onUp = () => { server.removeListener('error', onErr); actualPort = server.address().port; resolve() }
    server.once('error', onErr)
    server.once('listening', onUp)
    server.listen(0, '127.0.0.1')
  })

  return {
    url: baseUrl(),
    port: actualPort,
    requests,
    /** 发布一份保存内容，返回可被回调 url 使用的绝对地址。 */
    publish(bytes, name) {
      const id = storeBlob(bytes, name || `saved-${nextId}`)
      return `${baseUrl()}/saved/${id}`
    },
    /** 切换健康检查结果。 */
    setHealthy(v) { state.healthy = !!v },
    /** 设置 POST /command 返回的 error（0 = 成功）。 */
    setCommandError(n) { state.commandError = typeof n === 'number' && Number.isFinite(n) ? n : 0 },
    /** 设置 POST /converter 返回的 error（0 = 成功）。 */
    setConverterError(n) { state.converterError = typeof n === 'number' && Number.isFinite(n) ? n : 0 },
    /** 设置 POST /converter 的输出（Buffer | string | (requestJson)=>Buffer|string）。 */
    setConverterOutput(v) { state.converterOutput = v },
    /** 清空请求记录（不断开连接）。 */
    clearRequests() { requests.length = 0 },
    /** 幂等关闭；断开 keep-alive 连接并等 server 真正关闭。 */
    stop() {
      if (closingPromise) return closingPromise
      closingPromise = new Promise((resolve) => {
        try {
          server.close(() => resolve())
        } catch { resolve() }
        try { server.closeAllConnections?.() } catch { /* ignore */ }
        try { server.closeIdleConnections?.() } catch { /* ignore */ }
      })
      return closingPromise
    },
  }
}

/** 供不关心返回值命名的调用方：生成一个无意义但唯一的标签（不参与业务）。 */
export function fakeDsTag() {
  return randomBytes(4).toString('hex')
}
