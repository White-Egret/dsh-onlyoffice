// dsh-OnlyOffice 1.1.0 Step 2 动态自检（真实起服务，零依赖；单进程）
//
// 钉住本步：
//   · 编辑会话 key = 每次 open / 再次渲染新生成的 32 位小写 hex 随机值；旧 key 立即失效（stale key 不写盘不下载）；
//   · 同一会话内保存（status 2/6）不换 key（generation 不变），同 key 多次保存都能过；
//   · 会话持久化 <settingsDir>/doc-sessions.json（原子写、白名单、不含 secret/token）；重启后恢复，旧 key 回调仍可写盘；
//   · 从未登记的 docId 仍走 unknown document；坏 doc-sessions.json 启动不崩且 warn；
//   · office_open 返回 key/generation；office_status.registered 带 key/generation/savedAt/lastStatus（无 opens）；
//     /docs 保留旧字段并加 key/generation/lastStatus；/open /upload 也回 key；office_forcesave 带签名打到（假）DS；
//   · verifyJwt：数值 exp 过期（60 s 容差外）→ 拒；容差内/未来/缺省/非数值 → 过。
//
// 跑：node tests/selftest-step2.mjs
import assert from 'node:assert'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import http from 'node:http'
import net from 'node:net'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const tmpRoot = path.join(here, '.tmp-step2')
rmSync(tmpRoot, { recursive: true, force: true })
mkdirSync(tmpRoot, { recursive: true })
process.env.DSH_HOME = path.join(tmpRoot, 'home')

const mod = await import('../index.js')
const { apply, signJwt, verifyJwt } = mod
const store = await import('../lib/session-store.js')
const { loadSessions, saveSessions, newSessionKey, SESSIONS_FILE, SESSIONS_VERSION } = store

const SECRET = 'test-secret-step2'
const ORIGINAL = Buffer.from('ORIGINAL-BYTES-STEP2-0123456789-must-survive-forged-and-stale')
const SAVED = Buffer.from('NEW-SAVED-BYTE-CONTENT-v1')
const SAVED2 = Buffer.from('NEW-SAVED-BYTE-CONTENT-v2-second-save')
const docIdOf = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)
const HEX32 = /^[0-9a-f]{32}$/

let passed = 0
async function check(name, fn) {
  try {
    await fn()
    passed += 1
    console.log(`ok ${passed} - ${name}`)
  } catch (e) {
    console.error(`FAIL - ${name}: ${e?.stack || e}`)
    throw e
  }
}

// ---- 低层 HTTP 工具 ----
function freePort() {
  return new Promise((resolve, reject) => {
    const s = net.createServer()
    s.once('error', reject)
    s.listen(0, '127.0.0.1', () => { const { port } = s.address(); s.close(() => resolve(port)) })
  })
}
function request(port, method, pathname, { headers = {}, body } = {}) {
  return new Promise((resolve, reject) => {
    const payload = body === undefined ? null : Buffer.from(body)
    const h = { ...headers }
    if (payload) h['Content-Length'] = String(payload.length)
    const req = http.request({ host: '127.0.0.1', port, method, path: pathname, headers: h }, (res) => {
      const chunks = []
      res.on('data', (c) => chunks.push(c))
      res.on('end', () => {
        const text = Buffer.concat(chunks).toString('utf8')
        let json = null
        try { json = JSON.parse(text) } catch { /* 非 JSON */ }
        resolve({ status: res.statusCode, headers: res.headers, text, json })
      })
    })
    req.on('error', reject)
    req.setTimeout(20_000, () => req.destroy(new Error('request timeout')))
    if (payload) req.write(payload)
    req.end()
  })
}
const tokensSeen = [] // 只留内存用于「不得泄露」扫描
const postCallback = (port, docId, { token, bodyObj, headers = {} } = {}) => {
  const h = { 'Content-Type': 'application/json', ...headers }
  const body = JSON.stringify(bodyObj ?? {})
  if (token !== undefined) { h.Authorization = `Bearer ${token}`; tokensSeen.push(token) }
  return request(port, 'POST', `/callback/${docId}`, { headers: h, body })
}
const signedToken = (payload) => { const t = signJwt(SECRET, payload); tokensSeen.push(t); return t }
const cbSigned = (port, docId, payload) => postCallback(port, docId, { token: signedToken(payload) })

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
async function waitFor(fn, ms = 5000, step = 50) {
  const start = Date.now()
  let lastErr
  while (Date.now() - start < ms) {
    try { const v = await fn(); if (v) return v } catch (e) { lastErr = e }
    await sleep(step)
  }
  throw lastErr || new Error('waitFor timed out')
}
const waitListening = (port) => waitFor(async () => {
  try { const r = await request(port, 'GET', '/status'); return r.status === 200 } catch { return false }
}, 5000)

function makeCtx(logs) {
  const tools = []
  const routes = []
  const disposers = []
  const ctx = {
    logger: { info: (s) => logs.push(`INFO ${s}`), warn: (s) => logs.push(`WARN ${s}`), error: (s) => logs.push(`ERROR ${s}`) },
    tools: { register: (spec) => { tools.push(spec); return () => {} } },
    webServer: { register: (def) => { routes.push(def); return () => {} } },
    reflect: { get: () => undefined },
    effect: (fn) => { let r = fn(); disposers.push(r); return async () => { const c = await r; if (typeof c === 'function') await c() } },
  }
  ctx._effects = disposers
  ctx._tools = tools
  ctx._routes = routes
  ctx._dispose = async () => {
    for (const d of disposers) {
      try { const c = await d; if (typeof c === 'function') await c() } catch { /* ignore */ }
    }
  }
  return ctx
}
const toolOf = (ctx, name) => {
  const spec = ctx._tools.find((t) => t.name === name)
  assert.ok(spec, `应注册工具 ${name}`)
  return spec
}

// ---- 假保存源：/saved-v1 回 SAVED，/saved-v2 回 SAVED2；记录请求次数 ----
let fetchHits = 0
const fakeSource = http.createServer((req, res) => {
  fetchHits += 1
  const body = String(req.url || '').includes('v2') ? SAVED2 : SAVED
  res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': body.length })
  res.end(body)
})
await new Promise((resolve) => fakeSource.listen(0, '127.0.0.1', resolve))
const FAKE_V1 = `http://127.0.0.1:${fakeSource.address().port}/saved-v1`
const FAKE_V2 = `http://127.0.0.1:${fakeSource.address().port}/saved-v2`

// ---- 假 Document Server：/healthcheck → true；/command 校验 {c:'forcesave',key,token} 并记录 ----
const dsCommands = []
const fakeDs = http.createServer((req, res) => {
  const chunks = []
  req.on('data', (c) => chunks.push(c))
  req.on('end', () => {
    if (req.method === 'GET' && String(req.url).startsWith('/healthcheck')) {
      res.writeHead(200, { 'Content-Type': 'text/plain' }); res.end('true'); return
    }
    if (req.method === 'POST' && String(req.url).startsWith('/command')) {
      let body = {}
      try { body = JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}') } catch { body = {} }
      const cmd = { c: body.c, key: body.key, hasToken: typeof body.token === 'string', tokenValid: verifyJwt(body.token, SECRET) !== undefined }
      dsCommands.push(cmd)
      res.writeHead(200, { 'Content-Type': 'application/json' })
      if (!cmd.tokenValid) { res.end(JSON.stringify({ error: 6 })); return }
      if (body.c !== 'forcesave') { res.end(JSON.stringify({ error: 3 })); return }
      res.end(JSON.stringify({ key: body.key, error: body.key === 'nonexistent-key' ? 4 : 0 }))
      return
    }
    res.writeHead(404); res.end('not found')
  })
})
await new Promise((resolve) => fakeDs.listen(0, '127.0.0.1', resolve))
const DS_URL = `http://127.0.0.1:${fakeDs.address().port}`

const tmpDocs = path.join(tmpRoot, 'docs')
const tmpSettings = path.join(tmpRoot, 'settings')
mkdirSync(tmpDocs, { recursive: true })
mkdirSync(tmpSettings, { recursive: true })
const probePath = path.join(tmpDocs, 'probe.docx')
const shapePath = path.join(tmpDocs, 'shape.docx')
writeFileSync(probePath, ORIGINAL)
writeFileSync(shapePath, Buffer.from('SHAPE-DOC'))
const docId = docIdOf(probePath)
const sessionsFile = path.join(tmpSettings, SESSIONS_FILE)
const lastCbFile = path.join(tmpSettings, 'last-callback.json')
const readLastCb = () => JSON.parse(readFileSync(lastCbFile, 'utf8'))
const readSessions = () => JSON.parse(readFileSync(sessionsFile, 'utf8'))
const noSavingTmp = () => readdirSync(tmpDocs).filter((n) => n.includes('.saving-'))
const keyInHtml = (html) => { const m = html.match(/"key":"([0-9a-f]+)"/); assert.ok(m, '编辑页应内嵌 "key"'); return m[1] }
const stripPort = (u, port) => u.replace(`http://127.0.0.1:${port}`, '')
const statusOf = async (ctx) => toolOf(ctx, 'office_status').execute({})
const regOf = (st, abs) => st.registered.find((d) => d.path === abs)
const docsOf = async (port) => (await request(port, 'GET', '/docs')).json.docs
const docItem = (docs, abs) => docs.find((d) => d.path === abs)

const logs1 = []
let ctx1 = null
let ctx2 = null
let port1 = 0
let port2 = 0
let failure = null
let K1, K2, K3, K4, K5

try {
  // ======================= 用例 1：session-store 纯函数 =======================
  await check('1 newSessionKey 32 位小写 hex 且互不相同；saveSessions/loadSessions 往返（Map 与普通对象）；缺文件/坏 JSON/docs 数组 → {}；白名单剥离额外字段；空 settingsDir 安全', async () => {
    const k1 = newSessionKey(); const k2 = newSessionKey()
    assert.match(k1, HEX32, 'newSessionKey 应为 32 位小写 hex')
    assert.match(k2, HEX32)
    assert.notEqual(k1, k2, '两次调用应不同')
    assert.equal(SESSIONS_FILE, 'doc-sessions.json')
    assert.equal(SESSIONS_VERSION, 1)

    const rtDir = path.join(tmpRoot, 'store-roundtrip')
    const entry = { id: 'a'.repeat(16), path: 'D:\\x\\a.docx', name: 'a.docx', key: k1, generation: 3, renderCount: 1, openedAt: 111, savedAt: 222, lastStatus: 6, keyIssuedAt: 333 }
    // 白名单：额外塞入的字段不得落盘
    const polluted = { ...entry, totalSecret: 'x', token: 'eyJ-should-not-land', authorization: 'Bearer nope' }
    saveSessions(rtDir, new Map([[entry.id, polluted]]))
    const raw = readFileSync(path.join(rtDir, SESSIONS_FILE), 'utf8')
    assert.ok(!raw.includes('totalSecret') && !raw.includes('should-not-land') && !raw.includes('Bearer nope'), '白名单外字段不得写入 doc-sessions.json')
    const parsedFile = JSON.parse(raw)
    assert.equal(parsedFile.version, 1)
    assert.equal(typeof parsedFile.savedAt, 'string')
    assert.deepEqual(parsedFile.docs[entry.id], { id: entry.id, path: entry.path, name: entry.name, key: k1, generation: 3, renderCount: 1, openedAt: 111, savedAt: 222, lastStatus: 6, keyIssuedAt: 333 })
    const back = loadSessions(rtDir)
    assert.deepEqual(back[entry.id], { id: entry.id, path: entry.path, name: entry.name, key: k1, generation: 3, renderCount: 1, openedAt: 111, savedAt: 222, lastStatus: 6, keyIssuedAt: 333 }, '往返字段一致')
    // 普通对象入参
    saveSessions(rtDir, { [entry.id]: { ...entry, key: k2 } })
    assert.equal(loadSessions(rtDir)[entry.id].key, k2, '普通对象入参也可保存')
    // 无残留临时文件
    assert.deepEqual(readdirSync(rtDir).filter((n) => n.includes('.tmp-')), [], '不应残留 .doc-sessions.json.tmp-*')
    // 缺文件 / 坏 JSON / docs 数组 / docs 非对象 → {}
    assert.deepEqual(loadSessions(path.join(tmpRoot, 'no-such-dir')), {}, '缺文件 → {}')
    const badDir = path.join(tmpRoot, 'store-bad'); mkdirSync(badDir, { recursive: true })
    writeFileSync(path.join(badDir, SESSIONS_FILE), 'not-json')
    assert.deepEqual(loadSessions(badDir), {}, '坏 JSON → {} 不抛')
    writeFileSync(path.join(badDir, SESSIONS_FILE), JSON.stringify({ version: 1, docs: [] }))
    assert.deepEqual(loadSessions(badDir), {}, 'docs 数组 → {}')
    writeFileSync(path.join(badDir, SESSIONS_FILE), JSON.stringify({ version: 1, docs: 'oops' }))
    assert.deepEqual(loadSessions(badDir), {}, 'docs 非对象 → {}')
    // 逐条校验：id 与键不符 / path 空的条目被丢弃，其余类型兜底
    writeFileSync(path.join(badDir, SESSIONS_FILE), JSON.stringify({ version: 1, docs: {
      good: { id: 'mismatch', path: 'D:\\x.docx' },
      nopath: { id: 'nopath', path: '' },
      ok: { id: 'ok', path: 'D:\\ok.docx', generation: 'bad', renderCount: null, key: 123 },
    } }))
    const cleaned = loadSessions(badDir)
    assert.ok(!('good' in cleaned) && !('nopath' in cleaned), 'id 不符或 path 空的条目应丢弃')
    assert.equal(cleaned.ok.generation, 0); assert.equal(cleaned.ok.renderCount, 0); assert.equal(cleaned.ok.key, '')
    assert.equal(cleaned.ok.name, 'ok.docx', '缺 name 时用 path.basename 兜底')
    // 空 settingsDir
    assert.deepEqual(loadSessions(''), {})
    assert.equal(saveSessions('', new Map()), '')
  })

  await check('1b 坏 doc-sessions.json 启动不崩：实例照常起来、registeredDocs=0、日志有 WARN（按空会话启动）', async () => {
    const badSettings = path.join(tmpRoot, 'settings-bad'); mkdirSync(badSettings, { recursive: true })
    const badDocs = path.join(tmpRoot, 'docs-bad'); mkdirSync(badDocs, { recursive: true })
    writeFileSync(path.join(badSettings, SESSIONS_FILE), '{broken-json')
    const p = await freePort()
    const lb = []
    const c = makeCtx(lb)
    apply(c, { jwtSecret: SECRET, settingsDir: badSettings, workspaceDir: badDocs, docPort: p, docserverUrl: DS_URL })
    await c._effects[0]
    try {
      await waitListening(p)
      assert.equal(c._tools.length, 15, '坏会话文件不应阻止工具注册（Step 5 起为 15 个）')
      const st = await statusOf(c)
      assert.equal(typeof st.ok, 'boolean')
      assert.equal(st.ok, true, '假 DS 健康 → ok:true')
      assert.equal(st.registeredDocs, 0, '坏文件按空会话启动')
      assert.deepEqual(st.registered, [], '空会话 registered 为空')
      assert.ok(lb.some((l) => l.startsWith('WARN') && l.includes('doc-sessions.json 无法解析')), '应有「doc-sessions.json 无法解析」warn')
    } finally { await c._dispose() }
  })

  // ======================= 起第一个桥接实例（jwt 默认） =======================
  port1 = await freePort()
  ctx1 = makeCtx(logs1)
  apply(ctx1, { jwtSecret: SECRET, settingsDir: tmpSettings, workspaceDir: tmpDocs, docPort: port1, docserverUrl: DS_URL })
  await ctx1._effects[0]
  await waitListening(port1)
  assert.equal(ctx1._tools.length, 15, '应注册 15 个 office_* 工具（旧 6 个 + 快照/软锁 6 个 + 结构工具 3 个）')
  assert.deepEqual(ctx1._tools.map((t) => t.name).sort(), ['office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status', 'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot', 'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc', 'office_status', 'office_unlock'], '工具名集合：15 个工具')
  assert.ok(!existsSync(sessionsFile), '会话表初始不应落盘（还没有任何登记）')

  // ======================= 用例 2：office_open 返回 key，首次渲染沿用 =======================
  await check('2 office_open 返回 32hex key 与 generation:1；GET 该 editorUrl 的 HTML document.key === 该 key；office_status.registered 带 key/generation/savedAt/lastStatus（无 opens）；/open 也返回 key', async () => {
    const res = await toolOf(ctx1, 'office_open').execute({ path: probePath })
    K1 = res.key
    assert.equal(res.ok, true)
    assert.equal(res.path, probePath)
    assert.equal(res.name, 'probe.docx')
    assert.match(K1, HEX32, 'office_open 应返回 32 位小写 hex key')
    assert.equal(res.generation, 1, '首次 open → generation 1')
    assert.ok(typeof res.editorUrl === 'string' && res.editorUrl.includes(`127.0.0.1:${port1}/editor/`))
    assert.ok(typeof res.tip === 'string' && res.tip.includes('重新打开会换新 key'), 'tip 应说明重开会换 key')
    // open 后、渲染前：sessions 文件已落盘，renderCount 0
    const s0 = readSessions()
    assert.equal(s0.version, 1)
    assert.equal(s0.docs[docId].key, K1)
    assert.equal(s0.docs[docId].generation, 1)
    assert.equal(s0.docs[docId].renderCount, 0)
    assert.equal(s0.docs[docId].path, probePath)
    assert.equal(s0.docs[docId].savedAt, null)
    assert.equal(s0.docs[docId].lastStatus, null)
    // 首次渲染：沿用 K1
    const ed = await request(port1, 'GET', stripPort(res.editorUrl, port1))
    assert.equal(ed.status, 200)
    assert.equal(keyInHtml(ed.text), K1, 'GET editorUrl 的 HTML 里 document.key 应 === office_open 返回的 key')
    const cfgTok = ed.text.match(/"token":"([A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)"/)
    assert.ok(cfgTok && verifyJwt(cfgTok[1], SECRET), '编辑页 config.token 仍用同一把 secret 签（未改签名逻辑）')
    tokensSeen.push(cfgTok[1])
    const s1 = readSessions()
    assert.equal(s1.docs[docId].key, K1, '首次渲染不换 key')
    assert.equal(s1.docs[docId].renderCount, 1, '首次渲染后 renderCount=1')
    assert.equal(s1.docs[docId].generation, 1)
    // office_status 契约
    const st = await statusOf(ctx1)
    const reg = regOf(st, probePath)
    assert.ok(reg, 'registered 应含 probePath')
    assert.equal(reg.key, K1)
    assert.equal(reg.generation, 1)
    assert.equal(reg.savedAt, null)
    assert.equal(reg.lastStatus, null)
    assert.ok(!('opens' in reg), 'registered 项不应再有 opens 字段')
    assert.ok('lastCallback' in st, 'office_status 仍有 lastCallback')
    // /open 返回也带 key（用另一份文档，不扰动 probe 的代数）
    const o = await request(port1, 'GET', `/open?path=${encodeURIComponent(shapePath)}`)
    assert.equal(o.status, 200)
    assert.match(o.json.key, HEX32, '/open 响应应带 32hex key')
    for (const f of ['ok', 'id', 'path', 'name', 'editorUrl']) assert.ok(f in o.json, `/open 原有字段 ${f} 保留`)
    assert.equal(o.json.key, readSessions().docs[o.json.id].key, '/open 返回的 key 应与会话表一致')
    assert.equal(o.json.id, docIdOf(shapePath))
    assert.equal(regOf(await statusOf(ctx1), probePath).key, K1, '/open 另一份文档不应影响 probe 的 key')
  })

  // ======================= 用例 3：再次 office_open 换 key，旧 key 立即失效 =======================
  await check('3 再次 office_open → 新 key K2≠K1、generation=2；K1 的有效签名回调 → stale key、不写盘不下载、回 {error:0}；K2 首次渲染用 K2', async () => {
    const res2 = await toolOf(ctx1, 'office_open').execute({ path: probePath })
    K2 = res2.key
    assert.match(K2, HEX32)
    assert.notEqual(K2, K1, '再次 open 应换新 key')
    assert.equal(res2.generation, 2, '再次 open → generation 2')
    const reg = regOf(await statusOf(ctx1), probePath)
    assert.equal(reg.key, K2, 'open 后（渲染前）office_status 已显示新 key')
    assert.equal(reg.generation, 2)
    // 旧 K1 立即失效
    const hitsBefore = fetchHits
    const r = await cbSigned(port1, docId, { key: K1, status: 2, url: FAKE_V1 })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), ORIGINAL, '旧 key 回调不得写盘')
    assert.equal(fetchHits, hitsBefore, '旧 key 回调不得触发下载')
    assert.equal(noSavingTmp().length, 0)
    const lc = readLastCb()
    assert.equal(lc.error, 'stale key'); assert.equal(lc.saved, false); assert.equal(lc.key, K1); assert.equal(lc.status, 2)
    // 新 key 首次渲染沿用 K2
    const ed = await request(port1, 'GET', stripPort(res2.editorUrl, port1))
    assert.equal(ed.status, 200)
    assert.equal(keyInHtml(ed.text), K2, '新 editorUrl 首次渲染应使用 K2')
    const s = readSessions()
    assert.equal(s.docs[docId].key, K2); assert.equal(s.docs[docId].generation, 2); assert.equal(s.docs[docId].renderCount, 1)
  })

  // ======================= 用例 4：同一 editorUrl 再次渲染换 key =======================
  await check('4 同一 editorUrl 再 GET 一次（模拟刷新）→ key K3≠K2、generation=3；K2 回调 stale 不写；K3 status 2 写盘成功（SAVED）', async () => {
    // 重新拿到当前 editorUrl（token 绑 docId，与 key 无关；同一 URL 再 GET）
    const docs = await docsOf(port1)
    const edUrl = docItem(docs, probePath).editorUrl
    assert.ok(edUrl.includes(`127.0.0.1:${port1}/editor/`))
    const before = readSessions().docs[docId]
    assert.equal(before.key, K2); assert.equal(before.renderCount, 1)
    const ed2 = await request(port1, 'GET', stripPort(edUrl, port1))
    assert.equal(ed2.status, 200)
    K3 = keyInHtml(ed2.text)
    assert.match(K3, HEX32)
    assert.notEqual(K3, K2, '同一 editorUrl 再次渲染应换新 key')
    const s = readSessions().docs[docId]
    assert.equal(s.key, K3); assert.equal(s.generation, 3); assert.equal(s.renderCount, 1)
    const st = await statusOf(ctx1)
    assert.equal(regOf(st, probePath).key, K3); assert.equal(regOf(st, probePath).generation, 3)
    // K2 已失效
    const hitsBefore = fetchHits
    const rOld = await cbSigned(port1, docId, { key: K2, status: 2, url: FAKE_V1 })
    assert.equal(rOld.status, 200); assert.deepEqual(rOld.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), ORIGINAL, 'K2 回调不得写盘')
    assert.equal(fetchHits, hitsBefore, 'K2 回调不得下载')
    assert.equal(readLastCb().error, 'stale key'); assert.equal(readLastCb().saved, false)
    // K3 写盘成功
    const rNew = await cbSigned(port1, docId, { key: K3, status: 2, url: FAKE_V1 })
    assert.equal(rNew.status, 200); assert.deepEqual(rNew.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, 'K3 status 2 应写回 SAVED')
    assert.equal(noSavingTmp().length, 0)
    const lc = readLastCb()
    assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.status, 2); assert.equal(lc.statusText, '文档已就绪保存，可以下载'); assert.equal(lc.key, K3)
  })

  // ======================= 用例 5：保存不换 key；同会话二次保存仍过 =======================
  await check('5 保存不换 key：第一次 K3 status 2 成功后 office_status 的 key===K3 / savedAt 数字 / lastStatus===2 / generation 仍 3；清空文件后 K3 status 6 → 写 SAVED2、lastStatus===6、key/generation 不变', async () => {
    let st = await statusOf(ctx1)
    let reg = regOf(st, probePath)
    assert.equal(reg.key, K3, '保存后 key 仍 K3')
    assert.equal(reg.generation, 3, '保存不改 generation')
    assert.equal(typeof reg.savedAt, 'number', 'savedAt 应为数字时间戳')
    assert.equal(reg.lastStatus, 2)
    const savedAt1 = reg.savedAt
    assert.equal(readSessions().docs[docId].key, K3)
    assert.equal(readSessions().docs[docId].savedAt, savedAt1, 'savedAt 应持久化到会话文件')
    assert.equal(readSessions().docs[docId].lastStatus, 2)
    await sleep(15)
    writeFileSync(probePath, Buffer.from('WIPED-BEFORE-SECOND-SAVE'))
    const r = await cbSigned(port1, docId, { key: K3, status: 6, url: FAKE_V2 })
    assert.equal(r.status, 200); assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED2, '同一 K3 的第二次保存（status 6）应写回 SAVED2')
    st = await statusOf(ctx1)
    reg = regOf(st, probePath)
    assert.equal(reg.key, K3, '第二次保存后 key 仍 K3')
    assert.equal(reg.generation, 3, '第二次保存后 generation 仍 3')
    assert.equal(reg.lastStatus, 6, 'lastStatus 更新为 6')
    assert.ok(reg.savedAt > savedAt1, 'savedAt 应更新')
    const lc = readLastCb()
    assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.key, K3); assert.equal(lc.status, 6); assert.equal(lc.statusText, '强制保存（force save）')
    assert.deepEqual(readSessions().docs[docId].key, K3)
    assert.equal(readSessions().docs[docId].lastStatus, 6)
    assert.equal(readSessions().docs[docId].renderCount, 1)
    assert.equal(noSavingTmp().length, 0)
  })

  // ======================= 用例 6：保存后重新 open 才换 key =======================
  await check('6 保存后重新 office_open → K4≠K3、generation=4；K3 回调 stale 不写；K4 首次渲染用 K4；K4 status 2 写盘成功（SAVED）', async () => {
    const res = await toolOf(ctx1, 'office_open').execute({ path: probePath })
    K4 = res.key
    assert.match(K4, HEX32)
    assert.notEqual(K4, K3, '重新 open 才换 key')
    assert.equal(res.generation, 4)
    const hitsBefore = fetchHits
    const beforeBytes = readFileSync(probePath)
    const rOld = await cbSigned(port1, docId, { key: K3, status: 2, url: FAKE_V1 })
    assert.equal(rOld.status, 200); assert.deepEqual(rOld.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, 'K3 已失效不得写盘')
    assert.equal(fetchHits, hitsBefore, 'K3 已失效不得下载')
    assert.equal(readLastCb().error, 'stale key'); assert.equal(readLastCb().saved, false)
    const ed = await request(port1, 'GET', stripPort(res.editorUrl, port1))
    assert.equal(ed.status, 200)
    assert.equal(keyInHtml(ed.text), K4, 'K4 的 editorUrl 首次渲染应使用 K4')
    const r = await cbSigned(port1, docId, { key: K4, status: 2, url: FAKE_V1 })
    assert.equal(r.status, 200); assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, 'K4 status 2 应写回 SAVED')
    const s = readSessions().docs[docId]
    assert.equal(s.key, K4); assert.equal(s.generation, 4); assert.equal(s.renderCount, 1); assert.equal(s.lastStatus, 2)
    assert.equal(typeof s.savedAt, 'number')
    assert.equal(noSavingTmp().length, 0)
  })

  // ======================= 用例 7：持久化文件落盘且可恢复 =======================
  await check('7 doc-sessions.json 落盘（version:1 + 白名单字段）；dispose 后新实例恢复会话：registered 含 probePath 且 key===K4/generation===4；K4 回调到新实例写盘 SAVED2 并更新 savedAt；从未登记的 docId → unknown document', async () => {
    const raw = readFileSync(sessionsFile, 'utf8')
    for (const forbidden of [SECRET, 'eyJ', 'token', 'authorization', 'jwtSecret']) {
      assert.ok(!raw.toLowerCase().includes(forbidden.toLowerCase()), `doc-sessions.json 不得含 ${forbidden}`)
    }
    const f = JSON.parse(raw)
    assert.equal(f.version, 1)
    assert.equal(f.docs[docId].key, K4)
    assert.equal(f.docs[docId].generation, 4)
    assert.equal(f.docs[docId].path, probePath)
    assert.equal(f.docs[docId].name, 'probe.docx')
    assert.equal(typeof f.docs[docId].savedAt, 'number')
    assert.equal(f.docs[docId].lastStatus, 2)
    assert.equal(f.docs[docId].renderCount, 1)
    assert.equal(typeof f.docs[docId].keyIssuedAt, 'number')
    assert.deepEqual(Object.keys(f.docs[docId]).sort(), ['generation', 'id', 'key', 'keyIssuedAt', 'lastStatus', 'name', 'openedAt', 'path', 'renderCount', 'savedAt'], '条目只含白名单 10 个字段')
    const savedAtBefore = f.docs[docId].savedAt
    assert.deepEqual(readdirSync(tmpSettings).filter((n) => n.includes('.tmp-')), [], '不应残留会话临时文件')

    // 重启：dispose 旧实例，用同一 settingsDir / docsDir 起新实例
    await ctx1._dispose()
    ctx1 = null
    port2 = await freePort()
    const logs2 = []
    ctx2 = makeCtx(logs2)
    ctx2._logs = logs2
    apply(ctx2, { jwtSecret: SECRET, settingsDir: tmpSettings, workspaceDir: tmpDocs, docPort: port2, docserverUrl: DS_URL })
    await ctx2._effects[0]
    await waitListening(port2)
    assert.ok(logs2.some((l) => l.includes('已从 doc-sessions.json 恢复')), '启动日志应说明已恢复会话')
    const st0 = await statusOf(ctx2)
    assert.equal(typeof st0.ok, 'boolean')
    const reg = regOf(st0, probePath)
    assert.ok(reg, '重启后 registered 应含 probePath')
    assert.equal(reg.key, K4, '重启后 key 应恢复为 K4')
    assert.equal(reg.generation, 4, '重启后 generation 仍 4')
    assert.ok(st0.lastCallback, 'lastCallback 仍恢复')
    assert.equal(st0.lastCallback.saved, true)
    // 重启后旧编辑页（持有 K4）再保存 → 写盘成功
    await sleep(15)
    const r = await cbSigned(port2, docId, { key: K4, status: 6, url: FAKE_V2 })
    assert.equal(r.status, 200); assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED2, '重启后 K4 回调应写盘为 SAVED2')
    const lc = readLastCb()
    assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.key, K4); assert.equal(lc.status, 6)
    const st1 = await statusOf(ctx2)
    const reg1 = regOf(st1, probePath)
    assert.equal(reg1.key, K4, '重启后保存仍不换 key')
    assert.equal(reg1.generation, 4)
    assert.equal(reg1.lastStatus, 6)
    assert.ok(reg1.savedAt > savedAtBefore, '重启后保存应更新 savedAt 并持久化')
    assert.equal(noSavingTmp().length, 0)
    // 真正未知的 docId
    const ghostId = 'f'.repeat(16)
    const beforeBytes = readFileSync(probePath)
    const rg = await cbSigned(port2, ghostId, { key: K4, status: 2, url: FAKE_V1 })
    assert.equal(rg.status, 200); assert.deepEqual(rg.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, '未知文档回调不得写盘')
    const lcg = readLastCb()
    assert.equal(lcg.error, 'unknown document'); assert.equal(lcg.saved, false); assert.equal(lcg.docId, ghostId)
    assert.ok(logs2.some((l) => l.includes('未知文档')), '应有未知文档 warn')
  })

  // ======================= 用例 8：重启后 /editor 再次渲染换新 key =======================
  await check('8 ctx2 里 GET 同一 editorUrl → key K5≠K4、generation=5；K4 回调 stale 不写；K5 status 2 写盘 SAVED', async () => {
    const docs = await docsOf(port2)
    const edUrl = docItem(docs, probePath).editorUrl
    assert.ok(edUrl.includes(`127.0.0.1:${port2}/editor/`))
    assert.equal(docItem(docs, probePath).key, K4, '/docs 显示恢复后的 key K4')
    const ed = await request(port2, 'GET', stripPort(edUrl, port2))
    assert.equal(ed.status, 200)
    K5 = keyInHtml(ed.text)
    assert.match(K5, HEX32)
    assert.notEqual(K5, K4, '重启后再次渲染应换新 key')
    const s = readSessions().docs[docId]
    assert.equal(s.key, K5); assert.equal(s.generation, 5); assert.equal(s.renderCount, 1)
    const hitsBefore = fetchHits
    const beforeBytes = readFileSync(probePath)
    const rOld = await cbSigned(port2, docId, { key: K4, status: 2, url: FAKE_V1 })
    assert.equal(rOld.status, 200); assert.deepEqual(rOld.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, 'K4 失效不得写盘')
    assert.equal(fetchHits, hitsBefore)
    assert.equal(readLastCb().error, 'stale key'); assert.equal(readLastCb().saved, false)
    const r = await cbSigned(port2, docId, { key: K5, status: 2, url: FAKE_V1 })
    assert.equal(r.status, 200); assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, 'K5 status 2 应写回 SAVED')
    const reg = regOf(await statusOf(ctx2), probePath)
    assert.equal(reg.key, K5); assert.equal(reg.generation, 5); assert.equal(reg.lastStatus, 2)
  })

  // ======================= 用例 9：/docs 兼容 + 新字段 =======================
  await check('9 GET /docs 保留旧字段并带 key/generation/lastStatus/savedAt；两次 /docs 不换 key（仍 K5）；新放进去的 extra.docx 被列出且 key===null（ensureDoc 不 mint），再 /docs 不变', async () => {
    const r1 = await request(port2, 'GET', '/docs')
    assert.equal(r1.status, 200)
    assert.equal(r1.json.docsDir, tmpDocs)
    const probeItem = docItem(r1.json.docs, probePath)
    for (const f of ['id', 'name', 'path', 'size', 'mtime', 'editorUrl', 'registered', 'openedAt', 'savedAt']) assert.ok(f in probeItem, `/docs 项旧字段 ${f} 应保留`)
    for (const f of ['key', 'generation', 'lastStatus']) assert.ok(f in probeItem, `/docs 项应新增 ${f}`)
    assert.equal(probeItem.id, docId); assert.equal(probeItem.name, 'probe.docx'); assert.equal(probeItem.size, SAVED.length)
    assert.equal(typeof probeItem.mtime, 'number'); assert.equal(typeof probeItem.openedAt, 'number')
    assert.equal(probeItem.registered, true)
    assert.equal(typeof probeItem.savedAt, 'number', '/docs 的 savedAt 应取 entry 自己的（数字），不再硬编码 null')
    assert.equal(probeItem.key, K5); assert.equal(probeItem.generation, 5); assert.equal(probeItem.lastStatus, 2)
    // 两次 /docs 不换 key
    const r2 = await request(port2, 'GET', '/docs')
    assert.equal(docItem(r2.json.docs, probePath).key, K5, '/docs 扫描不得换掉已登记文档的 key')
    assert.equal(readSessions().docs[docId].key, K5)
    assert.equal(noSavingTmp().length, 0)
    // 新放一个合法扩展名的文件 → /docs 列出、key null；再次 /docs 仍 null；会话文件里有条目但 key ''
    const extraPath = path.join(tmpDocs, 'extra.docx')
    writeFileSync(extraPath, Buffer.from('EXTRA-FILE-NOT-OPENED'))
    const extraId = docIdOf(extraPath)
    const r3 = await request(port2, 'GET', '/docs')
    const extra = docItem(r3.json.docs, extraPath)
    assert.ok(extra, '/docs 应列出新放进去的 extra.docx')
    assert.equal(extra.key, null, 'ensureDoc 不 mint → 新扫描到的文档 key 为 null')
    assert.equal(extra.generation, 0)
    assert.equal(extra.lastStatus, null)
    assert.equal(extra.savedAt, null)
    assert.equal(extra.id, extraId)
    assert.equal(readSessions().docs[extraId].key, '', '会话文件里新条目 key 为空串')
    assert.equal(readSessions().docs[extraId].generation, 0)
    const r4 = await request(port2, 'GET', '/docs')
    assert.equal(docItem(r4.json.docs, extraPath).key, null, '再次 /docs 仍不 mint')
    assert.equal(docItem(r4.json.docs, probePath).key, K5, 'probe 的 key 不受扫描影响')
    assert.equal(readSessions().docs[extraId].renderCount, 0)
  })

  // ======================= 用例 10：/upload 用 openDoc =======================
  await check('10 POST /upload（无 Origin）→ 200 带 32hex key；/docs 里该项 key 等于它、generation 1；渲染其 editorUrl 用同一 key；evil Origin 仍 403 不落盘', async () => {
    const up = await request(port2, 'POST', '/upload?name=up.docx', { headers: { 'Content-Type': 'application/octet-stream' }, body: 'UPLOADED-DOCX-BYTES' })
    assert.equal(up.status, 200, `上传应 200，实际 ${up.status} ${up.text}`)
    assert.match(up.json.key, HEX32, '/upload 响应应带 32hex key')
    for (const f of ['path', 'name', 'editorUrl', 'bytes']) assert.ok(f in up.json, `/upload 原有字段 ${f} 保留`)
    assert.equal(up.json.name, 'up.docx'); assert.equal(up.json.bytes, 19)
    const upId = docIdOf(up.json.path)
    const docs = await docsOf(port2)
    const item = docItem(docs, up.json.path)
    assert.ok(item, '/docs 应含上传的文档')
    assert.equal(item.key, up.json.key, '/docs 的 key 应等于上传响应里的 key')
    assert.equal(item.generation, 1, '上传走 openDoc → generation 1')
    assert.equal(item.lastStatus, null)
    const ed = await request(port2, 'GET', stripPort(up.json.editorUrl, port2))
    assert.equal(ed.status, 200)
    assert.equal(keyInHtml(ed.text), up.json.key, '上传文档首次渲染沿用 openDoc mint 的 key')
    assert.equal(readSessions().docs[upId].key, up.json.key)
    assert.equal(readSessions().docs[upId].generation, 1)
    assert.equal(readSessions().docs[upId].renderCount, 1)
    // 来源校验不回归：evil Origin 上传 403 且不落盘
    const evil = await request(port2, 'POST', '/upload?name=evil.docx', { headers: { Origin: 'https://evil.example' }, body: 'EVIL' })
    assert.equal(evil.status, 403); assert.deepEqual(evil.json, { error: 'untrusted origin' })
    assert.ok(!existsSync(path.join(tmpDocs, 'evil.docx')))
    assert.ok(!existsSync(path.join(tmpDocs, 'evil-1.docx')))
  })

  // ======================= 用例 11：/open 每次换 key =======================
  await check('11 两次 GET /open?path=probePath → keyA≠K5、keyB≠keyA（generation 6→7）；第二次未渲染时 office_status 已显示 keyB；keyA 回调 stale 不写；keyB 写盘成功', async () => {
    const a = await request(port2, 'GET', `/open?path=${encodeURIComponent(probePath)}`)
    assert.equal(a.status, 200)
    const keyA = a.json.key
    assert.match(keyA, HEX32); assert.notEqual(keyA, K5, '/open 应换新 key')
    for (const f of ['ok', 'id', 'path', 'name', 'editorUrl', 'key']) assert.ok(f in a.json, `/open 响应字段 ${f}`)
    assert.equal(a.json.id, docId)
    assert.equal(readSessions().docs[docId].generation, 6)
    const b = await request(port2, 'GET', `/open?path=${encodeURIComponent(probePath)}`)
    assert.equal(b.status, 200)
    const keyB = b.json.key
    assert.match(keyB, HEX32)
    assert.notEqual(keyB, keyA, '每次 /open 都换 key')
    assert.notEqual(keyB, K5)
    // 第二次 /open 后、尚未 GET editorUrl 渲染：office_status 已经显示 keyB / generation 7
    const reg = regOf(await statusOf(ctx2), probePath)
    assert.equal(reg.key, keyB, '/open 后未渲染时 office_status 已显示第二个 key')
    assert.equal(reg.generation, 7)
    assert.equal(readSessions().docs[docId].key, keyB)
    assert.equal(readSessions().docs[docId].renderCount, 0)
    // keyA 已失效
    const hitsBefore = fetchHits
    const beforeBytes = readFileSync(probePath)
    const rA = await cbSigned(port2, docId, { key: keyA, status: 2, url: FAKE_V1 })
    assert.equal(rA.status, 200); assert.deepEqual(rA.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, 'keyA 回调不得写盘')
    assert.equal(fetchHits, hitsBefore, 'keyA 回调不得下载')
    assert.equal(readLastCb().error, 'stale key'); assert.equal(readLastCb().saved, false); assert.equal(readLastCb().key, keyA)
    // 渲染 keyB 的 editorUrl 沿用 keyB，再保存成功（把 probe 恢复成 SAVED 供后续用例）
    const ed = await request(port2, 'GET', stripPort(b.json.editorUrl, port2))
    assert.equal(keyInHtml(ed.text), keyB, '/open 给的 key 与首次渲染一致')
    const rB = await cbSigned(port2, docId, { key: keyB, status: 2, url: FAKE_V1 })
    assert.equal(rB.status, 200); assert.deepEqual(rB.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED)
    assert.equal(regOf(await statusOf(ctx2), probePath).key, keyB)
    ctx2._keyB = keyB
  })

  // ======================= 用例 12：verifyJwt exp =======================
  await check('12 verifyJwt 数值 exp：过期（容差 60 s 外）→ 拒 403 不写盘不改 lastCallback；容差内/未来/缺省/非数值 → 通过并写盘', async () => {
    const keyB = ctx2._keyB
    const nowSec = Math.floor(Date.now() / 1000)
    // 直接调用
    assert.equal(verifyJwt(signedToken({ key: keyB, status: 2, exp: nowSec - 120 }), SECRET), undefined, '过期数值 exp（-120s）→ undefined')
    assert.equal(verifyJwt(signedToken({ key: keyB, status: 2, exp: nowSec - 61 }), SECRET), undefined, '过期 61s（超出 60 s 容差）→ undefined')
    assert.equal(verifyJwt(signedToken({ key: keyB, status: 2, exp: nowSec - 30 }), SECRET)?.exp, nowSec - 30, '过期 30s 仍在 60 s 容差内 → 通过')
    assert.equal(verifyJwt(signedToken({ key: keyB, status: 2, exp: nowSec + 3600 }), SECRET)?.exp, nowSec + 3600, '未来 exp → 通过')
    assert.deepEqual(verifyJwt(signedToken({ key: keyB, status: 2 }), SECRET), { key: keyB, status: 2 }, '不带 exp → 通过')
    assert.deepEqual(verifyJwt(signedToken({ key: keyB, status: 2, exp: 'abc' }), SECRET), { key: keyB, status: 2, exp: 'abc' }, "exp:'abc' 非数值 → 按不带 exp 通过")
    assert.deepEqual(verifyJwt(signedToken({ key: keyB, status: 2, exp: null }), SECRET), { key: keyB, status: 2, exp: null }, 'exp:null 非数值 → 通过')

    // 走回调端到端：过期 → 403，不写盘、不下载、不更新 lastCallback
    const lcBefore = readFileSync(lastCbFile, 'utf8')
    const hitsBefore = fetchHits
    const beforeBytes = readFileSync(probePath)
    for (const exp of [nowSec - 120, nowSec - 61]) {
      const r = await cbSigned(port2, docId, { key: keyB, status: 2, url: FAKE_V1, exp })
      assert.equal(r.status, 403, `exp=${exp - nowSec}s 已过期应 403，实际 ${r.status}`)
      assert.deepEqual(r.json, { error: 1, message: 'invalid token' })
    }
    assert.deepEqual(readFileSync(probePath), beforeBytes, '过期 token 回调不得写盘')
    assert.equal(fetchHits, hitsBefore, '过期 token 回调不得下载')
    assert.equal(readFileSync(lastCbFile, 'utf8'), lcBefore, '过期 token 回调不得更新 lastCallback')
    assert.equal(noSavingTmp().length, 0)

    // 通过的情形：每一个都先把文件擦掉，再证明写盘成功
    const passing = [
      ['容差内（过期 30 s）', { exp: nowSec - 30 }],
      ['未来（+30 s）', { exp: nowSec + 30 }],
      ['未来（+3600 s）', { exp: nowSec + 3600 }],
      ['不带 exp', {}],
      ["exp:'abc'（非数值）", { exp: 'abc' }],
    ]
    for (const [label, extra] of passing) {
      writeFileSync(probePath, Buffer.from(`WIPED-BEFORE-EXP-${label}`))
      const r = await cbSigned(port2, docId, { key: keyB, status: 2, url: FAKE_V1, ...extra })
      assert.equal(r.status, 200, `${label} 应 200，实际 ${r.status} ${r.text}`)
      assert.deepEqual(r.json, { error: 0 })
      assert.deepEqual(readFileSync(probePath), SAVED, `${label} 应写盘成功`)
      const lc = readLastCb()
      assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.key, keyB)
    }
    assert.equal(regOf(await statusOf(ctx2), probePath).key, keyB, '多次保存仍不换 key')
  })

  // ======================= 用例 13：旧行为不回归（抽查） =======================
  await check('13 抽查不回归：无 token/错签名 → 403 不变；stale key / unknown document 回 {error:0}；office_forcesave 带签名打（假）DS（错 key → DS error 4，正确 key → ok:true）；callbackAuth:"off" 独立实例仍可无 token 写回；lastCallback/doc-sessions/日志不泄露 secret/token', async () => {
    const keyB = ctx2._keyB
    const beforeBytes = readFileSync(probePath)
    const lcBefore = readFileSync(lastCbFile, 'utf8')
    const hitsBefore = fetchHits
    // 无 token
    const r1 = await request(port2, 'POST', `/callback/${docId}`, { headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ key: keyB, status: 2, url: FAKE_V1 }) })
    assert.equal(r1.status, 403); assert.equal(r1.json.message, 'invalid token')
    // 错误 secret 签名
    const wrongTok = signJwt('another-wrong-secret', { key: keyB, status: 2, url: FAKE_V1 })
    const r2 = await postCallback(port2, docId, { token: wrongTok })
    assert.equal(r2.status, 403)
    assert.deepEqual(readFileSync(probePath), beforeBytes, '403 不得写盘')
    assert.equal(fetchHits, hitsBefore, '403 不得下载')
    assert.equal(readFileSync(lastCbFile, 'utf8'), lcBefore, '403 不得污染 lastCallback')
    // stale key → {error:0}
    const r3 = await cbSigned(port2, docId, { key: '1'.repeat(32), status: 2, url: FAKE_V1 })
    assert.equal(r3.status, 200); assert.deepEqual(r3.json, { error: 0 })
    assert.equal(readLastCb().error, 'stale key'); assert.equal(readLastCb().saved, false)
    // unknown document → {error:0}
    const ghostId = 'd'.repeat(16)
    const r4 = await cbSigned(port2, ghostId, { key: keyB, status: 2, url: FAKE_V1 })
    assert.equal(r4.status, 200); assert.deepEqual(r4.json, { error: 0 })
    assert.equal(readLastCb().error, 'unknown document'); assert.equal(readLastCb().saved, false); assert.equal(readLastCb().docId, ghostId)
    assert.deepEqual(readFileSync(probePath), beforeBytes)
    // office_forcesave 真正带签名打到（假）DS：错误/不存在 key → DS error 4；正确 key → error 0 / ok:true
    dsCommands.length = 0
    const fsTool = toolOf(ctx2, 'office_forcesave')
    const bad = await fsTool.execute({ key: 'nonexistent-key' })
    assert.equal(bad.ok, false, '不存在的 key 应 ok:false')
    assert.equal(bad.response.error, 4, 'DS 对不存在会话返回 error 4')
    const good = await fsTool.execute({ key: keyB })
    assert.equal(good.ok, true, `正确 key 应 ok:true，实际 ${JSON.stringify(good)}`)
    assert.equal(good.response.error, 0)
    assert.equal(dsCommands.length, 2)
    assert.deepEqual({ c: dsCommands[0].c, key: dsCommands[0].key, hasToken: dsCommands[0].hasToken, tokenValid: dsCommands[0].tokenValid }, { c: 'forcesave', key: 'nonexistent-key', hasToken: true, tokenValid: true })
    assert.deepEqual({ c: dsCommands[1].c, key: dsCommands[1].key, hasToken: dsCommands[1].hasToken, tokenValid: dsCommands[1].tokenValid }, { c: 'forcesave', key: keyB, hasToken: true, tokenValid: true })
    // callbackAuth:'off' 独立实例（独立 settingsDir / docsDir，不污染主实例 doc-sessions.json）
    const offSettings = path.join(tmpRoot, 'settings-off')
    const offDocs = path.join(tmpRoot, 'docs-off')
    mkdirSync(offSettings, { recursive: true }); mkdirSync(offDocs, { recursive: true })
    const offProbe = path.join(offDocs, 'off.docx')
    writeFileSync(offProbe, Buffer.from('OFF-ORIGINAL'))
    const pOff = await freePort()
    const lOff = []
    const cOff = makeCtx(lOff)
    apply(cOff, { jwtSecret: SECRET, settingsDir: offSettings, workspaceDir: offDocs, docPort: pOff, docserverUrl: DS_URL, callbackAuth: 'off' })
    await cOff._effects[0]
    try {
      await waitListening(pOff)
      assert.ok(lOff.some((l) => l.startsWith('WARN') && l.includes('回调验签已关闭')), 'off 实例启动应有 WARN')
      const opened = await toolOf(cOff, 'office_open').execute({ path: offProbe })
      const kOff = opened.key
      assert.match(kOff, HEX32)
      const rOff = await request(pOff, 'POST', `/callback/${docIdOf(offProbe)}`, { headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ key: kOff, status: 2, url: FAKE_V2 }) })
      assert.equal(rOff.status, 200); assert.deepEqual(rOff.json, { error: 0 })
      assert.deepEqual(readFileSync(offProbe), SAVED2, 'callbackAuth=off 应可无 token 写回')
      const lcOff = JSON.parse(readFileSync(path.join(offSettings, 'last-callback.json'), 'utf8'))
      assert.equal(lcOff.saved, true); assert.equal(lcOff.auth, 'off'); assert.equal(lcOff.key, kOff)
      const sOff = JSON.parse(readFileSync(path.join(offSettings, SESSIONS_FILE), 'utf8'))
      assert.equal(sOff.docs[docIdOf(offProbe)].key, kOff)
      assert.equal(readSessions().docs[docId].key, keyB, 'off 实例不得污染主实例的会话表')
      assert.ok(!existsSync(path.join(tmpSettings, 'off.docx')))
    } finally { await cOff._dispose() }
    // 泄露扫描：secret / token 原文 / 签名段 / JWT 头不得出现在会话文件、lastCallback、日志、工具返回值
    const artifacts = [
      ['doc-sessions.json', readFileSync(sessionsFile, 'utf8')],
      ['off doc-sessions.json', readFileSync(path.join(offSettings, SESSIONS_FILE), 'utf8')],
      ['last-callback.json', readFileSync(lastCbFile, 'utf8')],
      ['off last-callback.json', readFileSync(path.join(offSettings, 'last-callback.json'), 'utf8')],
      ['plugin.log', readFileSync(path.join(tmpSettings, 'plugin.log'), 'utf8')],
      ['off plugin.log', readFileSync(path.join(offSettings, 'plugin.log'), 'utf8')],
    ]
    const stJson = JSON.stringify(await statusOf(ctx2))
    artifacts.push(['office_status 返回', stJson])
    artifacts.push(['/status 返回', (await request(port2, 'GET', '/status')).text])
    artifacts.push(['/docs 返回', (await request(port2, 'GET', '/docs')).text])
    const forbiddenTokens = [...new Set(tokensSeen.map((t) => t.split('.')[2]))].filter(Boolean)
    for (const [label, text] of artifacts) {
      assert.ok(!text.includes(SECRET), `${label} 不得含 secret`)
      for (const sig of forbiddenTokens) assert.ok(!text.includes(sig), `${label} 不得含 token 签名段`)
    }
    // DS JWT / 签过的 token 原文不得出现在任何产物里。
    // 例外：/docs 的 editorUrl 带有既有的不透明 HMAC 链接令牌（issueToken；payload 是 {"k":…}，base64url 也以 eyJ 开头），
    // 那是 /editor/<token> 的访问链接（Step 1 红线：HMAC token 机制不变），不是 DS JWT，也不是密钥。
    for (const [label, text] of artifacts) {
      if (label === '/docs 返回') continue
      assert.ok(!text.includes('eyJ'), `${label} 不得含 JWT / token 原文`)
    }
    for (const [label, text] of artifacts.slice(0, 4)) {
      for (const field of ['"token"', '"authorization"', '"jwtSecret"', 'Bearer ']) assert.ok(!text.includes(field), `${label} 不得含 ${field} 字段/头`)
    }
  })
} catch (e) {
  failure = e
} finally {
  try { if (ctx1) await ctx1._dispose() } catch { /* ignore */ }
  try { if (ctx2) await ctx2._dispose() } catch { /* ignore */ }
  await new Promise((resolve) => fakeSource.close(resolve))
  await new Promise((resolve) => fakeDs.close(resolve))
  try { rmSync(tmpRoot, { recursive: true, force: true }) } catch { /* Windows 句柄偶发占用 */ }
}

if (failure) {
  console.error(`\nFAILED dsh-OnlyOffice step2 selftest：${passed} passed before failure`)
  process.exit(1)
}
assert.ok(!existsSync(tmpRoot), '临时目录 tests/.tmp-step2 应已删除')
console.log(`\nOK   dsh-OnlyOffice step2 selftest: ${passed} cases passed`)
