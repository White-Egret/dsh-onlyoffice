// dsh-OnlyOffice 1.1.0 Step 1 动态自检（真实起服务，零依赖；单进程）
//
// 钉住本步五件事：
//   · 保存回调必须带有效 HS256 JWT（Bearer / 裸 Authorization / body.token）才允许写回；无效/错签 → 403 且不写盘；
//   · 写回走「同目录临时文件 → rename 原子替换」；失败回 {error:1}，原文件不变；
//   · key 不匹配 / 未知文档 → 不写盘不下载，记进 lastCallback；
//   · /open /browse /upload 拒绝非本机来源；本机任意端口（3080）跨源与无 Origin 的服务端调用放行；CORS 不回退；
//   · lastCallback 落盘 <settingsDir>/last-callback.json，在 office_status 与 /status 可见；文件/日志不泄露 secret 或 token；
//   · callbackAuth: 'off' 才关闭验签（默认 jwt），关闭时仍写 lastCallback 并有 WARN。
//
// 跑：node tests/selftest-step1.mjs
import assert from 'node:assert'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import http from 'node:http'
import net from 'node:net'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const root = path.join(here, '..')
const tmpRoot = path.join(here, '.tmp-step1')
rmSync(tmpRoot, { recursive: true, force: true })
mkdirSync(tmpRoot, { recursive: true })
process.env.DSH_HOME = path.join(tmpRoot, 'home')

const mod = await import('../index.js')
const { apply, signJwt, verifyJwt, extractRequestToken, isTrustedDocRequest } = mod

const SECRET = 'test-secret'
const ORIGINAL = Buffer.from('ORIGINAL-BYTES-0123456789-original-content-must-survive')
const SAVED = Buffer.from('NEW-SAVED-BYTE-CONTENT-v1')
const docIdOf = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)

let passed = 0
const results = []
async function check(name, fn) {
  try {
    await fn()
    passed += 1
    results.push(`ok   ${name}`)
    console.log(`ok ${passed} - ${name}`)
  } catch (e) {
    results.push(`FAIL ${name}: ${e?.stack || e}`)
    console.error(`FAIL - ${name}: ${e?.stack || e}`)
    throw e
  }
}

// ---- 低层 HTTP 工具 ----
function freePort() {
  return new Promise((resolve, reject) => {
    const s = net.createServer()
    s.once('error', reject)
    s.listen(0, '127.0.0.1', () => {
      const { port } = s.address()
      s.close(() => resolve(port))
    })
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

const postCallback = (port, docId, { token, bodyObj, headers = {} } = {}) => {
  const h = { 'Content-Type': 'application/json', ...headers }
  const body = JSON.stringify(bodyObj ?? {})
  if (token !== undefined) h.Authorization = `Bearer ${token}`
  return request(port, 'POST', `/callback/${docId}`, { headers: h, body })
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
async function waitFor(fn, ms = 4000, step = 50) {
  const start = Date.now()
  let lastErr
  while (Date.now() - start < ms) {
    try { const v = await fn(); if (v) return v } catch (e) { lastErr = e }
    await sleep(step)
  }
  throw lastErr || new Error('waitFor timed out')
}

async function waitListening(port) {
  await waitFor(async () => {
    // 用只读的 /status 探活：/docs 会扫描 docsDir 并把文档重新注册进内存 Map（带不出编辑器 key）
    try { const r = await request(port, 'GET', '/status'); return r.status === 200 } catch { return false }
  }, 5000)
}

function makeCtx(logs) {
  const tools = []
  const routes = []
  const disposers = []
  const ctx = {
    logger: {
      info: (s) => logs.push(`INFO ${s}`),
      warn: (s) => logs.push(`WARN ${s}`),
      error: (s) => logs.push(`ERROR ${s}`),
    },
    tools: { register: (spec) => { tools.push(spec); return () => {} } },
    webServer: { register: (def) => { routes.push(def); return () => {} } },
    reflect: { get: () => undefined },
    effect: (fn) => {
      let r = fn()
      disposers.push(r)
      return async () => {
        const c = await r
        if (typeof c === 'function') await c()
      }
    },
  }
  ctx._effects = disposers
  ctx._tools = tools
  ctx._routes = routes
  ctx._dispose = async () => {
    for (const d of disposers) {
      try {
        const c = await d
        if (typeof c === 'function') await c()
      } catch { /* ignore */ }
    }
  }
  return ctx
}

// ---- 假保存源：任意路径都回 SAVED 字节，记录请求次数 ----
let fetchCount = 0
const fakeSource = http.createServer((_req, res) => {
  fetchCount += 1
  res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': SAVED.length })
  res.end(SAVED)
})
await new Promise((resolve) => fakeSource.listen(0, '127.0.0.1', resolve))
const FAKE_URL = `http://127.0.0.1:${fakeSource.address().port}/saved-content`
const DEAD_URL = 'http://127.0.0.1:1/unreachable'

const tmpDocs = path.join(tmpRoot, 'docs')
const tmpSettings = path.join(tmpRoot, 'settings')
mkdirSync(tmpDocs, { recursive: true })
mkdirSync(tmpSettings, { recursive: true })
const probePath = path.join(tmpDocs, 'probe.docx')
writeFileSync(probePath, ORIGINAL)
const docId = docIdOf(probePath)
const lastCbFile = path.join(tmpSettings, 'last-callback.json')
const readLastCb = () => JSON.parse(readFileSync(lastCbFile, 'utf8'))
const noSavingTmp = () => readdirSync(tmpDocs).filter((n) => n.includes('.saving-'))

const logs = []
const ctx = makeCtx(logs)
let port = await freePort()
let disposeErr = null
let failure = null

try {
  // ======================= 用例 1：verifyJwt / extractRequestToken 纯函数 =======================
  await check('1 verifyJwt 纯函数：自签回原 payload；改段/错 secret/alg:none/两段/空串/非对象 payload → undefined', async () => {
    const payload = { key: 'k'.repeat(20), status: 2, url: FAKE_URL }
    const token = signJwt(SECRET, payload)
    assert.deepEqual(verifyJwt(token, SECRET), payload, '自签 token 应验回原 payload')
    // 改 payload 段
    const parts = token.split('.')
    const tampered = signJwt(SECRET, { ...payload, status: 6 }).split('.')
    assert.equal(verifyJwt(`${parts[0]}.${tampered[1]}.${parts[2]}`, SECRET), undefined, '改 payload 应失效')
    // 改签名段
    assert.equal(verifyJwt(`${parts[0]}.${parts[1]}.${parts[2].slice(0, -1)}${parts[2].endsWith('A') ? 'B' : 'A'}`, SECRET), undefined, '改签名应失效')
    // 换 secret
    assert.equal(verifyJwt(token, 'wrong-secret'), undefined, '错 secret 应失效')
    assert.equal(verifyJwt(token, ''), undefined, '空 secret → undefined')
    assert.equal(verifyJwt(token, null), undefined, '非字符串 secret → undefined')
    // alg:none 花招（正确签名但 alg 不是 HS256）
    const b = (o) => Buffer.from(JSON.stringify(o)).toString('base64url')
    const noneTok = `${b({ alg: 'none', typ: 'JWT' })}.${b(payload)}.`
    assert.equal(verifyJwt(noneTok, SECRET), undefined, 'alg:none 应拒绝')
    const none2 = `${b({ alg: 'none' })}.${b(payload)}.x`
    assert.equal(verifyJwt(none2, SECRET), undefined, 'alg:none + 任意签名应拒绝')
    // 大小写严格：小写 hs256 / HS512 都不认
    const { createHmac } = await import('node:crypto')
    const p = b(payload)
    const lowerH = b({ alg: 'hs256', typ: 'JWT' })
    const lowerSig = createHmac('sha256', SECRET).update(`${lowerH}.${p}`).digest('base64url')
    assert.equal(verifyJwt(`${lowerH}.${p}.${lowerSig}`, SECRET), undefined, 'alg 必须严格 HS256')
    // 结构异常
    assert.equal(verifyJwt('a.b', SECRET), undefined, '两段 → undefined')
    assert.equal(verifyJwt('a.b.c.d', SECRET), undefined, '四段 → undefined')
    assert.equal(verifyJwt('..', SECRET), undefined, '段空 → undefined')
    assert.equal(verifyJwt('', SECRET), undefined, '空串 → undefined')
    assert.equal(verifyJwt(null, SECRET), undefined, '非字符串 → undefined')
    assert.equal(verifyJwt(12345, SECRET), undefined, '数字 → undefined')
    assert.equal(verifyJwt(`${parts[0]}.${parts[1]}.`, SECRET), undefined, '空签名段 → undefined')
    // 非对象 payload：数组 / 字符串 / null 数字
    for (const bad of [[1, 2, 3], 'str', null, 42]) {
      const badTok = signJwt(SECRET, bad)
      assert.equal(verifyJwt(badTok, SECRET), undefined, `非对象 payload ${JSON.stringify(bad)} → undefined`)
    }
    // Step 2 起：数值 exp 过期要拒（允许 60 s 容差）；不带 exp 或 exp 非数值照旧通过
    const expired = signJwt(SECRET, { ...payload, exp: 1 })
    assert.equal(verifyJwt(expired, SECRET), undefined, '数值 exp 已过期 → undefined（60 s 容差外）')
    const noExp = signJwt(SECRET, payload)
    assert.deepEqual(verifyJwt(noExp, SECRET), payload, '不带 exp 的 token 照旧通过')
    const strExp = signJwt(SECRET, { ...payload, exp: 'abc' })
    assert.deepEqual(verifyJwt(strExp, SECRET), { ...payload, exp: 'abc' }, 'exp 非有限数值 → 按不带 exp 处理')

    // extractRequestToken 形态
    const reqBearer = { headers: { authorization: `Bearer ${token}` } }
    const reqBare = { headers: { authorization: token } }
    const reqArr = { headers: { authorization: [`Bearer ${token}`, 'Bearer nope'] } }
    const reqNone = { headers: {} }
    assert.deepEqual(extractRequestToken(reqBearer, {}, SECRET), payload, 'Authorization: Bearer <jwt>')
    assert.deepEqual(extractRequestToken(reqBare, {}, SECRET), payload, '原始 Authorization（无 Bearer）')
    assert.deepEqual(extractRequestToken(reqArr, {}, SECRET), payload, '数组 Authorization 取第一个')
    assert.deepEqual(extractRequestToken(reqNone, { token }, SECRET), payload, 'body.token 兜底')
    assert.equal(extractRequestToken(reqNone, {}, SECRET), undefined, '无 token → undefined')
    assert.equal(extractRequestToken({ headers: { authorization: `Bearer ${signJwt('wrong', payload)}` } }, { token }, SECRET), undefined, 'Authorization 错误时不回退 body.token')
    assert.equal(extractRequestToken(reqNone, { token: signJwt('wrong', payload) }, SECRET), undefined, 'body.token 错签 → undefined')
    assert.equal(extractRequestToken(reqNone, { token: '' }, SECRET), undefined, 'body.token 空串 → undefined')
    assert.equal(extractRequestToken(reqNone, { token: 123 }, SECRET), undefined, 'body.token 非字符串 → undefined')
    assert.equal(extractRequestToken(reqBearer, { token }, 'other'), undefined, 'secret 不匹配 → undefined')
    assert.equal(extractRequestToken(reqNone, { token: 'x' }, SECRET), undefined, '垃圾 token → undefined')
    // 不读 query 里的 token
    const reqQuery = { headers: {}, url: `/callback/x?token=${token}` }
    assert.equal(extractRequestToken(reqQuery, {}, SECRET), undefined, 'query.token 不参与')

    // 回调 payload 的两种外层：裸 payload 与 { payload: {...} }（带未过期的数值 exp，Step 2 起会校验）
    const wrapped = { payload: { key: 'abc', status: 2 }, exp: Math.floor(Date.now() / 1000) + 60 }
    assert.deepEqual(verifyJwt(signJwt(SECRET, wrapped), SECRET), wrapped, '外层包 payload 的 claims 原样返回（解包在 handleCallback）')
  })

  // ---- 起桥接：jwt 默认 ----
  apply(ctx, { jwtSecret: SECRET, settingsDir: tmpSettings, workspaceDir: tmpDocs, docPort: port, docserverUrl: 'http://127.0.0.1:1' })
  await ctx._effects[0]
  await waitListening(port)
  assert.equal(ctx._tools.length, 15, '应注册 15 个 office_* 工具（旧 6 个 + 快照/软锁 6 个 + 结构工具 3 个）')
  assert.deepEqual(ctx._tools.map((t) => t.name).sort(), ['office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status', 'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot', 'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc', 'office_status', 'office_unlock'], '工具名集合：旧 6 个 + 快照/软锁 6 个 + 结构工具 3 个')

  // 准备文档：/open（无 Origin，服务器调用放行）→ editorUrl → 从 HTML 取 key
  const openRes = await request(port, 'GET', `/open?path=${encodeURIComponent(probePath)}`)
  assert.equal(openRes.status, 200, `open 应 200，实际 ${openRes.status} ${openRes.text}`)
  assert.equal(openRes.json.id, docId, '/open 返回的 id 应 = sha256(路径) 前 16 位')
  const editorRes = await request(port, 'GET', openRes.json.editorUrl.replace(`http://127.0.0.1:${port}`, ''))
  assert.equal(editorRes.status, 200, '/editor 应 200')
  const m = editorRes.text.match(/"key":"([0-9a-f]+)"/)
  assert.ok(m, '编辑页内嵌 config 应含 "key"')
  const KEY = m[1]
  // 验证 config.token 仍是 DS JWT（未改 renderEditorPage 的签名逻辑），且同一把 secret 可验
  const cfgTokenMatch = editorRes.text.match(/"token":"([A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)"/)
  assert.ok(cfgTokenMatch, '编辑页 config.token 应存在')
  assert.ok(verifyJwt(cfgTokenMatch[1], SECRET), 'config.token 应可用同一把 secret 验签（签名逻辑未变）')
  let keyCount = 0

  // ======================= 用例 2：无 token 回调 =======================
  await check('2 回调无 token → 403；原文件不变；last-callback.json 不存在；日志有 JWT 校验失败 warn', async () => {
    assert.ok(!existsSync(lastCbFile), '起始时 last-callback.json 不应存在')
    const before = fetchCount
    const r = await postCallback(port, docId, { bodyObj: { key: KEY, status: 2, url: FAKE_URL } })
    assert.equal(r.status, 403, `无 token 应 403，实际 ${r.status}`)
    assert.equal(r.json.error, 1)
    assert.equal(r.json.message, 'invalid token')
    assert.deepEqual(readFileSync(probePath), ORIGINAL, '原文件字节应仍是 ORIGINAL')
    assert.equal(fetchCount, before, '假保存源不应收到下载请求')
    assert.ok(!existsSync(lastCbFile), '验签失败不应写 last-callback.json')
    assert.equal(noSavingTmp().length, 0, '不应残留 .saving-* 临时文件')
    assert.ok(logs.some((l) => l.includes('回调 JWT 校验失败')), 'plugin 日志应有 JWT 校验失败 warn')
    keyCount = 0
  })

  // ======================= 用例 3：错签名回调 =======================
  await check('3 回调错签名（wrong-secret 签）→ 403；原文件不变；不污染 lastCallback', async () => {
    const badTok = signJwt('wrong-secret', { key: KEY, status: 2, url: FAKE_URL })
    const before = fetchCount
    const r = await postCallback(port, docId, { token: badTok })
    assert.equal(r.status, 403, `错签应 403，实际 ${r.status}`)
    assert.deepEqual(readFileSync(probePath), ORIGINAL, '原文件不变')
    assert.equal(fetchCount, before, '不下载')
    assert.ok(!existsSync(lastCbFile), '错签不应写 last-callback.json')
  })

  // ======================= 用例 4：Bearer 合法回调 =======================
  await check('4 Bearer 合法回调（status 2）→ 200 {error:0}，原文件替换为 NEW-SAVED，lastCallback 落盘且不泄露 secret/token', async () => {
    const token = signJwt(SECRET, { key: KEY, status: 2, url: FAKE_URL })
    const r = await postCallback(port, docId, { token })
    assert.equal(r.status, 200, `应 200，实际 ${r.status} ${r.text}`)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, '原文件应被替换为 NEW-SAVED 字节')
    assert.ok(existsSync(lastCbFile), 'last-callback.json 应存在')
    const lc = readLastCb()
    assert.equal(lc.status, 2)
    assert.equal(lc.saved, true)
    assert.equal(lc.error, null)
    assert.equal(lc.docId, docId)
    assert.equal(lc.key, KEY)
    assert.equal(lc.statusText, '文档已就绪保存，可以下载')
    assert.equal(lc.url, FAKE_URL)
    assert.ok(typeof lc.at === 'string' && !Number.isNaN(Date.parse(lc.at)), 'at 应为 ISO 时间')
    assert.equal(lc.auth, 'jwt')
    // 不泄露
    const rawFile = readFileSync(lastCbFile, 'utf8')
    for (const forbidden of [SECRET, token, token.split('.')[2]]) {
      assert.ok(!rawFile.includes(forbidden), 'last-callback.json 不应含 secret / token / 签名段')
    }
    assert.ok(!('token' in lc) && !('authorization' in lc) && !('jwtSecret' in lc), '不应含 token/authorization/jwtSecret 字段')
    assert.equal(noSavingTmp().length, 0, '不应残留 .saving-* 临时文件')
    // 日志不泄露
    const logText = readFileSync(path.join(tmpSettings, 'plugin.log'), 'utf8')
    assert.ok(!logText.includes(SECRET), 'plugin.log 不应含 secret')
    assert.ok(!logText.includes(token), 'plugin.log 不应含 token 原文')
    assert.ok(!logText.includes(token.split('.')[2]), 'plugin.log 不应含签名段')
  })

  // ======================= 用例 5：body.token 与裸 Authorization =======================
  await check('5a body.token 形态（无 Authorization 头，status 6）→ 200 且写回成功', async () => {
    writeFileSync(probePath, Buffer.from('WIPED-BEFORE-BODY-TOKEN'))
    const token = signJwt(SECRET, { key: KEY, status: 6, url: FAKE_URL })
    const r = await postCallback(port, docId, { bodyObj: { key: KEY, status: 6, url: FAKE_URL, token } })
    assert.equal(r.status, 200, `应 200，实际 ${r.status} ${r.text}`)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, 'body.token 形态应写回成功')
    const lc = readLastCb()
    assert.equal(lc.status, 6)
    assert.equal(lc.statusText, '强制保存（force save）')
    assert.equal(lc.saved, true)
    assert.equal(lc.error, null)
    const rawFile = readFileSync(lastCbFile, 'utf8')
    assert.ok(!rawFile.includes(token) && !rawFile.includes(SECRET), 'body.token 也不得进 last-callback.json')
    // 注意：body 里带 token 也不应把 token 存进 lastCallback —— 只接受白名单字段
    assert.ok(!rawFile.includes('"token"'), 'last-callback.json 不应出现 token 字段')
    assert.equal(noSavingTmp().length, 0)
  })

  await check('5b 原始 Authorization（无 Bearer 前缀，status 6）→ 200 且写回成功', async () => {
    writeFileSync(probePath, Buffer.from('WIPED-BEFORE-RAW-AUTH'))
    const token = signJwt(SECRET, { key: KEY, status: 6, url: FAKE_URL })
    const r = await postCallback(port, docId, { headers: { Authorization: token } })
    assert.equal(r.status, 200, `应 200，实际 ${r.status} ${r.text}`)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, '裸 Authorization 应写回成功')
    assert.equal(readLastCb().saved, true)
    assert.equal(noSavingTmp().length, 0)
  })

  await check('5c 外层包 payload 的 claims（{payload:{key,status,url}}）也能解包处理', async () => {
    writeFileSync(probePath, Buffer.from('WIPED-BEFORE-WRAPPED'))
    const token = signJwt(SECRET, { payload: { key: KEY, status: 2, url: FAKE_URL }, exp: Math.floor(Date.now() / 1000) + 60 })
    const r = await postCallback(port, docId, { token })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED, 'claims.payload 形态应写回成功')
    assert.equal(readLastCb().saved, true)
    // 恢复一份 ORIGINAL 供后续用例做「不变」对照
    writeFileSync(probePath, ORIGINAL)
    assert.deepEqual(readFileSync(probePath), ORIGINAL)
  })

  // 重新 /open 一次：每次 /open 都会换一代新的随机 key，渲染编辑页拿到的就是这一代（Step 2 语义）
  const openRes2 = await request(port, 'GET', `/open?path=${encodeURIComponent(probePath)}`)
  assert.equal(openRes2.status, 200)
  const editorRes2 = await request(port, 'GET', openRes2.json.editorUrl.replace(`http://127.0.0.1:${port}`, ''))
  const KEY2 = editorRes2.text.match(/"key":"([0-9a-f]+)"/)[1]
  assert.notEqual(KEY2, KEY, '重新 /open 并渲染编辑页应得到新的一代 key')
  const oldKey = KEY
  keyCount = 0
  const fetchBeforeStale = fetchCount

  // ======================= 用例 6：key 不匹配 =======================
  await check('6 签名正确但 key 不匹配（32 个 0）→ 200 {error:0}；不写盘不下载；lastCallback.error 指明 stale key', async () => {
    const beforeBytes = readFileSync(probePath)
    const token = signJwt(SECRET, { key: '0'.repeat(32), status: 2, url: FAKE_URL })
    const r = await postCallback(port, docId, { token })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, 'key 不匹配时原文件字节不变')
    assert.equal(fetchCount, fetchBeforeStale, 'key 不匹配时假保存源不应收到下载请求')
    const lc = readLastCb()
    assert.ok(typeof lc.error === 'string' && lc.error.length > 0, 'lastCallback.error 应非空')
    assert.ok(/stale key/i.test(lc.error), `lastCallback.error 应指明 stale key，实际 ${lc.error}`)
    assert.equal(lc.saved, false)
    assert.equal(lc.status, 2)
    assert.equal(lc.key, '0'.repeat(32))
    assert.equal(noSavingTmp().length, 0)
  })

  // ======================= 用例 7：status 4 无改动关闭 =======================
  await check('7 status 4（有效 token、正确 key、无 url）→ 200 {error:0}；原文件不变；lastCallback.status===4', async () => {
    const beforeBytes = readFileSync(probePath)
    const beforeFetch = fetchCount
    const token = signJwt(SECRET, { key: KEY2, status: 4 })
    const r = await postCallback(port, docId, { token })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), beforeBytes, 'status 4 不碰文件')
    assert.equal(fetchCount, beforeFetch, 'status 4 不下载')
    const lc = readLastCb()
    assert.equal(lc.status, 4)
    assert.equal(lc.statusText, '文档被无改动关闭')
    assert.equal(lc.saved, false)
    assert.equal(lc.error, null)
    assert.equal(lc.url, null)
  })

  await check('7b 其它状态（1/3/7/未知 99）只记录不写盘；未知文档走 unknown document 且仍回 200 {error:0}', async () => {
    const beforeBytes = readFileSync(probePath)
    for (const [st, text] of [[1, '文档被打开（仅通知）'], [3, '保存出错'], [7, '强制保存出错'], [99, '未知状态 99']]) {
      const token = signJwt(SECRET, { key: KEY2, status: st })
      const r = await postCallback(port, docId, { token })
      assert.equal(r.status, 200)
      assert.deepEqual(r.json, { error: 0 })
      const lc = readLastCb()
      assert.equal(lc.status, st)
      assert.equal(lc.statusText, text)
      assert.equal(lc.saved, false)
      assert.equal(lc.error, null)
      assert.deepEqual(readFileSync(probePath), beforeBytes, `status ${st} 不动文件`)
    }
    // 未知文档：签名有效但 docId 不存在
    const ghostId = 'f'.repeat(16)
    const token = signJwt(SECRET, { key: KEY2, status: 2, url: FAKE_URL })
    const beforeFetch = fetchCount
    const r = await postCallback(port, ghostId, { token })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.equal(fetchCount, beforeFetch, '未知文档不下载')
    const lc = readLastCb()
    assert.equal(lc.error, 'unknown document')
    assert.equal(lc.saved, false)
    assert.equal(lc.docId, ghostId)
    assert.equal(lc.status, 2)
    assert.equal(lc.statusText, '文档已就绪保存，可以下载')
    // 恢复为 status 4 作为后面用例的基线
    await postCallback(port, docId, { token: signJwt(SECRET, { key: KEY2, status: 4 }) })
    assert.equal(readLastCb().status, 4)
  })

  await check('7c 非 POST 回调 → 405；坏 JSON → 400 且不写盘', async () => {
    const g = await request(port, 'GET', `/callback/${docId}`)
    assert.equal(g.status, 405)
    assert.equal(g.json.error, 'method not allowed')
    const bad = await request(port, 'POST', `/callback/${docId}`, { headers: { 'Content-Type': 'application/json' }, body: '{not-json' })
    assert.equal(bad.status, 400)
    assert.equal(bad.json.error, 'invalid json')
    assert.equal(readLastCb().status, 4, '坏 JSON 不应更新 lastCallback')
  })

  // ======================= 用例 8：下载源不可达 → error:1 =======================
  await check('8 保存源不可达（127.0.0.1:1）但 token/key 有效 → 200 {error:1}；原文件不变；无 .saving 残留；error 记录', async () => {
    writeFileSync(probePath, Buffer.from('ORIGINAL-FOR-UNREACHABLE'))
    const beforeBytes = readFileSync(probePath)
    const token = signJwt(SECRET, { key: KEY2, status: 2, url: DEAD_URL })
    const r = await postCallback(port, docId, { token })
    assert.equal(r.status, 200)
    assert.equal(r.json.error, 1, `写回失败必须回 {error:1}，实际 ${r.text}`)
    assert.deepEqual(readFileSync(probePath), beforeBytes, '下载失败原文件应原样不动')
    assert.equal(noSavingTmp().length, 0, '不应残留 .saving-* 临时文件')
    const lc = readLastCb()
    assert.ok(typeof lc.error === 'string' && lc.error.length > 10, 'lastCallback.error 应记录失败原因')
    assert.equal(lc.saved, false)
    assert.equal(lc.status, 2)
    assert.ok(!/test-secret/.test(JSON.stringify(lc)), 'error 文本不得泄露 secret')
    // 缺 url 时同样回 error:1
    const r2 = await postCallback(port, docId, { token: signJwt(SECRET, { key: KEY2, status: 6 }) })
    assert.equal(r2.status, 200)
    assert.equal(r2.json.error, 1, 'status 6 缺 url 应回 error:1')
    assert.ok(/missing content\.url/.test(readLastCb().error), 'lastCallback.error 应指明 missing content.url')
    assert.deepEqual(readFileSync(probePath), beforeBytes, '缺 url 原文件不动')
    // 合法保存一次恢复到 SAVED，供最后的 lastCallback 断言
    const token3 = signJwt(SECRET, { key: KEY2, status: 6, url: FAKE_URL })
    const r3 = await postCallback(port, docId, { token: token3 })
    assert.deepEqual(r3.json, { error: 0 })
    assert.deepEqual(readFileSync(probePath), SAVED)
  })

  // ======================= 用例 10：来源校验 =======================
  await check('10a POST /upload 带 evil Origin → 403 且 docsDir 不生成 x.docx；带本机 Origin 放行；无 Origin 放行', async () => {
    const evil = await request(port, 'POST', '/upload?name=x.docx', {
      headers: { Origin: 'https://evil.example', 'Content-Type': 'application/octet-stream' }, body: 'EVIL-UPLOAD',
    })
    assert.equal(evil.status, 403)
    assert.deepEqual(evil.json, { error: 'untrusted origin' })
    assert.ok(!existsSync(path.join(tmpDocs, 'x.docx')), '被拒的上传不应在 docsDir 生成 x.docx')
    // 带 evil Referer / cross-site 同样拒（且不写盘）
    const evilRef = await request(port, 'POST', '/upload?name=xref.docx', { headers: { Referer: 'https://evil.example/page' }, body: 'EVIL' })
    assert.equal(evilRef.status, 403)
    assert.ok(!existsSync(path.join(tmpDocs, 'xref.docx')))
    const cross = await request(port, 'POST', '/upload?name=xcross.docx', { headers: { 'Sec-Fetch-Site': 'cross-site' }, body: 'EVIL' })
    assert.equal(cross.status, 403)
    assert.ok(!existsSync(path.join(tmpDocs, 'xcross.docx')))
    // 本机 Origin 3080 放行（右边栏上传）
    const ok3080 = await request(port, 'POST', '/upload?name=x.docx', {
      headers: { Origin: 'http://127.0.0.1:3080' }, body: 'LEGIT-UPLOAD-3080',
    })
    assert.equal(ok3080.status, 200, `本机 Origin 应放行，实际 ${ok3080.status} ${ok3080.text}`)
    assert.ok(existsSync(path.join(tmpDocs, 'x.docx')), 'x.docx 应已生成')
    assert.equal(readFileSync(path.join(tmpDocs, 'x.docx'), 'utf8'), 'LEGIT-UPLOAD-3080')
    // localhost:3080 放行
    const okLocal = await request(port, 'POST', '/upload?name=xlocal.docx', { headers: { Origin: 'http://localhost:3080' }, body: 'LEGIT-LOCAL' })
    assert.equal(okLocal.status, 200)
    assert.ok(existsSync(path.join(tmpDocs, 'xlocal.docx')))
    // 无 Origin（脚本/curl）放行
    const okNoOrigin = await request(port, 'POST', '/upload?name=xno.docx', { body: 'LEGIT-NO-ORIGIN' })
    assert.equal(okNoOrigin.status, 200)
    assert.ok(existsSync(path.join(tmpDocs, 'xno.docx')))
    // 注意：上传 x.docx 会让 docs 多出条目（openDoc），不影响 probe 的 key
  })

  await check('10b GET /open 带 evil Origin → 403；127.0.0.1:3080 / localhost:任意端口 放行；Sec-Fetch-Site: cross-site（无 Origin）→ 403', async () => {
    const q = `/open?path=${encodeURIComponent(probePath)}`
    const evil = await request(port, 'GET', q, { headers: { Origin: 'https://evil.example' } })
    assert.equal(evil.status, 403)
    assert.deepEqual(evil.json, { error: 'untrusted origin' })
    const evilRef = await request(port, 'GET', q, { headers: { Referer: 'http://evil.example/x' } })
    assert.equal(evilRef.status, 403)
    for (const o of ['http://127.0.0.1:3080', 'http://localhost:3080', 'http://127.0.0.1:49152', 'http://[::1]:3080']) {
      const r = await request(port, 'GET', q, { headers: { Origin: o } })
      if (o.includes('[::1]')) {
        // 规则只认 hostname ∈ {127.0.0.1, localhost}：IPv6 回环不在白名单 → 403（按规格）
        assert.equal(r.status, 403, 'IPv6 回环不在白名单')
      } else {
        assert.equal(r.status, 200, `本机来源 ${o} 应放行，实际 ${r.status}`)
        assert.equal(r.json.id, docId)
      }
    }
    // same-site（3080 → 3310 跨端口）不拒
    const sameSite = await request(port, 'GET', q, { headers: { 'Sec-Fetch-Site': 'same-site', Origin: 'http://127.0.0.1:3080' } })
    assert.equal(sameSite.status, 200, 'same-site 不应被拒')
    // 无 Origin 但有 Sec-Fetch-Site: cross-site（<img> 跨站 GET）→ 403
    const cross = await request(port, 'GET', q, { headers: { 'Sec-Fetch-Site': 'cross-site' } })
    assert.equal(cross.status, 403)
    // 无 Origin 无 Referer 无 Sec-Fetch-Site → 放行
    const server = await request(port, 'GET', q)
    assert.equal(server.status, 200)
    // sec-fetch-site: same-origin / none 放行
    for (const s of ['same-origin', 'none']) {
      const r = await request(port, 'GET', q, { headers: { 'Sec-Fetch-Site': s } })
      assert.equal(r.status, 200, `sec-fetch-site=${s} 应放行`)
    }
    // /docs 无 Origin → 200
    const docsRes = await request(port, 'GET', '/docs')
    assert.equal(docsRes.status, 200)
    assert.ok(Array.isArray(docsRes.json.docs))
  })

  await check('10c POST /browse 非本机来源 → 403（且不拉起浏览器）；本机来源 / 无 Origin 放行到拉起逻辑', async () => {
    // 只对拒绝分支断言；放行分支会真的拉起默认浏览器，这里不再触发（由 isTrustedDocRequest 纯函数覆盖放行）
    const q = `/browse?path=${encodeURIComponent(probePath)}`
    const evil = await request(port, 'POST', q, { headers: { Origin: 'https://evil.example', 'Content-Type': 'application/x-www-form-urlencoded' }, body: 'a=1' })
    assert.equal(evil.status, 403)
    assert.deepEqual(evil.json, { error: 'untrusted origin' })
    const cross = await request(port, 'POST', q, { headers: { 'Sec-Fetch-Site': 'cross-site' }, body: 'a=1' })
    assert.equal(cross.status, 403)
    const evilRef = await request(port, 'POST', q, { headers: { Referer: 'https://evil.example/form' }, body: 'a=1' })
    assert.equal(evilRef.status, 403)
    // 纯函数覆盖放行分支
    for (const o of ['http://127.0.0.1:3080', 'http://localhost:3080', 'http://127.0.0.1:45712']) {
      assert.equal(isTrustedDocRequest({ headers: { origin: o, 'sec-fetch-site': 'same-site' } }), true, `${o} 应可信`)
    }
    assert.equal(isTrustedDocRequest({ headers: {} }), true, '无来源头（服务器/脚本）应可信')
    assert.equal(isTrustedDocRequest({ headers: { referer: 'http://127.0.0.1:3080/docs' } }), true, '本机 Referer 应可信')
    assert.equal(isTrustedDocRequest({ headers: { origin: 'null' } }), false, 'Origin: null 应拒绝')
    assert.equal(isTrustedDocRequest({ headers: { origin: 'file:///D:/x.html' } }), false, 'file:// Origin 应拒绝')
    assert.equal(isTrustedDocRequest({ headers: { origin: 'http://127.0.0.1.evil.example' } }), false, '前缀伪装主机应拒绝')
    assert.equal(isTrustedDocRequest({ headers: { origin: 'http://evil.example/?u=http://127.0.0.1:3080' } }), false, '查询串夹带本机地址应拒绝')
    assert.equal(isTrustedDocRequest({ headers: { origin: 'https://127.0.0.1:8443' } }), true, 'https 回环任意端口应可信')
  })

  // ======================= 用例 11：CORS 回归 =======================
  await check('11 CORS：127.0.0.1:3080 的 GET /status 有 ACAO 回显；OPTIONS /upload → 204 且 ACAO 回显；evil Origin 的 /docs 无 ACAO 且仍 200', async () => {
    const st = await request(port, 'GET', '/status', { headers: { Origin: 'http://127.0.0.1:3080' } })
    assert.equal(st.status, 200)
    assert.equal(st.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')
    assert.equal(st.headers.vary, 'Origin')
    const stLocal = await request(port, 'GET', '/status', { headers: { Origin: 'http://localhost:3099' } })
    assert.equal(stLocal.headers['access-control-allow-origin'], 'http://localhost:3099')
    const stDocs = await request(port, 'GET', '/docs', { headers: { Origin: 'http://127.0.0.1:3080' } })
    assert.equal(stDocs.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')
    const opt = await request(port, 'OPTIONS', '/upload', { headers: { Origin: 'http://127.0.0.1:3080', 'Access-Control-Request-Method': 'POST' } })
    assert.equal(opt.status, 204)
    assert.equal(opt.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')
    assert.equal(opt.headers['access-control-allow-methods'], 'GET, POST, OPTIONS')
    assert.ok(String(opt.headers['access-control-allow-headers'] || '').includes('Content-Type'))
    // evil Origin：/docs 仍 200 且没有 ACAO（浏览器自己会拦响应；服务端不拒绝只读 /docs）
    const evilDocs = await request(port, 'GET', '/docs', { headers: { Origin: 'https://evil.example' } })
    assert.equal(evilDocs.status, 200)
    assert.equal(evilDocs.headers['access-control-allow-origin'], undefined, 'evil Origin 不应拿到 ACAO')
    // /docs /status 不因 Origin 被拒
    assert.equal((await request(port, 'GET', '/docs', { headers: { Origin: 'https://evil.example' } })).status, 200)
    assert.equal((await request(port, 'GET', '/status', { headers: { Origin: 'https://evil.example' } })).status, 200)
  })

  // ======================= 用例 12：office_status 与 /status =======================
  // 10b 的多次 /open 每次都换一代新的随机 key（旧 key 立即失效）；这里重新 /open + 渲染一次，
  // 取当前会话的 key 作后续断言基线（与真实流程一致：/open 后紧跟着打开编辑页，首次渲染沿用 open 给的 key）。
  const openAndKey = async (p, absPath) => {
    const o = await request(p, 'GET', `/open?path=${encodeURIComponent(absPath)}`)
    assert.equal(o.status, 200)
    const ed = await request(p, 'GET', o.json.editorUrl.replace(`http://127.0.0.1:${p}`, ''))
    assert.equal(ed.status, 200)
    return ed.text.match(/"key":"([0-9a-f]+)"/)[1]
  }
  const ACTIVE_KEY = await openAndKey(port, probePath)
  assert.ok(ACTIVE_KEY && ACTIVE_KEY !== KEY2, '重新打开并渲染后应得到新的当前 key（随机 32 hex，/open 时 mint）')

  await check('12 office_status 返回 lastCallback（status 与最后一次有效回调一致）；GET /status 含 lastCallback 且 docserverHealthy 是 boolean', async () => {
    // 最后一次有效回调是 8 末尾的 status 6 成功保存
    const spec = ctx._tools.find((t) => t.name === 'office_status')
    assert.ok(spec, '应注册 office_status 工具')
    assert.deepEqual(ctx._tools.map((t) => t.name).sort(), ['office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status', 'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot', 'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc', 'office_status', 'office_unlock'], '工具名集合：旧 6 个都在 + 快照/软锁 6 个 + 结构工具 3 个（共 15 个）')
    const out = await spec.execute({})
    assert.ok(out && typeof out === 'object')
    assert.ok('lastCallback' in out, 'office_status 应含 lastCallback 字段')
    assert.equal(out.lastCallback.status, 6)
    assert.equal(out.lastCallback.saved, true)
    assert.equal(out.lastCallback.error, null)
    assert.equal(out.lastCallback.statusText, '强制保存（force save）')
    assert.equal(out.lastCallback.docId, docId)
    assert.equal(out.lastCallback.key, KEY2)
    assert.ok(!JSON.stringify(out).includes(SECRET), 'office_status 返回值不得含 secret')
    assert.ok(!JSON.stringify(out).includes('eyJ'), 'office_status 返回值不得含 JWT')
    const s = await request(port, 'GET', '/status')
    assert.equal(s.status, 200)
    assert.equal(typeof s.json.docserverHealthy, 'boolean', 'docserverHealthy 必为 boolean（discoverBase 依赖）')
    assert.ok('lastCallback' in s.json, '/status 应含 lastCallback')
    assert.deepEqual(s.json.lastCallback, out.lastCallback, '/status 与 office_status 的 lastCallback 应一致')
    for (const k of ['docserver', 'docserverHealthy', 'docPort', 'docsDir', 'registered']) assert.ok(k in s.json, `/status 原有字段 ${k} 保持`)
    assert.equal(s.json.docPort, port)
    // last-callback.json 解析后与暴露的一致
    assert.deepEqual(readLastCb(), out.lastCallback)
    // 设置页 buildStatus（/dsh-onlyoffice/status 路由）的 bridge 里也有 lastCallback
    const statusRoute = ctx._routes.find((r) => r.path === '/dsh-onlyoffice/status')
    assert.ok(statusRoute, '设置页 status 路由存在（路由表未变）')
    assert.equal(ctx._routes.length, 7, '仍注册 7 条设置页路由')
    const res = { statusCode: 0, headers: {}, setHeader(k, v) { this.headers[k] = v }, end(b) { this.body = b } }
    await statusRoute.handler({ method: 'GET', headers: {} }, res)
    const built = JSON.parse(res.body)
    assert.ok(built.bridge && 'lastCallback' in built.bridge, 'buildStatus().bridge.lastCallback 存在')
    assert.equal(built.bridge.lastCallback.status, 6)
    assert.equal(built.bridge.active, true)
    assert.equal(built.plugin.version, '1.2.2', '版本为 1.2.2')
  })

  // ======================= 重启后：lastCallback 与编辑会话都从 settingsDir 恢复 =======================
  await check('13 重启桥接后 lastCallback 从 last-callback.json 恢复，且会话从 doc-sessions.json 恢复：旧 key 回调仍可写盘；从未登记的 docId 才走 unknown document', async () => {
    // 模拟重启：换 port 重新 apply 一个新实例，指向同一 settingsDir/docs
    const port2 = await freePort()
    const logs2 = []
    const ctx2 = makeCtx(logs2)
    apply(ctx2, { jwtSecret: SECRET, settingsDir: tmpSettings, workspaceDir: tmpDocs, docPort: port2, docserverUrl: 'http://127.0.0.1:1' })
    await ctx2._effects[0]
    try {
      await waitListening(port2)
      const spec2 = ctx2._tools.find((t) => t.name === 'office_status')
      const out2 = await spec2.execute({})
      assert.ok(out2.lastCallback, '新实例应恢复 lastCallback')
      assert.equal(out2.lastCallback.status, 6)
      assert.equal(out2.lastCallback.saved, true)
      const s2 = await request(port2, 'GET', '/status')
      assert.equal(s2.json.lastCallback.status, 6)
      // Step 2：会话从 doc-sessions.json 恢复 → registered 含 probePath 且 key 仍是 ACTIVE_KEY
      const reg2 = out2.registered.find((d) => d.path === probePath)
      assert.ok(reg2, '重启后 office_status.registered 应仍含 probePath')
      assert.equal(reg2.key, ACTIVE_KEY, '重启后会话 key 应恢复为 ACTIVE_KEY')
      // 旧编辑页仍持有 ACTIVE_KEY：新实例用恢复的会话接受它并写盘（不再是 unknown document）
      const token = signJwt(SECRET, { key: ACTIVE_KEY, status: 2, url: FAKE_URL })
      const r = await postCallback(port2, docId, { token })
      assert.equal(r.status, 200)
      assert.deepEqual(r.json, { error: 0 })
      assert.deepEqual(readFileSync(probePath), SAVED, '重启后旧 key 回调应写盘成功（内容为 SAVED）')
      assert.equal(noSavingTmp().length, 0, '重启后写回不应残留 .saving-* 临时文件')
      const lc = readLastCb()
      assert.equal(lc.saved, true)
      assert.equal(lc.error, null)
      assert.equal(lc.key, ACTIVE_KEY)
      assert.equal(lc.status, 2)
      // 真正未知的 docId（从未登记）：仍走 unknown document、不写盘、回 {error:0}
      const ghostId = 'e'.repeat(16)
      const beforeBytes = readFileSync(probePath)
      const rg = await postCallback(port2, ghostId, { token: signJwt(SECRET, { key: ACTIVE_KEY, status: 2, url: FAKE_URL }) })
      assert.equal(rg.status, 200)
      assert.deepEqual(rg.json, { error: 0 })
      assert.deepEqual(readFileSync(probePath), beforeBytes, '未知文档回调不应写盘')
      const lcg = readLastCb()
      assert.equal(lcg.error, 'unknown document')
      assert.equal(lcg.saved, false)
      assert.equal(lcg.docId, ghostId)
      assert.ok(logs2.some((l) => l.includes('未知文档')), '应有未知文档 warn')
    } finally {
      await ctx2._dispose()
    }
  })

  await check('14 callbackAuth 其它值（如 "JWT"/"yes"/空）一律按 jwt；默认缺省为 jwt', async () => {
    // 恢复 lastCallback 为 status 6（新实例在用例 13 里写成了 unknown document）
    const token = signJwt(SECRET, { key: ACTIVE_KEY, status: 6, url: FAKE_URL })
    const r = await postCallback(port, docId, { token })
    assert.deepEqual(r.json, { error: 0 })
    assert.equal(readLastCb().saved, true, `恢复基线应保存成功，实际 lastCallback=${readFileSync(lastCbFile, 'utf8')}`)
    assert.equal(readLastCb().key, ACTIVE_KEY)
    for (const authVal of ['jwt', 'JWT', 'yes', '', 'offx']) {
      const p = await freePort()
      const c = makeCtx([])
      apply(c, { jwtSecret: SECRET, settingsDir: path.join(tmpRoot, `s-${authVal || 'empty'}`), workspaceDir: tmpDocs, docPort: p, docserverUrl: 'http://127.0.0.1:1', callbackAuth: authVal })
      await c._effects[0]
      try {
        await waitListening(p)
        const res = await request(p, 'POST', `/callback/${'a'.repeat(16)}`, { headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ status: 2, url: FAKE_URL }) })
        assert.equal(res.status, 403, `callbackAuth=${JSON.stringify(authVal)} 应按 jwt 拒无 token 回调`)
      } finally {
        await c._dispose()
      }
    }
  })
} catch (e) {
  failure = e
} finally {
  // 关闭第一个桥接（即便中途失败也要释放端口）
  try { await ctx._dispose() } catch (e) { disposeErr = e }
}

// ======================= 用例 9：callbackAuth 'off'（独立实例） =======================
if (!failure) {
  try {
    await check('9 callbackAuth:"off" 实例：无 token 的 status 2 回调写入成功；启动日志有「回调验签已关闭」warn；仍有来源校验与 lastCallback', async () => {
      const docs9 = path.join(tmpRoot, 'docs-off')
      const settings9 = path.join(tmpRoot, 'settings-off')
      mkdirSync(docs9, { recursive: true })
      mkdirSync(settings9, { recursive: true })
      const p9 = await freePort()
      const logs9 = []
      const c9 = makeCtx(logs9)
      apply(c9, { jwtSecret: SECRET, settingsDir: settings9, workspaceDir: docs9, docPort: p9, docserverUrl: 'http://127.0.0.1:1', callbackAuth: 'off' })
      await c9._effects[0]
      try {
        await waitListening(p9)
        assert.ok(logs9.some((l) => l.includes('回调验签已关闭') && /callbackAuth=off/.test(l)), '应输出「回调验签已关闭」warn')
        assert.ok(logs9.some((l) => l.startsWith('WARN') && l.includes('回调验签已关闭')), '该提示级别应为 WARN')
        const pth = path.join(docs9, 'off.docx')
        writeFileSync(pth, Buffer.from('OFF-ORIGINAL'))
        const id = docIdOf(pth)
        const o = await request(p9, 'GET', `/open?path=${encodeURIComponent(pth)}`)
        assert.equal(o.status, 200)
        const ed = await request(p9, 'GET', o.json.editorUrl.replace(`http://127.0.0.1:${p9}`, ''))
        const k = ed.text.match(/"key":"([0-9a-f]+)"/)[1]
        // 无任何 token
        const r = await postCallback(p9, id, { bodyObj: { key: k, status: 2, url: FAKE_URL } })
        assert.equal(r.status, 200)
        assert.deepEqual(r.json, { error: 0 })
        assert.deepEqual(readFileSync(pth), SAVED, 'off 模式下无 token 回调应写入成功')
        const lc = JSON.parse(readFileSync(path.join(settings9, 'last-callback.json'), 'utf8'))
        assert.equal(lc.saved, true)
        assert.equal(lc.status, 2)
        assert.equal(lc.auth, 'off')
        assert.equal(lc.error, null)
        // off 也不泄露 jwtSecret
        assert.ok(!JSON.stringify(lc).includes(SECRET))
        // off 模式下来源校验仍在：evil Origin 的 /open 仍 403
        const evilOpen = await request(p9, 'GET', `/open?path=${encodeURIComponent(pth)}`, { headers: { Origin: 'https://evil.example' } })
        assert.equal(evilOpen.status, 403, 'callbackAuth=off 不得关闭来源校验')
      } finally {
        await c9._dispose()
      }
    })
  } catch (e) {
    failure = e
  }
}

// 关闭假保存源并清理临时目录
await new Promise((resolve) => fakeSource.close(resolve))
if (disposeErr && !failure) failure = disposeErr
try { rmSync(tmpRoot, { recursive: true, force: true }) } catch { /* Windows 句柄偶发占用，忽略 */ }
if (failure) {
  console.error(`\nFAILED dsh-OnlyOffice step1 selftest：${passed} passed before failure`)
  process.exit(1)
}
assert.ok(!existsSync(tmpRoot), '临时目录 tests/.tmp-step1 应已删除')
console.log(`\nOK   dsh-OnlyOffice step1 selftest: ${passed} cases passed`)
