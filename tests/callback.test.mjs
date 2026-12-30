// tests/callback.test.mjs —— Step 1 动态用例（node:test，单进程；真实 apply() + 真实 HTTP + 假 DS）
//
// 覆盖 §2.4：
//   1.1 三种合法 token 形态（裸 Authorization / Authorization: Bearer / body.token）→ 200 {error:0} 并写回 fake DS 当时发布的内容
//   1.2 无 token / 篡改签名 / 篡改 payload / 错密钥 → 403 {error:1}，原文件与 last-callback.json / office_status.lastCallback 不变，日志有 warn 且无 secret
//   1.3 旧会话 key → 200 {error:0} 但 stale key 不写盘不下载
//   1.4 非保存状态（1/3/4/7）→ 200 {error:0}，不写盘、不打快照、lastCallback.saved=false 且记录 status
//   1.5 last-callback.json 落盘与 office_status.lastCallback / GET /status.lastCallback 一致；重启同 settingsDir 仍可读；不含 token/secret
//   1.6（补充）未知文档 → 200 {error:0} + unknown document
//   1.7（补充）来源校验 / CORS 回归（/open /upload /docs /status / OPTIONS；不触发浏览器）

import { describe, test } from 'node:test'
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import path from 'node:path'
import { isTrustedDocRequest, signJwt } from '../index.js'
import { startFakeDs } from './helpers/fake-ds.mjs'
import { makeTempRoot, removeTempRoot, startOfficeBridge, postCallback } from './helpers/fake-ctx.mjs'

const SECRET = 'step4-callback-secret-not-real'
const ORIGINAL = Buffer.from('ORIGINAL-CALLBACK-DOC-BYTES-step4-0001')
const HEX32 = /^[0-9a-f]{32}$/
const docIdOf = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)

/** 每个用例独立：自己的 fake DS、临时根目录、桥接实例；t.after 负责收敛（失败也要清理）。 */
async function setup(t) {
  const ds = await startFakeDs()
  t.after(() => ds.stop())
  const root = makeTempRoot('callback')
  const settingsDir = path.join(root, 'settings')
  const docsDir = path.join(root, 'docs')
  mkdirSync(docsDir, { recursive: true })
  const docPath = path.join(docsDir, 'probe.docx')
  writeFileSync(docPath, ORIGINAL)
  const env = { ds, root, settingsDir, docsDir, docPath, docId: docIdOf(docPath), bridges: [] }
  env.start = async (extra = {}) => {
    const b = await startOfficeBridge({ jwtSecret: SECRET, docserverUrl: ds.url, settingsDir, workspaceDir: docsDir, ...extra })
    env.bridges.push(b)
    return b
  }
  env.bridge = await env.start()
  env.open = async () => {
    const r = await env.bridge.callTool('office_open', { path: docPath })
    assert.equal(r.ok, true)
    assert.match(r.key, HEX32)
    return r
  }
  t.after(async () => {
    const errs = []
    for (const b of env.bridges.slice().reverse()) { try { await b.dispose() } catch (e) { errs.push(e) } }
    try { removeTempRoot(root) } catch (e) { errs.push(e) }
    if (errs.length) throw new AggregateError(errs, 'callback 用例清理失败')
  })
  return env
}

const statusOf = (env) => env.bridge.callTool('office_status', {})

describe('Step 1 — 保存回调验签、来源与记录', () => {
  test('1.1 三种合法 token 形态（裸 Authorization / Bearer / body.token）均 200 {error:0} 并写回 fake DS 发布的内容（status 2 与 6）', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const { key } = await env.open()

    // ① 原始 Authorization（无 Bearer 前缀），status 2
    const v1 = Buffer.from('SAVED-V1-VIA-RAW-AUTHORIZATION-STEP4')
    const url1 = env.ds.publish(v1)
    const t1 = signJwt(SECRET, { key, status: 2, url: url1 })
    let r = await postCallback(env.bridge.port, env.docId, { token: t1, bearer: false })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), v1, '裸 Authorization 回调应把原文件替换为 fake DS 内容')
    let st = await statusOf(env)
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.status, 2)
    assert.equal(st.lastCallback.docId, env.docId)
    assert.equal(st.lastCallback.key, key)

    // ② Authorization: Bearer <jwt>，status 6
    const v2 = Buffer.from('SAVED-V2-VIA-BEARER-HEADER-STEP4')
    const url2 = env.ds.publish(v2)
    const t2 = signJwt(SECRET, { key, status: 6, url: url2 })
    r = await postCallback(env.bridge.port, env.docId, { token: t2 })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), v2)
    st = await statusOf(env)
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.status, 6)
    assert.equal(st.lastCallback.key, key)
    assert.equal(st.lastCallback.docId, env.docId)

    // ③ body.token（无 Authorization 头），status 2
    const v3 = Buffer.from('SAVED-V3-VIA-BODY-TOKEN-STEP4')
    const url3 = env.ds.publish(v3)
    const t3 = signJwt(SECRET, { key, status: 2, url: url3 })
    r = await postCallback(env.bridge.port, env.docId, { bodyObj: { key, status: 2, url: url3, token: t3 } })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), v3)
    st = await statusOf(env)
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.status, 2)
    assert.equal(st.lastCallback.key, key)
    assert.equal(st.lastCallback.url, url3)

    // 三次下载都指向 fake DS 发布的 URL；无临时文件残留
    const savedGets = env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/saved/'))
    assert.equal(savedGets.length, 3, 'fake DS 应收到三次保存内容下载')
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.saving-')), [], '不应残留 .saving-* 临时文件')
  })

  test('1.2 无 token / 篡改签名 / 篡改 payload / 错密钥签名 → 403 {error:1}，原文件与 lastCallback 均不变，日志有 warn 且不泄露 secret', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const { key } = await env.open()

    // 先发一条合法但不保存的 status 4，建立 lastCallback 基线
    let r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key, status: 4 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    const lastFile = path.join(env.settingsDir, 'last-callback.json')
    const baselineFile = readFileSync(lastFile)
    const baselineCb = (await statusOf(env)).lastCallback
    assert.equal(baselineCb.status, 4)
    assert.equal(baselineCb.saved, false)

    const published = Buffer.from('FORBIDDEN-CALLBACK-MUST-NEVER-LAND-IN-FILE')
    const url = env.ds.publish(published)
    const validToken = signJwt(SECRET, { key, status: 2, url })
    const parts = validToken.split('.')
    const lastChar = parts[2].slice(-1)
    const tamperedSig = `${parts[0]}.${parts[1]}.${parts[2].slice(0, -1)}${lastChar === 'A' ? 'B' : 'A'}`
    const otherPayload = signJwt(SECRET, { key, status: 2, url: url + '-tampered' }).split('.')[1]
    const tamperedPayload = `${parts[0]}.${otherPayload}.${parts[2]}`
    const wrongSecretToken = signJwt('other-secret-step4-not-real', { key, status: 2, url })

    const attempts = [
      ['无 token', { bodyObj: { key, status: 2, url } }],
      ['篡改签名', { token: tamperedSig }],
      ['篡改 payload', { token: tamperedPayload }],
      ['错密钥签名', { token: wrongSecretToken }],
    ]
    for (const [label, opts] of attempts) {
      const res = await postCallback(env.bridge.port, env.docId, opts)
      assert.equal(res.status, 403, `${label} 应回 403（实际 ${res.status}）`)
      assert.equal(typeof res.json, 'object')
      assert.equal(res.json.error, 1, `${label} 的 body.error 应为 1`)
      assert.deepEqual(readFileSync(env.docPath), ORIGINAL, `${label} 不得改目标原文件`)
      assert.deepEqual(readFileSync(lastFile), baselineFile, `${label} 不得更新 last-callback.json`)
      assert.deepEqual((await statusOf(env)).lastCallback, baselineCb, `${label} 不得更新 office_status.lastCallback`)
    }
    const savedGets = env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/saved/'))
    assert.equal(savedGets.length, 0, '被拒的回调不应去 fake DS 下载保存内容')
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.saving-')), [])

    // 日志：有 JWT 校验失败 warn，且不含期望 secret / 被拒 token
    assert.ok(env.bridge.logs.some((l) => l.startsWith('WARN') && l.includes('回调 JWT 校验失败')), '内存日志应有「回调 JWT 校验失败」WARN')
    for (const line of env.bridge.logs) assert.ok(!line.includes(SECRET), '日志不得包含 jwtSecret')
    const pluginLog = readFileSync(path.join(env.settingsDir, 'plugin.log'), 'utf8')
    assert.ok(pluginLog.includes('回调 JWT 校验失败'), 'plugin.log 应有「回调 JWT 校验失败」')
    assert.ok(!pluginLog.includes(SECRET))
    for (const tok of [tamperedSig, tamperedPayload, wrongSecretToken, validToken]) assert.ok(!pluginLog.includes(tok), 'plugin.log 不得包含 token 原文')
  })

  test('1.3 旧会话 key：合法签名但 claims.key 不匹配 → 200 {error:0}、原文件不变、lastCallback.error === stale key、saved === false、不下载', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const { key } = await env.open()
    const wrongKey = key === '0'.repeat(32) ? '1'.repeat(32) : '0'.repeat(32)
    const url = env.ds.publish(Buffer.from('STALE-KEY-MUST-NOT-BE-WRITTEN'))
    const r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: wrongKey, status: 2, url }) })
    assert.equal(r.status, 200, 'stale key 回 200 防 DS 重试风暴')
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), ORIGINAL, '旧 key 不得写盘')
    const st = await statusOf(env)
    assert.equal(st.lastCallback.error, 'stale key')
    assert.equal(st.lastCallback.saved, false)
    assert.equal(st.lastCallback.status, 2)
    assert.equal(st.lastCallback.key, wrongKey)
    assert.equal(st.lastCallback.docId, env.docId)
    assert.equal(env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/saved/')).length, 0, '旧 key 不应触发下载')
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.saving-')), [])
  })

  test('1.4 非保存状态（4 与 1/3/7）：200 {error:0}、原文件不变、lastCallback.saved === false、记录 status 与 statusText、不下载、不打快照', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const { key } = await env.open()
    const url = env.ds.publish(Buffer.from('MUST-NOT-BE-DOWNLOADED-FOR-NON-SAVE-STATUS'))
    const cases = [
      [1, '文档被打开（仅通知）'],
      [3, '保存出错'],
      [4, '文档被无改动关闭'],
      [7, '强制保存出错'],
    ]
    for (const [status, text] of cases) {
      const payload = { key, status }
      if (status !== 4) payload.url = url
      const r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, payload) })
      assert.equal(r.status, 200)
      assert.deepEqual(r.json, { error: 0 })
      assert.deepEqual(readFileSync(env.docPath), ORIGINAL, `status ${status} 不得碰原文件`)
      const st = await statusOf(env)
      assert.equal(st.lastCallback.status, status)
      assert.equal(st.lastCallback.statusText, text)
      assert.equal(st.lastCallback.saved, false)
      assert.equal(st.lastCallback.error, null)
      assert.equal(st.lastCallback.key, key)
      assert.equal(st.lastCallback.docId, env.docId)
      assert.equal(st.lastCallback.url, status === 4 ? null : url)
    }
    assert.equal(env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/saved/')).length, 0, '非保存状态不应下载')
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.saving-')), [], '不应产生保存临时文件')
    assert.equal(existsSync(path.join(env.settingsDir, 'snapshots')), false, '非保存状态不应产生自动快照')
  })

  test('1.5 last-callback.json 落盘并与 office_status.lastCallback / GET /status.lastCallback 一致；重启同 settingsDir 仍可读；不含 token/secret/Bearer', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const { key } = await env.open()
    const saved = Buffer.from('PERSISTED-SAVED-CONTENT-STEP4-CALLBACK')
    const url = env.ds.publish(saved)
    const userdata = { tag: 'step4', n: 7 }
    const token = signJwt(SECRET, { key, status: 6, url, userdata })
    const r = await postCallback(env.bridge.port, env.docId, { token })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), saved)

    const lastFile = path.join(env.settingsDir, 'last-callback.json')
    assert.ok(existsSync(lastFile), 'last-callback.json 应落盘')
    const raw = readFileSync(lastFile, 'utf8')
    const persisted = JSON.parse(raw)
    const st = await statusOf(env)
    const httpStatus = await env.bridge.status()
    assert.deepEqual(st.lastCallback, persisted, 'office_status.lastCallback 应等于落盘记录')
    assert.deepEqual(httpStatus.json.lastCallback, persisted, 'GET /status.lastCallback 应等于落盘记录')
    assert.deepEqual(Object.keys(persisted).sort(), ['at', 'auth', 'docId', 'error', 'key', 'lockNotice', 'saved', 'status', 'statusText', 'url', 'userdata'].sort())
    assert.ok(!Number.isNaN(Date.parse(persisted.at)), 'at 应为可解析的 ISO 时间')
    assert.equal(persisted.docId, env.docId)
    assert.equal(persisted.key, key)
    assert.equal(persisted.status, 6)
    assert.equal(persisted.statusText, '强制保存（force save）')
    assert.deepEqual(persisted.userdata, userdata)
    assert.equal(persisted.url, url)
    assert.equal(persisted.error, null)
    assert.equal(persisted.saved, true)
    assert.equal(persisted.auth, 'jwt')
    assert.equal(persisted.lockNotice, null)

    for (const forbidden of [SECRET, token, 'Bearer ', 'eyJ']) {
      assert.ok(!raw.includes(forbidden), `last-callback.json 不得包含 ${forbidden === SECRET ? '<secret>' : forbidden}`)
    }
    const pluginLog = readFileSync(path.join(env.settingsDir, 'plugin.log'), 'utf8')
    assert.ok(!pluginLog.includes(SECRET) && !pluginLog.includes(token) && !pluginLog.includes('eyJ'), 'plugin.log 不得包含 secret/token')

    // 重启：dispose 旧实例 → 同一 settingsDir / workspaceDir 起新实例
    await env.bridge.dispose()
    const b2 = await env.start()
    const st2 = await b2.callTool('office_status', {})
    assert.deepEqual(st2.lastCallback, persisted, '重启后 office_status.lastCallback 应从 last-callback.json 恢复')
    const status2 = await b2.status()
    assert.deepEqual(status2.json.lastCallback, persisted, '重启后 GET /status.lastCallback 应从 last-callback.json 恢复')
  })

  test('1.6（补充）从未登记的 docId：合法签名回调 → 200 {error:0}、不写盘、lastCallback.error === unknown document', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const url = env.ds.publish(Buffer.from('UNKNOWN-DOC-CONTENT-MUST-NOT-WRITE'))
    const ghostId = 'f'.repeat(16)
    const r = await postCallback(env.bridge.port, ghostId, { token: signJwt(SECRET, { key: 'a'.repeat(32), status: 2, url }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), ORIGINAL)
    const st = await statusOf(env)
    assert.equal(st.lastCallback.error, 'unknown document')
    assert.equal(st.lastCallback.saved, false)
    assert.equal(st.lastCallback.docId, ghostId)
    assert.equal(st.lastCallback.status, 2)
    assert.equal(env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/saved/')).length, 0)
  })

  test('1.7（补充）来源校验与 CORS 回归：evil Origin / cross-site 的 /open /upload 被拒；本机来源与无 Origin 放行；OPTIONS 204 + ACAO 回显；/docs /status 不拒但仅本机 Origin 有 ACAO', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const q = '/open?path=' + encodeURIComponent(env.docPath)
    let r = await env.bridge.request('GET', q, { headers: { Origin: 'https://evil.example' } })
    assert.equal(r.status, 403)
    assert.deepEqual(r.json, { error: 'untrusted origin' })
    r = await env.bridge.request('GET', q, { headers: { 'Sec-Fetch-Site': 'cross-site' } })
    assert.equal(r.status, 403)
    r = await env.bridge.request('GET', q, { headers: { Origin: 'http://127.0.0.1:3080' } })
    assert.equal(r.status, 200)
    assert.equal(r.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')
    assert.match(r.json.key, HEX32)
    assert.equal(r.json.path, env.docPath)

    r = await env.bridge.request('POST', '/upload?name=evil.docx', { headers: { Origin: 'https://evil.example' }, body: 'EVIL' })
    assert.equal(r.status, 403)
    assert.equal(existsSync(path.join(env.docsDir, 'evil.docx')), false)
    r = await env.bridge.request('POST', '/upload?name=ok-upload.docx', { headers: { Origin: 'http://localhost:3080' }, body: 'LEGIT-UPLOAD-BYTES' })
    assert.equal(r.status, 200)
    assert.equal(readFileSync(path.join(env.docsDir, 'ok-upload.docx'), 'utf8'), 'LEGIT-UPLOAD-BYTES')
    assert.match(r.json.key, HEX32)

    r = await env.bridge.request('OPTIONS', '/upload', { headers: { Origin: 'http://127.0.0.1:3080' } })
    assert.equal(r.status, 204)
    assert.equal(r.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')

    r = await env.bridge.request('GET', '/docs', { headers: { Origin: 'https://evil.example' } })
    assert.equal(r.status, 200)
    assert.equal(r.headers['access-control-allow-origin'], undefined)
    r = await env.bridge.request('GET', '/status', { headers: { Origin: 'http://127.0.0.1:3080' } })
    assert.equal(r.status, 200)
    assert.equal(r.headers['access-control-allow-origin'], 'http://127.0.0.1:3080')
    assert.equal(typeof r.json.docserverHealthy, 'boolean')
  })

  test('1.8（补充）DSH Desktop dsh-app://app 跨源访问桥接：CORS/预检放行，/open /upload 放行；shell 与伪装来源仍拒', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const q = '/open?path=' + encodeURIComponent(env.docPath)

    // 右栏 discoverBase() 的 GET /status（Origin: dsh-app://app, Sec-Fetch-Site: cross-site）
    let r = await env.bridge.request('GET', '/status', { headers: { Origin: 'dsh-app://app', 'Sec-Fetch-Site': 'cross-site' } })
    assert.equal(r.status, 200)
    assert.equal(r.headers['access-control-allow-origin'], 'dsh-app://app', '/status 必须回 ACAO 否则浏览器拦截 discoverBase')
    assert.equal(r.headers.vary, 'Origin')

    // 预检（含 Chromium 可能的 Private Network Access 预检）
    r = await env.bridge.request('OPTIONS', '/open', {
      headers: { Origin: 'dsh-app://app', 'Access-Control-Request-Method': 'GET', 'Access-Control-Request-Private-Network': 'true' },
    })
    assert.equal(r.status, 204)
    assert.equal(r.headers['access-control-allow-origin'], 'dsh-app://app')
    assert.equal(r.headers['access-control-allow-private-network'], 'true')

    // /open：dsh-app://app → http://127.0.0.1:3310 被浏览器标为 cross-site，但仍应放行
    r = await env.bridge.request('GET', q, { headers: { Origin: 'dsh-app://app', 'Sec-Fetch-Site': 'cross-site' } })
    assert.equal(r.status, 200, `dsh-app://app /open 不应 403：${r.text}`)
    assert.equal(r.headers['access-control-allow-origin'], 'dsh-app://app')
    assert.ok(r.json.editorUrl)

    // /upload
    r = await env.bridge.request('POST', '/upload?name=desktop-app.docx', {
      headers: { Origin: 'dsh-app://app', 'Sec-Fetch-Site': 'cross-site' }, body: 'DESKTOP-APP-UPLOAD',
    })
    assert.equal(r.status, 200, `dsh-app://app /upload 不应 403：${r.text}`)
    assert.equal(r.headers['access-control-allow-origin'], 'dsh-app://app')
    assert.equal(readFileSync(path.join(env.docsDir, 'desktop-app.docx'), 'utf8'), 'DESKTOP-APP-UPLOAD')

    // 负例：dsh-app 的 shell 欢迎页、伪装主机、普通外站都不放行（无 ACAO 且 /open 403）
    for (const badOrigin of ['dsh-app://shell', 'dsh-app://app.evil.example', 'dsh-app://appevil', 'https://evil.example']) {
      r = await env.bridge.request('GET', q, { headers: { Origin: badOrigin, 'Sec-Fetch-Site': 'cross-site' } })
      assert.equal(r.status, 403, `${badOrigin} /open 应 403`)
      assert.equal(r.headers['access-control-allow-origin'], undefined, `${badOrigin} 不应拿到 ACAO`)
    }
    r = await env.bridge.request('POST', '/upload?name=evil-ref.docx', { headers: { Referer: 'dsh-app://shell/' }, body: 'EVIL' })
    assert.equal(r.status, 403)
    assert.equal(existsSync(path.join(env.docsDir, 'evil-ref.docx')), false)

    // 纯函数：Referer 为 dsh-app://app/... 且非 cross-site（或同站导航）也可信
    assert.equal(isTrustedDocRequest({ headers: { referer: 'dsh-app://app/', 'sec-fetch-site': 'same-origin' } }), true)
    assert.equal(isTrustedDocRequest({ headers: { referer: 'dsh-app://shell/', 'sec-fetch-site': 'same-origin' } }), false)
  })
})
