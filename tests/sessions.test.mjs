// tests/sessions.test.mjs —— Step 2 动态用例（node:test，单进程；真实 apply() + 真实 HTTP + 假 DS）
//
// 覆盖 §2.4：
//   2.1 连续两次 office_open → 两个不同 32hex key，office_status 显示最新 key、generation 递增
//   2.2 同一 editorUrl 首次渲染沿用 K1、第二次 GET 换 K2；K1 回调 stale 不写盘，K2 可写盘
//   2.3 同会话连续两次保存（status 6 → 2）不换 key；generation 不变；savedAt 更新；文件依次更新
//   2.4 office_forcesave 走真实 POST /command：c/key/可验签 token；fake 配错时工具反映失败
//   2.5 dispose 后同 settingsDir/workspaceDir 新端口再 apply：会话恢复、同 key 仍可保存
//   2.6（补充）fake DS 的 POST /converter 被 office_convert 使用（fileUrl 下载落盘；错误码透传）

import { describe, test } from 'node:test'
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import path from 'node:path'
import { signJwt, verifyJwt } from '../index.js'
import { startFakeDs } from './helpers/fake-ds.mjs'
import { makeTempRoot, removeTempRoot, startOfficeBridge, postCallback, sleep } from './helpers/fake-ctx.mjs'

const SECRET = 'step4-sessions-secret-not-real'
const HEX32 = /^[0-9a-f]{32}$/
const SNAPID_RE = /^\d{17}-\d{3}-[0-9a-f]{6}$/
const docIdOf = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)

/** 解析编辑页里内嵌的 `var config = {...};`（JSON）。 */
function parseEditorConfig(html) {
  const m = String(html).match(/var config = (\{[\s\S]*?\});\nconfig\.events = /)
  assert.ok(m, '编辑页应内嵌 `var config = {...};`')
  return JSON.parse(m[1])
}
const editorPathOf = (editorUrl) => {
  const u = new URL(editorUrl)
  return u.pathname + u.search
}

async function setup(t) {
  const ds = await startFakeDs()
  t.after(() => ds.stop())
  const root = makeTempRoot('sessions')
  const settingsDir = path.join(root, 'settings')
  const docsDir = path.join(root, 'docs')
  mkdirSync(docsDir, { recursive: true })
  const docPath = path.join(docsDir, 'doc.docx')
  const original = Buffer.from('SESSION-ORIGINAL-DOC-BYTES-STEP4')
  writeFileSync(docPath, original)
  const env = { ds, root, settingsDir, docsDir, docPath, original, docId: docIdOf(docPath), bridges: [] }
  env.start = async (extra = {}) => {
    const b = await startOfficeBridge({ jwtSecret: SECRET, docserverUrl: ds.url, settingsDir, workspaceDir: docsDir, ...extra })
    env.bridges.push(b)
    return b
  }
  env.bridge = await env.start()
  env.registeredOf = async (b = env.bridge) => {
    const st = await b.callTool('office_status', {})
    return st.registered.find((d) => d.path === docPath)
  }
  t.after(async () => {
    const errs = []
    for (const b of env.bridges.slice().reverse()) { try { await b.dispose() } catch (e) { errs.push(e) } }
    try { removeTempRoot(root) } catch (e) { errs.push(e) }
    if (errs.length) throw new AggregateError(errs, 'sessions 用例清理失败')
  })
  return env
}

describe('Step 2 — 编辑会话 key 生命周期', () => {
  test('2.1 连续两次 office_open：均 ok:true、返回不同 32 位小写 hex key；office_status.registered 为最新 key、generation 递增（1→2）', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const r1 = await env.bridge.callTool('office_open', { path: env.docPath })
    assert.equal(r1.ok, true)
    assert.equal(r1.path, env.docPath)
    assert.match(r1.key, HEX32)
    assert.equal(r1.generation, 1)
    const r2 = await env.bridge.callTool('office_open', { path: env.docPath })
    assert.equal(r2.ok, true)
    assert.match(r2.key, HEX32)
    assert.notEqual(r2.key, r1.key, '第二次 open 应换新 key')
    assert.equal(r2.generation, 2)
    const reg = await env.registeredOf()
    assert.ok(reg, 'office_status.registered 应含该文档')
    assert.equal(reg.key, r2.key, 'registered.key 应为最新一次 open 的 key')
    assert.equal(reg.generation, 2)
    assert.equal(reg.name, 'doc.docx')
    assert.deepEqual(readFileSync(env.docPath), env.original, 'open 不应改文件')
  })

  test('2.2 同一 editorUrl 首次渲染沿用 K1、再次 GET 换 K2（generation 1→2）；K1 回调 stale 不写盘，K2 写盘成功', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const opened = await env.bridge.callTool('office_open', { path: env.docPath })
    const K1 = opened.key
    assert.match(K1, HEX32)
    const editorPath = editorPathOf(opened.editorUrl)

    // 第一次渲染：沿用 open 时 mint 的 K1
    const html1 = await env.bridge.request('GET', editorPath)
    assert.equal(html1.status, 200)
    const cfg1 = parseEditorConfig(html1.text)
    assert.equal(cfg1.document.key, K1, '首次渲染的 document.key 应沿用 office_open 返回的 key')
    const verifiedCfg = verifyJwt(cfg1.token, SECRET)
    assert.ok(verifiedCfg && verifiedCfg.document && verifiedCfg.document.key === K1, '编辑器 config.token 应能用同一 secret 验签')
    let reg = await env.registeredOf()
    assert.equal(reg.key, K1)
    assert.equal(reg.generation, 1)

    // 第二次 GET 同一 URL（刷新/重开）：换新一代
    const html2 = await env.bridge.request('GET', editorPath)
    assert.equal(html2.status, 200)
    const cfg2 = parseEditorConfig(html2.text)
    const K2 = cfg2.document.key
    assert.match(K2, HEX32)
    assert.notEqual(K2, K1, '同一 editorUrl 再次渲染应换新 key')
    reg = await env.registeredOf()
    assert.equal(reg.key, K2, 'office_status 应同步为新 key K2')
    assert.equal(reg.generation, 2)

    // K1 已失效：合法签名回调 → 200 {error:0} 但 stale key，不写盘不下载
    const staleBytes = Buffer.from('STALE-K1-CONTENT-MUST-NOT-LAND')
    const staleUrl = env.ds.publish(staleBytes)
    let r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: K1, status: 2, url: staleUrl }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), env.original, 'K1 回调不得写盘')
    let lc = (await env.bridge.callTool('office_status', {})).lastCallback
    assert.equal(lc.error, 'stale key')
    assert.equal(lc.saved, false)
    assert.equal(lc.key, K1)
    assert.equal(env.ds.requests.filter((x) => x.method === 'GET' && x.path === new URL(staleUrl).pathname).length, 0, 'K1 不应触发下载')

    // K2 是当前 key：写盘成功
    const savedBytes = Buffer.from('K2-SAVED-CONTENT-STEP4-SESSIONS')
    const savedUrl = env.ds.publish(savedBytes)
    r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: K2, status: 2, url: savedUrl }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), savedBytes)
    lc = (await env.bridge.callTool('office_status', {})).lastCallback
    assert.equal(lc.saved, true)
    assert.equal(lc.error, null)
    assert.equal(lc.key, K2)
  })

  test('2.3 同会话连续两次保存（status 6 → 2）不换 key：文件依次更新为两份 fake DS 内容，key/generation 不变、savedAt 更新、lastStatus 2', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const opened = await env.bridge.callTool('office_open', { path: env.docPath })
    const K = opened.key
    assert.match(K, HEX32)
    const html = await env.bridge.request('GET', editorPathOf(opened.editorUrl))
    assert.equal(html.status, 200)
    assert.equal(parseEditorConfig(html.text).document.key, K, '首次渲染应仍为 K')

    const b1 = Buffer.from('FIRST-SAVE-CONTENT-STEP4-SESSIONS')
    const u1 = env.ds.publish(b1)
    let r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: K, status: 6, url: u1 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), b1)
    let reg = await env.registeredOf()
    assert.equal(reg.key, K, '保存不应换 key')
    assert.equal(reg.generation, 1, '保存不应改 generation')
    assert.equal(reg.lastStatus, 6)
    assert.equal(typeof reg.savedAt, 'number')
    const savedAt1 = reg.savedAt

    await sleep(15) // 让 savedAt 严格递增

    const b2 = Buffer.from('SECOND-SAVE-CONTENT-STEP4-SESSIONS-LONGER')
    const u2 = env.ds.publish(b2)
    r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: K, status: 2, url: u2 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), b2, '第二次保存应把文件更新为第二份内容')

    const st = await env.bridge.callTool('office_status', {})
    reg = st.registered.find((d) => d.path === env.docPath)
    assert.equal(reg.key, K, '第二次保存后 key 仍为 K')
    assert.equal(reg.generation, 1, '第二次保存后 generation 仍为 1')
    assert.ok(reg.savedAt > savedAt1, 'savedAt 应有更新（严格递增）')
    assert.equal(reg.lastStatus, 2)
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.key, K)
    assert.equal(st.lastCallback.status, 2)

    const sess = JSON.parse(readFileSync(path.join(env.settingsDir, 'doc-sessions.json'), 'utf8'))
    assert.equal(sess.docs[env.docId].key, K)
    assert.equal(sess.docs[env.docId].generation, 1)
    assert.equal(sess.docs[env.docId].lastStatus, 2)
    assert.equal(sess.docs[env.docId].savedAt, reg.savedAt)
  })

  test('2.4 office_forcesave 走真实 POST /command：JSON c === forcesave、key === 当前 key、token 可验签；fake 配置 error:4 时工具 ok:false 并保留 DS 响应', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const opened = await env.bridge.callTool('office_open', { path: env.docPath })
    const K = opened.key
    env.ds.clearRequests()

    const out = await env.bridge.callTool('office_forcesave', { key: K })
    assert.equal(out.ok, true)
    assert.equal(out.response.error, 0)
    assert.equal(out.response.key, K)
    const cmds = env.ds.requests.filter((x) => x.method === 'POST' && x.path === '/command')
    assert.equal(cmds.length, 1, 'fake DS 应收到恰好一次 POST /command')
    assert.equal(env.ds.requests.filter((x) => x.path === '/coauthoring/CommandService.ashx').length, 0, '生产代码不走 /coauthoring/CommandService.ashx')
    const body = cmds[0].json
    assert.ok(body && typeof body === 'object')
    assert.equal(body.c, 'forcesave')
    assert.equal(body.key, K)
    assert.equal(typeof body.token, 'string')
    assert.deepEqual(verifyJwt(body.token, SECRET), { c: 'forcesave', key: K }, '命令令牌应能用同一 secret 验签（payload 不含 token 字段）')

    // 失败路径：fake DS 配置 error:4
    env.ds.setCommandError(4)
    const bad = await env.bridge.callTool('office_forcesave', { key: 'not-an-open-key' })
    assert.equal(bad.ok, false, 'DS 返回非 0 error 时工具应 ok:false')
    assert.equal(bad.response.error, 4)
    const cmds2 = env.ds.requests.filter((x) => x.method === 'POST' && x.path === '/command')
    assert.equal(cmds2.length, 2)
    assert.equal(cmds2[1].json.c, 'forcesave')
    assert.equal(cmds2[1].json.key, 'not-an-open-key')
    assert.equal(typeof cmds2[1].json.token, 'string')
    assert.deepEqual(verifyJwt(cmds2[1].json.token, SECRET), { c: 'forcesave', key: 'not-an-open-key' })
  })

  test('2.5 重启恢复：office_open + 保存后 dispose，同 settingsDir/workspaceDir 新实例恢复同 key/generation/savedAt/lastStatus，同 key 回调仍能保存', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const opened = await env.bridge.callTool('office_open', { path: env.docPath })
    const K = opened.key
    assert.match(K, HEX32)
    const html = await env.bridge.request('GET', editorPathOf(opened.editorUrl))
    assert.equal(html.status, 200)
    assert.equal(parseEditorConfig(html.text).document.key, K)

    const v1 = Buffer.from('RESTART-SAVE-V1-CONTENT-STEP4')
    const u1 = env.ds.publish(v1)
    let r = await postCallback(env.bridge.port, env.docId, { token: signJwt(SECRET, { key: K, status: 2, url: u1 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), v1)
    const before = await env.registeredOf()
    assert.equal(before.key, K)
    assert.equal(before.generation, 1)
    assert.equal(before.lastStatus, 2)
    assert.equal(typeof before.savedAt, 'number')

    const sessFile = path.join(env.settingsDir, 'doc-sessions.json')
    assert.ok(existsSync(sessFile), 'doc-sessions.json 应落盘')
    const sess = JSON.parse(readFileSync(sessFile, 'utf8'))
    assert.equal(sess.docs[env.docId].key, K)
    assert.equal(sess.docs[env.docId].generation, 1)
    assert.equal(sess.docs[env.docId].lastStatus, 2)

    // 重启：dispose 旧实例 → 同 settingsDir / workspaceDir 新实例（helper 自动取空闲端口）
    await env.bridge.dispose()
    const b2 = await env.start()
    const st2 = await b2.callTool('office_status', {})
    const reg2 = st2.registered.find((d) => d.path === env.docPath)
    assert.ok(reg2, '重启后 office_status.registered 仍含该文档')
    assert.equal(reg2.key, K, '重启后 key 恢复为同一 key')
    assert.equal(reg2.generation, before.generation)
    assert.equal(reg2.savedAt, before.savedAt, '重启后 savedAt 保持')
    assert.equal(reg2.lastStatus, 2)
    assert.equal(JSON.parse(readFileSync(sessFile, 'utf8')).docs[env.docId].key, K, 'doc-sessions.json 仍可读且 key 不变')

    // 同 key 合法回调在新实例上仍能保存
    const v2 = Buffer.from('RESTART-SAVE-V2-AFTER-RESTART-STEP4')
    const u2 = env.ds.publish(v2)
    r = await postCallback(b2.port, env.docId, { token: signJwt(SECRET, { key: K, status: 6, url: u2 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(env.docPath), v2)
    const st3 = await b2.callTool('office_status', {})
    assert.equal(st3.lastCallback.saved, true)
    assert.equal(st3.lastCallback.error, null)
    assert.equal(st3.lastCallback.key, K)
    assert.equal(st3.lastCallback.status, 6)
    const reg3 = st3.registered.find((d) => d.path === env.docPath)
    assert.equal(reg3.key, K)
    assert.equal(reg3.generation, before.generation)
    assert.equal(reg3.lastStatus, 6)
    assert.ok(reg3.savedAt > before.savedAt)
  })

  test('2.6（补充）fake DS 的 POST /converter 被 office_convert 使用：fileUrl 下载落盘、请求带可验签 token、错误码透传；不访问真实 DS', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const pdf = Buffer.from('%PDF-FAKE-CONVERTED-BYTES-STEP4')
    env.ds.setConverterOutput(pdf)
    env.ds.clearRequests()

    const out = await env.bridge.callTool('office_convert', { path: env.docPath, outputtype: 'pdf' })
    assert.equal(out.ok, true)
    assert.equal(out.source, env.docPath)
    assert.equal(out.output, path.join(env.docsDir, 'doc.pdf'))
    assert.equal(out.bytes, pdf.length)
    assert.deepEqual(readFileSync(out.output), pdf, 'office_convert 应把 fileUrl 的内容下载为输出文件')
    const convReqs = env.ds.requests.filter((x) => x.method === 'POST' && x.path === '/converter')
    assert.equal(convReqs.length, 1, 'fake DS 应收到恰好一次 POST /converter')
    assert.equal(env.ds.requests.filter((x) => x.path === '/ConvertService.ashx').length, 0, '生产代码不走 /ConvertService.ashx')
    const body = convReqs[0].json
    assert.equal(body.filetype, 'docx')
    assert.equal(body.outputtype, 'pdf')
    assert.equal(body.title, 'doc.docx')
    assert.equal(typeof body.token, 'string')
    const verified = verifyJwt(body.token, SECRET)
    assert.ok(verified && verified.outputtype === 'pdf' && verified.filetype === 'docx', '转换请求的 token 应能用同一 secret 验签')
    assert.equal(env.ds.requests.filter((x) => x.method === 'GET' && x.path.startsWith('/files/')).length, 1, 'fake DS 的 fileUrl 应被下载一次')

    env.ds.setConverterError(-3)
    await assert.rejects(() => env.bridge.callTool('office_convert', { path: env.docPath, outputtype: 'txt' }), /转换失败 error=-3/)
    assert.equal(env.ds.requests.filter((x) => x.method === 'POST' && x.path === '/converter').length, 2)
    assert.equal(existsSync(path.join(env.docsDir, 'doc.txt')), false, '转换失败时不应产出输出文件')
  })

  test('2.7（补充）fake DS 健康状态可切换：setHealthy(false) 后 office_open 报 Document Server 不可达；恢复后 open 正常', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    env.ds.setHealthy(false)
    await assert.rejects(() => env.bridge.callTool('office_open', { path: env.docPath }), /Document Server 不可达/)
    const st = await env.bridge.callTool('office_status', {})
    assert.equal(st.ok, false)
    assert.equal(st.docserverHealthy, false)
    env.ds.setHealthy(true)
    const r = await env.bridge.callTool('office_open', { path: env.docPath })
    assert.equal(r.ok, true)
    assert.match(r.key, HEX32)
  })

  test('2.8（补充）快照 snapId 形状与 office_snapshot 在 fake DS 在线实例上同样工作（供 Step 3 夹具复用同一 helper）', { timeout: 30000 }, async (t) => {
    const env = await setup(t)
    const s = await env.bridge.callTool('office_snapshot', { path: env.docPath, label: 'helper-smoke' })
    assert.equal(s.ok, true)
    assert.match(s.snapId, SNAPID_RE)
    assert.equal(s.size, env.original.length)
    assert.equal(s.label, 'helper-smoke')
  })
})
