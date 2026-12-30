// dsh-OnlyOffice 1.1.0 Step 3 动态自检（真实起服务，零依赖；单进程）
//
// 钉住本步：
//   · 6 个新工具（office_snapshot / office_snapshot_list / office_restore_snapshot / office_lock / office_unlock / office_lock_status）注册成功（总数 12），
//     可选参数不进 parameters.required，旧 6 个工具 schema 不变；
//   · 快照：创建/列表（按显式 order 最旧→最新，同毫秒/快速连续也稳定）/不可变/字节正确/索引白名单/坏索引不崩/非法路径拒绝；
//   · 回滚：先自动备份当前版本（backupSnapId 内容=被替换版本）再原子替换；可再回滚到 backup；不存在/非法 snapId 拒绝且不产生 backup、不越界；
//   · 软锁：lock/unlock/lock_status 语义（默认 agent、重复加锁被拒含持有人、lockedBy 不匹配不能解、不传 lockedBy 无条件解、无锁解锁报错、长度校验）；
//     软锁拦 office_restore_snapshot（非持有者/未报持有者），持有者放行；office_snapshot 在锁下仍可用；
//   · 自动快照：保存回调（status 2/6）写回前自动打 auto 快照（内容=写回前原文件）；maxAutoSnapshots 默认 20、可配 3、0=关闭回调自动快照；
//     手工快照永不淘汰；lastCallback.lockNotice 被锁时含持有人、无锁时 null；软锁不拒收用户保存；
//   · 回滚轮换会话 key：有会话 reopened:true + newKey≠旧 key（generation+1），旧 key 回调 stale，新 key 可写；无会话 reopened:false 不凭空建会话条目；
//   · 持久化/重启恢复；坏 locks.json 读回空并可重新加锁；原子写无 .tmp- 残留；无 secret/token/JWT 泄露；
//   · 全部在 docserverUrl 不可达（http://127.0.0.1:1）的实例上离线完成（office_open 需健康检查的用例另用只答 /healthcheck 的假 DS）。
//
// 跑：node tests/selftest-step3.mjs
import assert from 'node:assert'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import http from 'node:http'
import net from 'node:net'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const tmpRoot = path.join(here, '.tmp-step3')
rmSync(tmpRoot, { recursive: true, force: true })
mkdirSync(tmpRoot, { recursive: true })
process.env.DSH_HOME = path.join(tmpRoot, 'home')

const mod = await import('../index.js')
const { apply, signJwt } = mod
const snapLib = await import('../lib/snapshots.js')
const lockLib = await import('../lib/locks.js')
const { createSnapshot, docIdOf, listSnapshots, pruneAutoSnapshots, readSnapshotIndex, restoreSnapshot, snapshotDirOf } = snapLib
const { acquireLock, assertWritable, lockNoticeFor, lockOf, readLocks, releaseLock } = lockLib

const SECRET = 'test-secret-step3'
const docIdFor = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)
const HEX32 = /^[0-9a-f]{32}$/
const SNAPID_RE = /^\d{17}-\d{3}-[0-9a-f]{6}$/
const SNAP_ITEM_KEYS = ['auto', 'createTime', 'ext', 'label', 'order', 'size', 'snapId']
const NEW_TOOLS = ['office_lock', 'office_lock_status', 'office_restore_snapshot', 'office_snapshot', 'office_snapshot_list', 'office_unlock']
const OLD_TOOLS = ['office_convert', 'office_forcesave', 'office_generate', 'office_open', 'office_read_text', 'office_status']
const STRUCT_TOOLS = ['office_merge_docs', 'office_set_header_footer', 'office_split_doc']
const ALL_TOOLS = [...OLD_TOOLS, ...NEW_TOOLS, ...STRUCT_TOOLS].sort()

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
const tokensSeen = []
const signedToken = (payload) => { const t = signJwt(SECRET, payload); tokensSeen.push(t); return t }
const postCallback = (port, docId, payload) => {
  const token = signedToken(payload)
  return request(port, 'POST', `/callback/${docId}`, { headers: { 'Content-Type': 'application/json', Authorization: `Bearer ${token}` }, body: JSON.stringify({}) })
}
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
const call = (ctx, name, args) => toolOf(ctx, name).execute(args)
async function startInstance({ settingsDir, docsDir, docserverUrl, port, maxAutoSnapshots, logs }) {
  const c = makeCtx(logs || [])
  const conf = { jwtSecret: SECRET, settingsDir, workspaceDir: docsDir, docPort: port, docserverUrl }
  if (maxAutoSnapshots !== undefined) conf.maxAutoSnapshots = maxAutoSnapshots
  apply(c, conf)
  await c._effects[0]
  await waitListening(port)
  return c
}

// ---- 假保存源：/saved（默认 SAVED）/saved?v=n → SAVED-BODY-n；记录请求次数 ----
const SAVED = Buffer.from('SAVED-FROM-FAKE-SOURCE-v1')
let fetchHits = 0
const fakeSource = http.createServer((req, res) => {
  fetchHits += 1
  const u = new URL(req.url, 'http://x')
  const body = u.searchParams.get('v') ? Buffer.from(`SAVED-BODY-${u.searchParams.get('v')}`) : SAVED
  res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': body.length })
  res.end(body)
})
await new Promise((resolve) => fakeSource.listen(0, '127.0.0.1', resolve))
const FAKE = `http://127.0.0.1:${fakeSource.address().port}/saved`
const FAKE_V = (n) => `${FAKE}?v=${n}`

// ---- 假 DS（只用于 office_open 的健康检查 + 记录 /command）：GET /healthcheck → true ----
const fakeDs = http.createServer((req, res) => {
  if (req.method === 'GET' && String(req.url).startsWith('/healthcheck')) { res.writeHead(200, { 'Content-Type': 'text/plain' }); res.end('true'); return }
  res.writeHead(404); res.end('not found')
})
await new Promise((resolve) => fakeDs.listen(0, '127.0.0.1', resolve))
const FAKE_DS = `http://127.0.0.1:${fakeDs.address().port}`

// ---- 主实例 ctx1：docserverUrl 指向不可达（离线证明） ----
const tmpDocs = path.join(tmpRoot, 'docs')
const tmpSettings = path.join(tmpRoot, 'settings')
mkdirSync(tmpDocs, { recursive: true })
mkdirSync(tmpSettings, { recursive: true })
const sessionsFile = path.join(tmpSettings, 'doc-sessions.json')
const locksFile = path.join(tmpSettings, 'locks.json')
const lastCbFile = path.join(tmpSettings, 'last-callback.json')
const snapshotsRoot = path.join(tmpSettings, 'snapshots')

const V1 = Buffer.from('VERSION-ONE-CONTENT-original-0123456789')
const V2 = Buffer.from('VERSION-TWO-CONTENT-changed-and-a-bit-longer-xyz')
const probePath = path.join(tmpDocs, 'probe.docx')
const noSnapPath = path.join(tmpDocs, 'nosnap.docx')
writeFileSync(probePath, V1)
writeFileSync(noSnapPath, Buffer.from('NO-SNAPSHOT-DOC-CONTENT'))
const probeId = docIdFor(probePath)
const noSnapId = docIdFor(noSnapPath)
assert.equal(docIdOf(probePath), probeId, 'docIdOf 应与会话 docId 算法一致（sha256 前 16 位）')

const snapDir = (id) => path.join(snapshotsRoot, id)
const snapDirIn = (settingsDir, id) => path.join(settingsDir, 'snapshots', id)
const snapBytesIn = (settingsDir, id, snapId, ext = 'docx') => readFileSync(path.join(snapDirIn(settingsDir, id), `${snapId}.${ext}`))
const readIndexRaw = (id) => JSON.parse(readFileSync(path.join(snapDir(id), 'index.json'), 'utf8'))
const snapshotFileBytes = (id, snapId, ext = 'docx') => readFileSync(path.join(snapDir(id), `${snapId}.${ext}`))
const readLocksFile = () => JSON.parse(readFileSync(locksFile, 'utf8'))
const readLastCb = () => JSON.parse(readFileSync(lastCbFile, 'utf8'))
const noTmpFilesUnder = (dir) => {
  const out = []
  const walk = (d) => { for (const n of readdirSync(d, { withFileTypes: true })) { if (n.isDirectory()) walk(path.join(d, n.name)); else if (n.name.includes('.tmp-')) out.push(path.join(d, n.name)) } }
  if (existsSync(dir)) walk(dir)
  return out
}

let ctx1 = null
let ctx2 = null
let ctxS = null
let ctxA = null
let ctx0 = null
let ctxD = null
let failure = null
let port1 = 0
let port2 = 0
const heldCtxs = []

try {
  // ======================= 用例 1：office_snapshot 基本 + schema =======================
  await check('1 工具注册 15 个、快照软锁工具 required 只含必填（label/note/lockedBy 可选）、旧 6 个 schema 不变；office_snapshot 建快照：snapId 形如 <17位数字>-<3位>-<hex>、size/字节正确、副本存在、index.json 白名单条目 auto:false', async () => {
    port1 = await freePort()
    ctx1 = await startInstance({ settingsDir: tmpSettings, docsDir: tmpDocs, docserverUrl: 'http://127.0.0.1:1', port: port1 })
    heldCtxs.push(ctx1)
    assert.equal(ctx1._tools.length, 15, '应注册 15 个工具')
    assert.deepEqual(ctx1._tools.map((t) => t.name).sort(), ALL_TOOLS, '工具名集合：15 个工具')
    for (const name of NEW_TOOLS) {
      const spec = toolOf(ctx1, name)
      assert.equal(spec.parameters.type, 'object')
      for (const r of spec.parameters.required) assert.ok(r in spec.parameters.properties, `${name}: required 里的 ${r} 必须在 properties 中`)
    }
    assert.deepEqual(toolOf(ctx1, 'office_snapshot').parameters.required, ['path'], 'office_snapshot.required 只含 path（label 可选）')
    assert.ok('label' in toolOf(ctx1, 'office_snapshot').parameters.properties)
    assert.deepEqual(toolOf(ctx1, 'office_snapshot_list').parameters.required, ['path'])
    assert.deepEqual(toolOf(ctx1, 'office_restore_snapshot').parameters.required, ['path', 'snapId'], 'restore 必填 path+snapId，lockedBy 可选')
    assert.ok('lockedBy' in toolOf(ctx1, 'office_restore_snapshot').parameters.properties)
    assert.deepEqual(toolOf(ctx1, 'office_lock').parameters.required, ['path'], 'lock 必填只有 path（lockedBy/note 可选）')
    assert.ok('note' in toolOf(ctx1, 'office_lock').parameters.properties && 'lockedBy' in toolOf(ctx1, 'office_lock').parameters.properties)
    assert.deepEqual(toolOf(ctx1, 'office_unlock').parameters.required, ['path'], 'unlock 必填只有 path（lockedBy 可选）')
    assert.deepEqual(toolOf(ctx1, 'office_lock_status').parameters.required, ['path'])
    // 旧 6 个工具 required 仍等于全部 properties 键（不回归）
    for (const name of OLD_TOOLS) {
      const p = toolOf(ctx1, name).parameters
      assert.deepEqual(p.required, Object.keys(p.properties), `旧工具 ${name} 的 required 应仍等于全部 properties 键`)
    }
    assert.deepEqual(toolOf(ctx1, 'office_status').parameters.required, [])
    assert.deepEqual(toolOf(ctx1, 'office_forcesave').parameters.required, ['key'])

    const r = await call(ctx1, 'office_snapshot', { path: probePath, label: '初稿' })
    assert.equal(r.ok, true)
    assert.equal(r.path, probePath)
    assert.match(r.snapId, SNAPID_RE, `snapId 格式应形如 20261227153012345-000-a1b2c3，实际 ${r.snapId}`)
    assert.equal(r.label, '初稿')
    assert.equal(typeof r.createTime, 'number')
    assert.ok(Math.abs(r.createTime - Date.now()) < 10_000)
    assert.equal(r.size, V1.length)
    assert.equal(r.auto, false)
    assert.equal(r.ext, 'docx')
    assert.equal(r.docSnapshotCount, 1)
    const file = path.join(snapDir(probeId), `${r.snapId}.docx`)
    assert.ok(existsSync(file), '快照副本应存在 snapshots/<docId>/<snapId>.docx')
    assert.deepEqual(readFileSync(file), V1, '快照副本字节应等于原文件')
    const idx = readIndexRaw(probeId)
    assert.equal(idx.version, 1); assert.equal(idx.docId, probeId)
    assert.equal(idx.items.length, 1)
    assert.deepEqual(Object.keys(idx.items[0]).sort(), SNAP_ITEM_KEYS, '索引条目只含白名单 7 字段')
    assert.deepEqual({ ...idx.items[0], createTime: typeof idx.items[0].createTime }, { snapId: r.snapId, label: '初稿', createTime: 'number', order: 1, size: V1.length, ext: 'docx', auto: false })
    ctx1._snap1 = r
  })

  // ======================= 用例 2：同一毫秒/快速连续快照顺序稳定 =======================
  await check('2 快速连续 5 次 office_snapshot：office_snapshot_list 顺序与创建顺序一致（显式 order 严格递增：2..6），不受时间戳/随机串字典序影响', async () => {
    const created = []
    for (let i = 0; i < 5; i += 1) {
      const r = await call(ctx1, 'office_snapshot', { path: probePath, label: `rapid-${i}` })
      assert.equal(r.ok, true); assert.match(r.snapId, SNAPID_RE)
      created.push({ snapId: r.snapId, label: `rapid-${i}` })
    }
    const list = await call(ctx1, 'office_snapshot_list', { path: probePath })
    assert.equal(list.ok, true); assert.equal(list.path, probePath); assert.equal(list.total, 6)
    const labels = list.snapshots.map((s) => s.label)
    assert.deepEqual(labels, ['初稿', 'rapid-0', 'rapid-1', 'rapid-2', 'rapid-3', 'rapid-4'], '列表应按创建顺序（最旧→最新）')
    const ids = list.snapshots.map((s) => s.snapId)
    assert.deepEqual(ids.slice(1), created.map((c) => c.snapId))
    const orders = list.snapshots.map((s) => s.order)
    assert.deepEqual(orders, [1, 2, 3, 4, 5, 6], 'order 应显式自增且严格递增')
    for (let i = 1; i < orders.length; i += 1) assert.ok(orders[i] > orders[i - 1])
    for (const s of list.snapshots) { for (const k of ['snapId', 'label', 'createTime', 'size', 'auto']) assert.ok(k in s, `列表项应含 ${k}`) }
    ctx1._list6 = list.snapshots
  })

  // ======================= 用例 3：office_snapshot_list 边界 =======================
  await check('3 office_snapshot_list：无快照文档 → total:0 snapshots:[] 不是错误；不存在文件/目录/空路径 → 中文可读错；每项有 snapId/label/createTime/size/auto', async () => {
    const empty = await call(ctx1, 'office_snapshot_list', { path: noSnapPath })
    assert.equal(empty.ok, true); assert.equal(empty.total, 0); assert.deepEqual(empty.snapshots, [])
    await assert.rejects(() => call(ctx1, 'office_snapshot_list', { path: path.join(tmpDocs, 'does-not-exist.docx') }), /文件不存在/)
    await assert.rejects(() => call(ctx1, 'office_snapshot_list', { path: tmpDocs }), /不是普通文件/)
    await assert.rejects(() => call(ctx1, 'office_snapshot_list', { path: '' }), /path 不能为空/)
    await assert.rejects(() => call(ctx1, 'office_snapshot', { path: path.join(tmpDocs, 'nope.docx') }), /文件不存在/)
    await assert.rejects(() => call(ctx1, 'office_snapshot', { path: tmpDocs }), /不是普通文件/)
    await assert.rejects(() => call(ctx1, 'office_lock_status', { path: path.join(tmpDocs, 'nope.docx') }), /文件不存在/)
    const list = await call(ctx1, 'office_snapshot_list', { path: probePath })
    assert.equal(list.total, 6)
    for (const s of list.snapshots) {
      assert.equal(typeof s.snapId, 'string'); assert.equal(typeof s.label, 'string'); assert.equal(typeof s.createTime, 'number'); assert.equal(typeof s.size, 'number'); assert.equal(typeof s.auto, 'boolean')
    }
    assert.ok(list.snapshots.every((s) => s.size === V1.length && s.auto === false))
  })

  // ======================= 用例 4：快照不可变 =======================
  await check('4 快照不可变：原文件被改成 V2 后，已建快照副本字节仍是 V1，office_snapshot_list 的 size 仍是 V1 大小', async () => {
    writeFileSync(probePath, V2)
    assert.equal(statSync(probePath).size, V2.length)
    for (const s of ctx1._list6) {
      assert.deepEqual(snapshotFileBytes(probeId, s.snapId), V1, `快照 ${s.label} 副本应仍是 V1`)
    }
    const list = await call(ctx1, 'office_snapshot_list', { path: probePath })
    assert.equal(list.total, 6)
    assert.ok(list.snapshots.every((s) => s.size === V1.length && s.createTime === ctx1._list6.find((x) => x.snapId === s.snapId).createTime))
    // 纯函数 listSnapshots 同样返回 order 升序
    assert.deepEqual(listSnapshots(tmpSettings, probeId).map((s) => s.label), ['初稿', 'rapid-0', 'rapid-1', 'rapid-2', 'rapid-3', 'rapid-4'])
  })

  // ======================= 用例 5：回滚 + 回滚前自动备份 =======================
  await check('5 office_restore_snapshot：回滚到 V1 快照 → 原文件字节===V1、backupSnapId≠restoredSnapId 且备份内容===V2（auto:true，label 含「回滚前」）；再回滚到 backup 可拿回 V2；无会话 reopened:false 且不凭空建会话条目', async () => {
    const snap1 = ctx1._snap1
    assert.deepEqual(readFileSync(probePath), V2, '回滚前原文件应为 V2')
    const r = await call(ctx1, 'office_restore_snapshot', { path: probePath, snapId: snap1.snapId })
    assert.equal(r.ok, true)
    assert.equal(r.path, probePath)
    assert.equal(r.restoredSnapId, snap1.snapId)
    assert.equal(r.restoredLabel, '初稿')
    assert.match(r.backupSnapId, SNAPID_RE)
    assert.notEqual(r.backupSnapId, snap1.snapId)
    assert.equal(r.reopened, false, '该文档没有编辑会话 → reopened:false')
    assert.ok(!('newKey' in r), '无会话不应有 newKey')
    assert.deepEqual(readFileSync(probePath), V1, '原文件字节应回到 V1')
    assert.ok(!existsSync(sessionsFile) || !(probeId in (JSON.parse(readFileSync(sessionsFile, 'utf8')).docs || {})), '无会话回滚不应在 doc-sessions.json 里凭空建条目')
    const backupItem = (await call(ctx1, 'office_snapshot_list', { path: probePath })).snapshots.find((s) => s.snapId === r.backupSnapId)
    assert.ok(backupItem, '列表应多出 backup 快照')
    assert.equal(backupItem.auto, true, '回滚前备份应是 auto:true')
    assert.ok(backupItem.label.includes('回滚前'), `backup label 应含「回滚前」，实际 ${backupItem.label}`)
    assert.equal(backupItem.size, V2.length)
    assert.deepEqual(snapshotFileBytes(probeId, r.backupSnapId), V2, 'backup 快照内容应===被替换掉的 V2')
    assert.equal(backupItem.order, 7)
    // 快照本身没被改
    assert.deepEqual(snapshotFileBytes(probeId, snap1.snapId), V1)
    // 再回滚到 backup → 拿回 V2；又产生一份 backup2（内容 === 回滚前的 V1）
    const r2 = await call(ctx1, 'office_restore_snapshot', { path: probePath, snapId: r.backupSnapId })
    assert.equal(r2.ok, true)
    assert.equal(r2.restoredSnapId, r.backupSnapId)
    assert.notEqual(r2.backupSnapId, r.backupSnapId, '再次回滚应产生一份新的备份快照')
    assert.notEqual(r2.backupSnapId, r2.restoredSnapId, '备份快照不应等于被恢复的快照')
    assert.deepEqual(readFileSync(probePath), V2, '回滚到 backup 应拿回 V2')
    assert.deepEqual(snapshotFileBytes(probeId, r2.backupSnapId), V1, '第二次回滚的备份内容应===被替换掉的 V1')
    const list = await call(ctx1, 'office_snapshot_list', { path: probePath })
    assert.equal(list.total, 8, '6 手工 + 2 次回滚备份')
    assert.equal(list.snapshots.filter((s) => s.auto).length, 2)
    assert.equal(list.snapshots[list.snapshots.length - 1].snapId, r2.backupSnapId, '最新条目应是刚做的回滚备份')
    ctx1._backup1 = r.backupSnapId
  })

  // ======================= 用例 6：不存在/非法 snapId；损坏 index.json =======================
  await check('6 snapId 不存在 → 抛「快照不存在」不产生 backup、原文件不变；非法 snapId（../evil、..\\evil、a/b）→ 抛错不越界不改诱饵文件；非法 docId 抛错；损坏 index.json → 列表空且仍能新建快照', async () => {
    const decoy = path.join(tmpRoot, 'decoy.txt')
    writeFileSync(decoy, 'DECOY-DO-NOT-TOUCH')
    const before = readFileSync(probePath)
    const listBefore = (await call(ctx1, 'office_snapshot_list', { path: probePath })).total
    await assert.rejects(() => call(ctx1, 'office_restore_snapshot', { path: probePath, snapId: 'nope-000' }), /快照不存在/)
    assert.deepEqual(readFileSync(probePath), before, '不存在的 snapId 不得改原文件')
    assert.equal((await call(ctx1, 'office_snapshot_list', { path: probePath })).total, listBefore, '不存在的 snapId 不得产生 backup')
    for (const bad of ['../evil', '..\\evil', 'a/b', 'a\\b', '..', '', 'x'.repeat(200)]) {
      await assert.rejects(() => call(ctx1, 'office_restore_snapshot', { path: probePath, snapId: bad }), /非法 snapId|snapId 不能为空/, `snapId=${JSON.stringify(bad)} 应被拒`)
    }
    assert.equal(readFileSync(decoy, 'utf8'), 'DECOY-DO-NOT-TOUCH', '诱饵文件不应被读取/修改')
    assert.deepEqual(readFileSync(probePath), before, '非法 snapId 不得改原文件')
    assert.equal((await call(ctx1, 'office_snapshot_list', { path: probePath })).total, listBefore)
    // 纯函数层：非法 docId 直接抛错；不读 snapshots 根之外
    assert.throws(() => snapshotDirOf(tmpSettings, '../evil'), /非法 docId/)
    assert.throws(() => snapshotDirOf(tmpSettings, 'a/b'), /非法 docId/)
    assert.throws(() => snapshotDirOf(tmpSettings, '..'), /非法 docId/)
    assert.throws(() => snapshotDirOf(tmpSettings, ''), /非法 docId/)
    assert.throws(() => readSnapshotIndex(tmpSettings, '../x'), /非法 docId/)
    assert.throws(() => createSnapshot({ settingsDir: tmpSettings, absPath: probePath, docId: '../evil', label: 'x' }), /非法 docId/)
    assert.deepEqual(readdirSync(path.join(tmpRoot)).filter((n) => n === 'evil' || n.startsWith('evil.')), [], '不应在 snapshots 根之外写出任何文件')
    assert.equal(readSnapshotIndex(tmpSettings, probeId).items.length, listBefore)
    // 损坏 index.json：用 noSnapPath（此时还没快照）
    mkdirSync(snapDir(noSnapId), { recursive: true })
    writeFileSync(path.join(snapDir(noSnapId), 'index.json'), '{this is not json')
    const empty = await call(ctx1, 'office_snapshot_list', { path: noSnapPath })
    assert.equal(empty.ok, true); assert.equal(empty.total, 0); assert.deepEqual(empty.snapshots, [], '坏索引 → 列表空（不抛）')
    const made = await call(ctx1, 'office_snapshot', { path: noSnapPath, label: 'after-corrupt' })
    assert.equal(made.ok, true); assert.match(made.snapId, SNAPID_RE)
    const after = await call(ctx1, 'office_snapshot_list', { path: noSnapPath })
    assert.equal(after.total, 1); assert.equal(after.snapshots[0].label, 'after-corrupt')
    assert.equal(readIndexRaw(noSnapId).version, 1, '坏索引被新索引覆盖重建')
  })

  // ======================= 用例 7：软锁三件套 =======================
  await check('7 软锁三件套：office_lock 默认 lockedBy=agent/note 空/lockedAt 数字；lock_status 一致；重复加锁被拒含持有人；lockedBy 不匹配不能解且锁仍在；不传 lockedBy 无条件解；无锁解锁报错；持名/note 生效；长度校验', async () => {
    const t0 = Date.now()
    const r = await call(ctx1, 'office_lock', { path: probePath })
    assert.equal(r.ok, true); assert.equal(r.path, probePath)
    assert.equal(r.lock.lockedBy, 'agent', 'lockedBy 缺省 agent'); assert.equal(r.lock.note, ''); assert.equal(typeof r.lock.lockedAt, 'number')
    assert.ok(r.lock.lockedAt >= t0 && r.lock.lockedAt <= Date.now() + 1000)
    const st = await call(ctx1, 'office_lock_status', { path: probePath })
    assert.equal(st.ok, true); assert.equal(st.locked, true); assert.deepEqual(st.lock, r.lock)
    assert.equal(typeof st.locked, 'boolean')
    // 文件落盘形如 locks.json
    assert.ok(existsSync(locksFile), 'locks.json 应落盘')
    const lf = readLocksFile()
    assert.equal(lf.version, 1)
    assert.deepEqual(lf.locks[probeId], r.lock)
    assert.equal(lockOf(tmpSettings, probeId).lockedBy, 'agent')
    // 重复加锁被拒，错误含当前持有人与时间
    await assert.rejects(() => call(ctx1, 'office_lock', { path: probePath, lockedBy: 'bob' }), (e) => e.message.includes('agent') && e.message.includes('已') && e.message.includes('软锁') && /lockedAt=/.test(e.message), '重复加锁错误应含当前持有人与 lockedAt')
    assert.equal(lockOf(tmpSettings, probeId).lockedBy, 'agent', '被拒的加锁不得覆盖原锁')
    // 不匹配的 lockedBy 不能解
    await assert.rejects(() => call(ctx1, 'office_unlock', { path: probePath, lockedBy: 'other' }), /agent|不是持有者/)
    assert.equal(lockOf(tmpSettings, probeId).lockedBy, 'agent', '解锁失败锁应仍在')
    // 不传 lockedBy → 无条件解锁
    const un = await call(ctx1, 'office_unlock', { path: probePath })
    assert.equal(un.ok, true); assert.equal(un.path, probePath); assert.equal(typeof un.msg, 'string')
    const st2 = await call(ctx1, 'office_lock_status', { path: probePath })
    assert.equal(st2.ok, true); assert.equal(st2.locked, false); assert.equal(st2.lock, null)
    assert.deepEqual(readLocksFile().locks, {}, '解锁后 locks 应为空对象')
    // 无锁时解锁 → 抛错
    await assert.rejects(() => call(ctx1, 'office_unlock', { path: probePath }), /没有软锁/)
    // 具名 + note；空 lockedBy 也回落 agent
    await call(ctx1, 'office_lock', { path: noSnapPath, lockedBy: 'alice', note: '审核中' })
    const stA = await call(ctx1, 'office_lock_status', { path: noSnapPath })
    assert.equal(stA.locked, true); assert.equal(stA.lock.lockedBy, 'alice'); assert.equal(stA.lock.note, '审核中')
    await assert.rejects(() => call(ctx1, 'office_unlock', { path: noSnapPath, lockedBy: 'bob' }), /alice|不是持有者/)
    assert.equal(lockOf(tmpSettings, noSnapId).lockedBy, 'alice', 'bob 解锁被拒后锁仍在')
    const okA = await call(ctx1, 'office_unlock', { path: noSnapPath, lockedBy: 'alice' })
    assert.equal(okA.ok, true); assert.equal(lockOf(tmpSettings, noSnapId), null)
    const emptyHolder = await call(ctx1, 'office_lock', { path: noSnapPath, lockedBy: '' })
    assert.equal(emptyHolder.lock.lockedBy, 'agent', '空 lockedBy 回落 agent')
    await call(ctx1, 'office_unlock', { path: noSnapPath, lockedBy: 'agent' })
    await assert.rejects(() => call(ctx1, 'office_lock', { path: noSnapPath, lockedBy: 'x'.repeat(65) }), /过长/)
    await assert.rejects(() => call(ctx1, 'office_lock', { path: noSnapPath, lockedBy: 'a\nb' }), /控制字符|换行/)
    assert.equal(lockOf(tmpSettings, noSnapId), null, '非法 lockedBy 不应留下锁')
  })
} catch (e) {
  failure = e
}

if (!failure) {
  try {
    // ======================= 用例 8：软锁拦截回滚；持有者放行 =======================
    await check('8 软锁拦截 office_restore_snapshot：alice 持锁时 bob 或未报持有者 → 抛错、原文件未变、无新 backup；alice 放行（回滚+备份）；解锁后无 lockedBy 放行；office_snapshot 在锁下仍可执行；assertWritable 预留守卫', async () => {
      const lockDoc = path.join(tmpDocs, 'lockdoc.docx')
      writeFileSync(lockDoc, 'LOCKDOC-V1-BASE')
      const lockId = docIdFor(lockDoc)
      const s1 = await call(ctx1, 'office_snapshot', { path: lockDoc, label: 'LOCK-BASE' })
      writeFileSync(lockDoc, 'LOCKDOC-V2-CHANGED')
      await call(ctx1, 'office_lock', { path: lockDoc, lockedBy: 'alice', note: '审核中' })
      const countBefore = (await call(ctx1, 'office_snapshot_list', { path: lockDoc })).total
      const hitsBefore = fetchHits
      await assert.rejects(() => call(ctx1, 'office_restore_snapshot', { path: lockDoc, snapId: s1.snapId, lockedBy: 'bob' }), (e) => e.message.includes('alice') && e.message.includes('软锁') && e.message.includes('审核中'))
      await assert.rejects(() => call(ctx1, 'office_restore_snapshot', { path: lockDoc, snapId: s1.snapId }), /alice/, '未报 lockedBy 也应被拦截')
      assert.equal(readFileSync(lockDoc, 'utf8'), 'LOCKDOC-V2-CHANGED', '被锁拦截后原文件不得变')
      assert.equal((await call(ctx1, 'office_snapshot_list', { path: lockDoc })).total, countBefore, '被锁拦截不应产生 backup 快照')
      assert.equal(fetchHits, hitsBefore)
      // office_snapshot 只读原文件、写快照目录：锁下仍可执行
      const underLock = await call(ctx1, 'office_snapshot', { path: lockDoc, label: 'under-lock' })
      assert.equal(underLock.ok, true); assert.equal(underLock.label, 'under-lock')
      assert.deepEqual(snapshotFileBytes(lockId, underLock.snapId), Buffer.from('LOCKDOC-V2-CHANGED'))
      // 持有者放行
      const r = await call(ctx1, 'office_restore_snapshot', { path: lockDoc, snapId: s1.snapId, lockedBy: 'alice' })
      assert.equal(r.ok, true); assert.equal(r.restoredSnapId, s1.snapId)
      assert.equal(readFileSync(lockDoc, 'utf8'), 'LOCKDOC-V1-BASE', '持有者放行后应回滚到 V1')
      assert.equal(readFileSync(path.join(snapDir(lockId), `${r.backupSnapId}.docx`), 'utf8'), 'LOCKDOC-V2-CHANGED', 'backup 内容应是被替换的 V2')
      assert.equal(r.reopened, false)
      assert.equal(lockOf(tmpSettings, lockId).lockedBy, 'alice', '回滚不应自动解锁')
      // 持有者解锁后，无 lockedBy 的回滚也放行
      await call(ctx1, 'office_unlock', { path: lockDoc, lockedBy: 'alice' })
      const r2 = await call(ctx1, 'office_restore_snapshot', { path: lockDoc, snapId: r.backupSnapId })
      assert.equal(r2.ok, true); assert.equal(readFileSync(lockDoc, 'utf8'), 'LOCKDOC-V2-CHANGED')
      // 预留守卫 assertWritable / lockNoticeFor 纯函数
      const pureDir = path.join(tmpRoot, 'locks-pure'); mkdirSync(pureDir, { recursive: true })
      const pid = docIdFor(lockDoc)
      acquireLock(pureDir, pid, { lockedBy: 'alice', note: 'n' })
      assert.throws(() => assertWritable(pureDir, pid, { lockedBy: 'bob' }), /alice/)
      assert.throws(() => assertWritable(pureDir, pid, {}), /alice/)
      assert.doesNotThrow(() => assertWritable(pureDir, pid, { lockedBy: 'alice' }), '持有者应放行 assertWritable')
      assert.ok(lockNoticeFor(pureDir, pid).includes('alice'))
      assert.throws(() => releaseLock(pureDir, pid, { lockedBy: 'bob' }), /alice/)
      releaseLock(pureDir, pid, { lockedBy: 'alice' })
      assert.equal(lockOf(pureDir, pid), null)
      assert.doesNotThrow(() => assertWritable(pureDir, pid, { lockedBy: 'anyone' }))
      assert.equal(lockNoticeFor(pureDir, pid), null, '无锁时 lockNoticeFor → null')
      assert.throws(() => releaseLock(pureDir, pid), /没有软锁/)
    })

    // ======================= 用例 9：软锁不影响保存回调 + 回调自动快照 + lockNotice =======================
    await check('9 软锁不拒收用户保存：被 alice 锁住的文档收到合法签名 status 2 回调 → 写盘成功（字节=新内容）、lastCallback.saved:true、lockNotice 含 alice/审核中；写回前已自动打 auto 快照（字节=旧内容）；解锁后再保存 lockNotice===null 且自动快照 +1；status 4 / stale key 不打快照', async () => {
      const cbDoc = path.join(tmpDocs, 'cbdoc.docx')
      const CB_V1 = Buffer.from('CB-V1-OLD-CONTENT-to-be-snapshotted')
      writeFileSync(cbDoc, CB_V1)
      const cbId = docIdFor(cbDoc)
      const o = await request(port1, 'GET', `/open?path=${encodeURIComponent(cbDoc)}`)
      assert.equal(o.status, 200, `open 应 200：${o.text}`)
      const key = o.json.key
      assert.match(key, HEX32)
      assert.equal(o.json.id, cbId)
      await call(ctx1, 'office_lock', { path: cbDoc, lockedBy: 'alice', note: '审核中' })
      const r1 = await postCallback(port1, cbId, { key, status: 2, url: FAKE })
      assert.equal(r1.status, 200); assert.deepEqual(r1.json, { error: 0 }, '软锁不得拒收用户保存')
      assert.deepEqual(readFileSync(cbDoc), SAVED, '用户保存应已写盘（NEW 字节）')
      let lc = readLastCb()
      assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.key, key); assert.equal(lc.status, 2)
      assert.equal(typeof lc.lockNotice, 'string', '被锁时 lastCallback.lockNotice 应为提示字符串')
      assert.ok(lc.lockNotice.includes('alice') && lc.lockNotice.includes('审核中'), `lockNotice 应含持有人与 note，实际：${lc.lockNotice}`)
      let list = await call(ctx1, 'office_snapshot_list', { path: cbDoc })
      assert.equal(list.total, 1, '保存回调写回前应自动打一份快照')
      assert.equal(list.snapshots[0].auto, true)
      assert.equal(list.snapshots[0].label, '保存回调前自动备份（status=2）')
      assert.equal(list.snapshots[0].size, CB_V1.length)
      assert.deepEqual(snapshotFileBytes(cbId, list.snapshots[0].snapId), CB_V1, '自动快照字节应===写回前的旧内容')
      assert.ok(readFileSync(path.join(tmpSettings, 'plugin.log'), 'utf8').includes('已写回'), '日志应有「已写回」')
      const firstAuto = list.snapshots[0].snapId
      // 解锁后再保存（status 6，同 key 仍有效）：仍自动快照（内容是这次的旧内容=SAVED），lockNotice 为 null
      await call(ctx1, 'office_unlock', { path: cbDoc, lockedBy: 'alice' })
      const r2 = await postCallback(port1, cbId, { key, status: 6, url: FAKE })
      assert.equal(r2.status, 200); assert.deepEqual(r2.json, { error: 0 })
      lc = readLastCb()
      assert.equal(lc.saved, true); assert.equal(lc.error, null); assert.equal(lc.key, key); assert.equal(lc.status, 6)
      assert.equal(lc.lockNotice, null, '无锁时 lockNotice 为 null（字段始终存在）')
      assert.ok(Object.prototype.hasOwnProperty.call(lc, 'lockNotice'), 'lockNotice 字段始终在 lastCallback 里')
      list = await call(ctx1, 'office_snapshot_list', { path: cbDoc })
      assert.equal(list.total, 2, '第二次保存再 +1 自动快照')
      assert.equal(list.snapshots[0].snapId, firstAuto, '旧自动快照仍在')
      assert.equal(list.snapshots[1].auto, true)
      assert.equal(list.snapshots[1].label, '保存回调前自动备份（status=6）')
      assert.deepEqual(snapshotFileBytes(cbId, list.snapshots[1].snapId), SAVED, '第二份自动快照字节===第二次写回前的内容')
      const hitsBefore = fetchHits
      // status 4（有效 token、key 正确）：只记录，不打快照、不改 lastCallback.lockNotice（为 null）
      const r4 = await postCallback(port1, cbId, { key, status: 4 })
      assert.deepEqual(r4.json, { error: 0 })
      assert.equal((await call(ctx1, 'office_snapshot_list', { path: cbDoc })).total, 2, 'status 4 不应打快照')
      assert.equal(readLastCb().lockNotice, null); assert.equal(readLastCb().status, 4)
      // stale key：不写盘不下载不打快照
      const rs = await postCallback(port1, cbId, { key: 'f'.repeat(32), status: 2, url: FAKE })
      assert.deepEqual(rs.json, { error: 0 })
      assert.equal(readLastCb().error, 'stale key')
      assert.equal((await call(ctx1, 'office_snapshot_list', { path: cbDoc })).total, 2, 'stale key 不应打快照')
      assert.equal(fetchHits, hitsBefore, 'status 4 / stale key 不应下载')
      ctx1._cbDoc = cbDoc; ctx1._cbId = cbId
    })
  } catch (e) { failure = e }
}

if (!failure) {
  try {
    // ======================= 用例 10：回滚轮换会话 key =======================
    await check('10 office_restore_snapshot 轮换会话 key：有会话 → reopened:true、newKey 32hex≠旧 key、generation+1、office_status 同步；旧 key 回调 stale 不写，新 key 可写；无会话文档回滚 reopened:false 且 doc-sessions.json 不凭空加条目', async () => {
      const dS = path.join(tmpRoot, 'docs-session'); const sS = path.join(tmpRoot, 'settings-session')
      mkdirSync(dS, { recursive: true }); mkdirSync(sS, { recursive: true })
      const pS = await freePort()
      ctxS = await startInstance({ settingsDir: sS, docsDir: dS, docserverUrl: FAKE_DS, port: pS })
      heldCtxs.push(ctxS)
      const live = path.join(dS, 'live.docx')
      writeFileSync(live, 'SESSION-V1-CONTENT')
      const opened = await call(ctxS, 'office_open', { path: live })
      const K1 = opened.key
      assert.equal(opened.ok, true, `office_open 应成功（假 DS healthcheck true）：${JSON.stringify(opened)}`)
      assert.match(K1, HEX32); assert.equal(opened.generation, 1)
      const liveId = docIdFor(live)
      const oldSnap = await call(ctxS, 'office_snapshot', { path: live, label: 'SESSION-BASE' })
      assert.deepEqual(snapBytesIn(sS, liveId, oldSnap.snapId), Buffer.from('SESSION-V1-CONTENT'))
      writeFileSync(live, 'SESSION-V2-EDITED-CONTENT')
      const r = await call(ctxS, 'office_restore_snapshot', { path: live, snapId: oldSnap.snapId })
      assert.equal(r.ok, true)
      assert.equal(r.reopened, true, '有编辑会话 → reopened:true')
      assert.match(r.newKey, HEX32, 'newKey 应为 32hex 随机 key')
      assert.notEqual(r.newKey, K1, '回滚后应轮换出新 key')
      assert.equal(r.generation, 2, 'generation 应 +1')
      assert.equal(r.backupSnapId, r.backupSnapId); assert.notEqual(r.backupSnapId, oldSnap.snapId)
      assert.ok(typeof r.msg === 'string' && r.msg.includes('重新 office_open'), 'msg 应提示重新 office_open')
      assert.equal(readFileSync(live, 'utf8'), 'SESSION-V1-CONTENT', '原文件应回到旧版本')
      assert.equal(snapBytesIn(sS, liveId, r.backupSnapId).toString('utf8'), 'SESSION-V2-EDITED-CONTENT', '回滚前备份应是编辑后的 V2')
      const st = await call(ctxS, 'office_status', {})
      const reg = st.registered.find((d) => d.path === live)
      assert.ok(reg, 'office_status.registered 应含该文档')
      assert.equal(reg.key, r.newKey, 'office_status 应显示轮换后的 newKey')
      assert.equal(reg.generation, 2)
      // 旧 key K1 回调 → stale key 不写盘
      const rOld = await postCallback(pS, liveId, { key: K1, status: 2, url: FAKE })
      assert.equal(rOld.status, 200); assert.deepEqual(rOld.json, { error: 0 })
      assert.equal(readFileSync(live, 'utf8'), 'SESSION-V1-CONTENT', '旧 key 回调不得写盘')
      const lcOld = JSON.parse(readFileSync(path.join(sS, 'last-callback.json'), 'utf8'))
      assert.equal(lcOld.error, 'stale key'); assert.equal(lcOld.saved, false)
      // 新 key 回调 → 写盘成功
      const rNew = await postCallback(pS, liveId, { key: r.newKey, status: 2, url: FAKE })
      assert.equal(rNew.status, 200); assert.deepEqual(rNew.json, { error: 0 })
      assert.deepEqual(readFileSync(live), SAVED, '新 key 回调应写盘成功')
      const lcNew = JSON.parse(readFileSync(path.join(sS, 'last-callback.json'), 'utf8'))
      assert.equal(lcNew.saved, true); assert.equal(lcNew.error, null); assert.equal(lcNew.key, r.newKey)
      // 无会话文档：reopened:false，无 newKey，doc-sessions.json 不出现凭空条目
      const nosess = path.join(dS, 'nosess.docx')
      writeFileSync(nosess, 'NOSESS-V1')
      const nosessSnap = await call(ctxS, 'office_snapshot', { path: nosess, label: 'NOSESS-BASE' })
      writeFileSync(nosess, 'NOSESS-V2')
      const rn = await call(ctxS, 'office_restore_snapshot', { path: nosess, snapId: nosessSnap.snapId })
      assert.equal(rn.ok, true); assert.equal(rn.reopened, false); assert.ok(!('newKey' in rn))
      assert.equal(readFileSync(nosess, 'utf8'), 'NOSESS-V1')
      const sessionsS = JSON.parse(readFileSync(path.join(sS, 'doc-sessions.json'), 'utf8'))
      assert.ok(!(docIdFor(nosess) in sessionsS.docs), '无会话回滚不应在 doc-sessions.json 凭空加条目')
      assert.ok(docIdFor(live) in sessionsS.docs)
      assert.equal(sessionsS.docs[liveId].key, r.newKey, '轮换后的新 key 应持久化')
    })
  } catch (e) { failure = e }
}

if (!failure) {
  try {
    // ======================= 用例 11：自动快照上限与淘汰 =======================
    await check('11 maxAutoSnapshots:3 实例连续 5 次保存回调 → 自动快照只剩最近 3 份（被淘汰的副本文件也不在），手工快照 2 份全在；maxAutoSnapshots:0 → 回调前不再打自动快照（但回滚前备份仍创建并保留）；默认（不传）=20 → 22 次保存只留 20 份', async () => {
      const dA = path.join(tmpRoot, 'docs-auto'); const sA = path.join(tmpRoot, 'settings-auto')
      mkdirSync(dA, { recursive: true }); mkdirSync(sA, { recursive: true })
      const pA = await freePort()
      ctxA = await startInstance({ settingsDir: sA, docsDir: dA, docserverUrl: 'http://127.0.0.1:1', port: pA, maxAutoSnapshots: 3 })
      heldCtxs.push(ctxA)
      const docA = path.join(dA, 'auto.docx'); writeFileSync(docA, 'A0-INITIAL')
      const idA = docIdFor(docA)
      const opened = await request(pA, 'GET', `/open?path=${encodeURIComponent(docA)}`)
      assert.equal(opened.status, 200); const keyA = opened.json.key
      const manual1 = await call(ctxA, 'office_snapshot', { path: docA, label: 'MANUAL-1' }) // order 1
      assert.equal(manual1.ok, true)
      const autosExpected = [] // 每次保存前的旧内容
      let prev = 'A0-INITIAL'
      for (let i = 1; i <= 2; i += 1) {
        autosExpected.push(prev)
        const r = await postCallback(pA, idA, { key: keyA, status: 2, url: FAKE_V(i) })
        assert.deepEqual(r.json, { error: 0 })
        prev = `SAVED-BODY-${i}`
        assert.equal(readFileSync(docA, 'utf8'), prev)
      }
      const manual2 = await call(ctxA, 'office_snapshot', { path: docA, label: 'MANUAL-2' }) // order 4? manual1=1, auto before save1=2, auto before save2=3, manual2=4
      assert.equal(manual2.ok, true)
      for (let i = 3; i <= 5; i += 1) {
        autosExpected.push(prev)
        const r = await postCallback(pA, idA, { key: keyA, status: 2, url: FAKE_V(i) })
        assert.deepEqual(r.json, { error: 0 })
        prev = `SAVED-BODY-${i}`
        assert.equal(readFileSync(docA, 'utf8'), prev)
      }
      const list = await call(ctxA, 'office_snapshot_list', { path: docA })
      const autos = list.snapshots.filter((s) => s.auto === true)
      const manuals = list.snapshots.filter((s) => s.auto === false)
      assert.equal(list.total, 5, `2 手工 + 3 自动 = 5（实际 ${list.total}）`)
      assert.equal(manuals.length, 2, '手工快照不淘汰')
      assert.deepEqual(manuals.map((m) => m.label), ['MANUAL-1', 'MANUAL-2'])
      assert.equal(autos.length, 3, '自动快照只留最近 3 份')
      // 最近 3 份对应第 3/4/5 次保存前的旧内容：SAVED-BODY-2 / 3 / 4
      assert.deepEqual(autos.map((a) => a.label), ['保存回调前自动备份（status=2）', '保存回调前自动备份（status=2）', '保存回调前自动备份（status=2）'])
      assert.deepEqual(autos.map((a) => snapBytesIn(sA, idA, a.snapId).toString('utf8')), ['SAVED-BODY-2', 'SAVED-BODY-3', 'SAVED-BODY-4'], '保留的应是最新 3 份自动快照（按 order）')
      // 索引里也不再有被淘汰的两个（前两次保存前的 A0-INITIAL 与 SAVED-BODY-1）
      const idx = JSON.parse(readFileSync(path.join(snapDirIn(sA, idA), 'index.json'), 'utf8'))
      assert.equal(idx.items.length, 5)
      const allFileNames = readdirSync(snapDirIn(sA, idA)).filter((n) => n !== 'index.json')
      assert.equal(allFileNames.length, 5, '被淘汰者的副本文件应已删除（目录里只剩 5 个快照副本）')
      for (const it of idx.items) assert.ok(allFileNames.includes(`${it.snapId}.${it.ext}`), `索引条目 ${it.snapId} 应有对应副本文件`)
      assert.ok(!idx.items.some((it) => it.label.includes('status=2') && [autosExpected[0], autosExpected[1]].includes(snapBytesIn(sA, idA, it.snapId, it.ext).toString('utf8'))), '被淘汰的旧内容不应还在索引里')
      // pruneAutoSnapshots(…, 0) 纯函数：不淘汰（0 在调用方语义是关闭自动快照）
      assert.deepEqual(pruneAutoSnapshots(sA, idA, 0), { removed: [], kept: 5 })
      assert.equal(listSnapshots(sA, idA).length, 5)

      // ---- maxAutoSnapshots: 0 → 关闭「保存回调前自动快照」；回滚前备份仍创建并保留 ----
      const d0 = path.join(tmpRoot, 'docs-auto0'); const s0s = path.join(tmpRoot, 'settings-auto0')
      mkdirSync(d0, { recursive: true }); mkdirSync(s0s, { recursive: true })
      const p0 = await freePort()
      ctx0 = await startInstance({ settingsDir: s0s, docsDir: d0, docserverUrl: 'http://127.0.0.1:1', port: p0, maxAutoSnapshots: 0 })
      heldCtxs.push(ctx0)
      const doc0 = path.join(d0, 'zero.docx'); writeFileSync(doc0, 'Z0-INITIAL')
      const id0 = docIdFor(doc0)
      const o0 = await request(p0, 'GET', `/open?path=${encodeURIComponent(doc0)}`)
      const key0 = o0.json.key
      const r01 = await postCallback(p0, id0, { key: key0, status: 2, url: FAKE_V(1) })
      assert.deepEqual(r01.json, { error: 0 })
      assert.equal(readFileSync(doc0, 'utf8'), 'SAVED-BODY-1')
      assert.equal((await call(ctx0, 'office_snapshot_list', { path: doc0 })).total, 0, 'maxAutoSnapshots:0 → 保存回调前不再打自动快照')
      const m0 = await call(ctx0, 'office_snapshot', { path: doc0, label: 'ZERO-MANUAL' })
      assert.equal(m0.ok, true)
      const r0 = await call(ctx0, 'office_restore_snapshot', { path: doc0, snapId: m0.snapId })
      assert.equal(r0.ok, true)
      assert.equal(readFileSync(doc0, 'utf8'), 'SAVED-BODY-1')
      const l0 = await call(ctx0, 'office_snapshot_list', { path: doc0 })
      assert.equal(l0.total, 2, '0 语义下回滚前备份（auto）仍创建并保留：手工 1 + 备份 1')
      assert.equal(l0.snapshots.filter((s) => s.auto === true).length, 1)
      const lc0 = JSON.parse(readFileSync(path.join(s0s, 'last-callback.json'), 'utf8'))
      assert.equal(lc0.saved, true)

      // ---- 默认（不传 maxAutoSnapshots）= 20 ----
      const dD = path.join(tmpRoot, 'docs-auto20'); const sD = path.join(tmpRoot, 'settings-auto20')
      mkdirSync(dD, { recursive: true }); mkdirSync(sD, { recursive: true })
      const pD = await freePort()
      ctxD = await startInstance({ settingsDir: sD, docsDir: dD, docserverUrl: 'http://127.0.0.1:1', port: pD })
      heldCtxs.push(ctxD)
      const docD = path.join(dD, 'default.docx'); writeFileSync(docD, 'D0-INITIAL')
      const idD = docIdFor(docD)
      const oD = await request(pD, 'GET', `/open?path=${encodeURIComponent(docD)}`)
      const keyD = oD.json.key
      for (let i = 1; i <= 22; i += 1) {
        const r = await postCallback(pD, idD, { key: keyD, status: 2, url: FAKE_V(i) })
        assert.deepEqual(r.json, { error: 0 })
      }
      const listD = await call(ctxD, 'office_snapshot_list', { path: docD })
      const autosD = listD.snapshots.filter((s) => s.auto === true)
      assert.equal(autosD.length, 20, `默认 maxAutoSnapshots 应保留最近 20 份自动快照，实际 ${autosD.length}`)
      assert.equal(readFileSync(docD, 'utf8'), 'SAVED-BODY-22')
      // 最新一份自动快照 = 第 22 次保存前的内容 SAVED-BODY-21；最旧保留的 = 第 3 次保存前 SAVED-BODY-2
      assert.equal(snapBytesIn(sD, idD, autosD[autosD.length - 1].snapId).toString('utf8'), 'SAVED-BODY-21')
      assert.equal(snapBytesIn(sD, idD, autosD[0].snapId).toString('utf8'), 'SAVED-BODY-2')
      assert.equal(readdirSync(snapDirIn(sD, idD)).filter((n) => n !== 'index.json').length, 20)
    })
  } catch (e) { failure = e }
}

if (!failure) {
  try {
    // ======================= 用例 12：持久化 / 重启恢复 =======================
    await check('12 持久化/重启：office_snapshot 与 office_lock 写入后 dispose → 同 settingsDir 新实例 → office_snapshot_list 仍列出旧快照、office_lock_status 仍是被同一持有人锁、带正确 lockedBy 的 office_restore_snapshot 可用（解锁后无 lockedBy 也可用）', async () => {
      writeFileSync(probePath, 'PERSIST-BASE-CONTENT')
      const persistSnap = await call(ctx1, 'office_snapshot', { path: probePath, label: 'PERSIST-CHECK' })
      assert.equal(persistSnap.ok, true)
      writeFileSync(probePath, 'PERSIST-MODIFIED-CONTENT')
      const locked = await call(ctx1, 'office_lock', { path: probePath, lockedBy: 'carol', note: '重启前加锁' })
      assert.equal(locked.ok, true)
      const lockedAt = locked.lock.lockedAt
      const totalBefore = (await call(ctx1, 'office_snapshot_list', { path: probePath })).total
      assert.ok(totalBefore >= 9)
      await assert.rejects(() => call(ctx1, 'office_restore_snapshot', { path: probePath, snapId: persistSnap.snapId, lockedBy: 'dave' }), /carol/)

      // 重启：dispose ctx1，用同一 settingsDir/docsDir 起 ctx2
      await ctx1._dispose()
      ctx1 = null
      port2 = await freePort()
      ctx2 = await startInstance({ settingsDir: tmpSettings, docsDir: tmpDocs, docserverUrl: 'http://127.0.0.1:1', port: port2 })
      heldCtxs.push(ctx2)
      const list = await call(ctx2, 'office_snapshot_list', { path: probePath })
      assert.equal(list.total, totalBefore, '重启后旧快照应全部还在')
      assert.ok(list.snapshots.some((s) => s.snapId === persistSnap.snapId && s.label === 'PERSIST-CHECK' && s.auto === false))
      const st = await call(ctx2, 'office_lock_status', { path: probePath })
      assert.equal(st.locked, true, '重启后锁仍在'); assert.equal(st.lock.lockedBy, 'carol'); assert.equal(st.lock.note, '重启前加锁'); assert.equal(st.lock.lockedAt, lockedAt)
      // 锁保护在重启后依然生效；持有者放行回滚
      await assert.rejects(() => call(ctx2, 'office_restore_snapshot', { path: probePath, snapId: persistSnap.snapId }), /carol/)
      assert.equal(readFileSync(probePath, 'utf8'), 'PERSIST-MODIFIED-CONTENT')
      const rr = await call(ctx2, 'office_restore_snapshot', { path: probePath, snapId: persistSnap.snapId, lockedBy: 'carol' })
      assert.equal(rr.ok, true); assert.equal(rr.reopened, false, 'probe 无编辑会话 → reopened:false')
      assert.equal(readFileSync(probePath, 'utf8'), 'PERSIST-BASE-CONTENT', '重启后回滚应恢复到旧内容')
      assert.equal(readFileSync(path.join(snapDir(probeId), `${rr.backupSnapId}.docx`), 'utf8'), 'PERSIST-MODIFIED-CONTENT', '备份应是被替换的修改版')
      const listAfter = await call(ctx2, 'office_snapshot_list', { path: probePath })
      assert.equal(listAfter.total, totalBefore + 1, '回滚新增一份备份')
      // carol 解锁后，无 lockedBy 的回滚也可用
      const un = await call(ctx2, 'office_unlock', { path: probePath, lockedBy: 'carol' })
      assert.equal(un.ok, true)
      assert.equal((await call(ctx2, 'office_lock_status', { path: probePath })).locked, false)
      const rr2 = await call(ctx2, 'office_restore_snapshot', { path: probePath, snapId: rr.backupSnapId })
      assert.equal(rr2.ok, true); assert.equal(readFileSync(probePath, 'utf8'), 'PERSIST-MODIFIED-CONTENT')
    })
  } catch (e) { failure = e }
}

if (!failure) {
  try {
    // ======================= 用例 13：白名单 / 泄露 / 坏文件 / 原子写 =======================
    await check('13 白名单与泄露：index.json 条目只含 7 个白名单字段、locks.json 只含 {lockedBy,note,lockedAt}；所有索引/locks.json/doc-sessions.json/last-callback.json/plugin.log 与工具返回值不含 secret、JWT 原文、签名段、Bearer/Authorization/jwtSecret；坏 locks.json 读回空且仍可加锁；无 .tmp- 残留', async () => {
      // 先加一把锁，保证 locks.json 内容非空
      const lk = await call(ctx2, 'office_lock', { path: probePath, lockedBy: 'dave', note: 'leak-scan' })
      assert.equal(lk.ok, true)
      const rawLocks = readFileSync(locksFile, 'utf8')
      const lf = JSON.parse(rawLocks)
      assert.equal(lf.version, 1)
      assert.deepEqual(Object.keys(lf.locks[probeId]).sort(), ['lockedAt', 'lockedBy', 'note'])
      assert.equal(lf.locks[probeId].lockedBy, 'dave'); assert.equal(lf.locks[probeId].note, 'leak-scan'); assert.equal(typeof lf.locks[probeId].lockedAt, 'number')
      // locksCount 摘要（office_status 新字段）
      assert.equal((await call(ctx2, 'office_status', {})).locksCount, 1, 'office_status.locksCount 应为当前锁数')

      const artifacts = []
      const addDir = (label, dir) => {
        for (const n of readdirSync(dir, { withFileTypes: true })) {
          const full = path.join(dir, n.name)
          if (n.isDirectory()) addDir(label, full)
          else if (n.name === 'index.json' || n.name.endsWith('.json')) artifacts.push([`${label}/${n.name}`, readFileSync(full, 'utf8')])
        }
      }
      // 所有 snapshots/<docId>/index.json
      for (const d of readdirSync(snapshotsRoot)) {
        const idxFile = path.join(snapshotsRoot, d, 'index.json')
        assert.ok(existsSync(idxFile))
        const raw = readFileSync(idxFile, 'utf8')
        artifacts.push([`snapshots/${d}/index.json`, raw])
        const parsed = JSON.parse(raw)
        assert.equal(parsed.version, 1); assert.equal(parsed.docId, d)
        for (const it of parsed.items) assert.deepEqual(Object.keys(it).sort(), SNAP_ITEM_KEYS, '索引条目只含白名单字段')
      }
      artifacts.push(['locks.json', rawLocks])
      for (const f of ['doc-sessions.json', 'last-callback.json', 'plugin.log']) {
        const full = path.join(tmpSettings, f)
        if (existsSync(full)) artifacts.push([f, readFileSync(full, 'utf8')])
      }
      for (const d of ['settings-session', 'settings-auto', 'settings-auto0', 'settings-auto20']) {
        const dir = path.join(tmpRoot, d)
        for (const f of ['doc-sessions.json', 'last-callback.json', 'plugin.log', 'locks.json']) {
          const full = path.join(dir, f)
          if (existsSync(full)) artifacts.push([`${d}/${f}`, readFileSync(full, 'utf8')])
        }
        if (existsSync(path.join(dir, 'snapshots'))) addDir(d, path.join(dir, 'snapshots'))
      }
      const toolOutputs = {
        office_status: JSON.stringify(await call(ctx2, 'office_status', {})),
        office_snapshot_list: JSON.stringify(await call(ctx2, 'office_snapshot_list', { path: probePath })),
        office_lock_status: JSON.stringify(await call(ctx2, 'office_lock_status', { path: probePath })),
        'lastCallback': JSON.stringify((await call(ctx2, 'office_status', {})).lastCallback),
      }
      artifacts.push(...Object.entries(toolOutputs))
      const sigs = [...new Set(tokensSeen.map((t) => t.split('.')[2]))].filter(Boolean)
      assert.ok(sigs.length > 0, '应至少签过 token')
      for (const [label, text] of artifacts) {
        assert.ok(!text.includes(SECRET), `${label} 不得含 secret`)
        assert.ok(!text.includes('eyJ'), `${label} 不得含 JWT/token 原文`)
        for (const sg of sigs) assert.ok(!text.includes(sg), `${label} 不得含 token 签名段`)
        assert.ok(!text.includes('Bearer '), `${label} 不得含 Bearer`)
      }
      for (const [label, text] of [...Object.entries(toolOutputs), ['locks.json', rawLocks]]) {
        for (const f of ['"token"', '"authorization"', 'jwtSecret']) assert.ok(!text.includes(f), `${label} 不得含 ${f}`)
      }
      // 原子写：无 .tmp- 残留（顶层 + snapshots 下有文件的地方）
      assert.deepEqual(readdirSync(tmpSettings).filter((n) => n.includes('.tmp-')), [], 'settingsDir 顶层不应残留 .tmp- 文件')
      assert.deepEqual(noTmpFilesUnder(snapshotsRoot), [], 'snapshots 下不应残留 .tmp- 文件')
      for (const d of ['settings-session', 'settings-auto', 'settings-auto0', 'settings-auto20']) assert.deepEqual(noTmpFilesUnder(path.join(tmpRoot, d)), [], `${d} 下不应残留 .tmp- 文件`)
      assert.deepEqual(readdirSync(path.join(tmpRoot, 'locks-pure')).filter((n) => n.includes('.tmp-')), [])

      // 坏 locks.json → 读回空、仍能加锁（覆盖重建）
      const backups = new Map()
      for (const f of ['locks.json']) { backups.set(f, readFileSync(locksFile, 'utf8')); writeFileSync(locksFile, '{bad-json') }
      assert.deepEqual(readLocks(tmpSettings), {}, '坏 locks.json → readLocks 空')
      const stBad = await call(ctx2, 'office_lock_status', { path: probePath })
      assert.equal(stBad.locked, false, '坏 locks.json 应视为无锁')
      const re = await call(ctx2, 'office_lock', { path: probePath, lockedBy: 'erin', note: 'after-corrupt' })
      assert.equal(re.ok, true, '坏 locks.json 后仍能加锁（原子覆盖重建）')
      assert.equal(lockOf(tmpSettings, probeId).lockedBy, 'erin')
      assert.deepEqual(readLocksFile().locks[probeId].note, 'after-corrupt')
      assert.deepEqual(readdirSync(tmpSettings).filter((n) => n.includes('.tmp-')), [])
      const un2 = await call(ctx2, 'office_unlock', { path: probePath })
      assert.equal(un2.ok, true)
      assert.equal((await call(ctx2, 'office_status', {})).locksCount, 0)
    })

    // ======================= 用例 14：离线可用不回归 =======================
    await check('14 离线可用不回归：docserverUrl 不可达 → office_status.ok===false / docserverHealthy===false，6 个快照/软锁工具全部照常工作；工具 15 个；registered[] 仍带 Step 2 字段（key/generation/savedAt/lastStatus）', async () => {
      const st = await call(ctx2, 'office_status', {})
      assert.equal(st.ok, false, 'DS 不可达 → office_status.ok===false')
      assert.equal(st.docserverHealthy, false)
      assert.equal(st.docserver, 'http://127.0.0.1:1')
      assert.equal(typeof st.locksCount, 'number')
      assert.ok('lastCallback' in st)
      // registered[] 字段（ctx2 从 doc-sessions.json 恢复了 cbdoc 会话）
      assert.ok(Array.isArray(st.registered) && st.registered.length >= 1, 'ctx2 应恢复过 cbdoc 的会话')
      for (const d of st.registered) {
        for (const k of ['name', 'path', 'key', 'generation', 'savedAt', 'lastStatus']) assert.ok(k in d, `registered 项应含 Step 2 字段 ${k}`)
        assert.ok(!('opens' in d))
      }
      assert.equal(ctx2._tools.length, 15)
      assert.deepEqual(ctx2._tools.map((t) => t.name).sort(), ALL_TOOLS)
      // 六个新工具在不可达 DS 的实例上逐个再走一遍
      const offline = path.join(tmpDocs, 'offline.docx'); writeFileSync(offline, 'OFFLINE-V1')
      const s = await call(ctx2, 'office_snapshot', { path: offline, label: 'offline-manual' })
      assert.equal(s.ok, true)
      writeFileSync(offline, 'OFFLINE-V2')
      const l = await call(ctx2, 'office_lock', { path: offline, lockedBy: 'frank', note: 'offline' })
      assert.equal(l.ok, true)
      const ls = await call(ctx2, 'office_lock_status', { path: offline })
      assert.equal(ls.ok, true); assert.equal(ls.locked, true); assert.equal(ls.lock.lockedBy, 'frank')
      const r = await call(ctx2, 'office_restore_snapshot', { path: offline, snapId: s.snapId, lockedBy: 'frank' })
      assert.equal(r.ok, true); assert.equal(readFileSync(offline, 'utf8'), 'OFFLINE-V1'); assert.equal(r.reopened, false)
      await call(ctx2, 'office_unlock', { path: offline, lockedBy: 'frank' })
      const ll = await call(ctx2, 'office_snapshot_list', { path: offline })
      assert.equal(ll.ok, true); assert.ok(ll.total >= 2)
      assert.equal((await call(ctx2, 'office_lock_status', { path: offline })).locked, false)
      // 旧 6 个工具仍注册且 schema 完好（office_open 仍要求 DS 健康：不可达时应报错而不是静默）
      await assert.rejects(() => call(ctx2, 'office_open', { path: offline }), /Document Server 不可达/)
      assert.ok(ctx2._tools.every((t) => typeof t.execute === 'function' && typeof t.description === 'string' && t.parameters && t.parameters.type === 'object'))
    })
  } catch (e) { failure = e }
}

// ---- 清理 ----
for (const c of heldCtxs) { try { if (c) await c._dispose() } catch { /* ignore */ } }
await new Promise((resolve) => fakeSource.close(resolve))
await new Promise((resolve) => fakeDs.close(resolve))
try { rmSync(tmpRoot, { recursive: true, force: true }) } catch { /* Windows 句柄偶发占用 */ }

if (failure) {
  console.error(`\nFAILED dsh-OnlyOffice step3 selftest：${passed} passed before failure`)
  process.exit(1)
}
assert.ok(!existsSync(tmpRoot), '临时目录 tests/.tmp-step3 应已删除')
console.log(`\nOK   dsh-OnlyOffice step3 selftest: ${passed} cases passed`)
