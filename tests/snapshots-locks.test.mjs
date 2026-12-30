// tests/snapshots-locks.test.mjs —— Step 3 动态用例（node:test，单进程；真实 apply() + 真实 HTTP + 假内容源）
//
// 覆盖 §2.4：
//   3.1 快照创建/列表/不可变/显式 order 递增（固定 Date.now 到同一毫秒仍按创建序）
//   3.2 回滚 + 回滚前自动备份（auto:true、label 含「回滚前」、副本=被替换版本）；可再回滚 backup；不存在/非法 snapId 拒绝且不产生 backup、不越界
//   3.3 软锁三件套 + 写拦截：默认 agent、重复加锁被拒含持有人、不匹配不能解、不传无条件解、无锁再解抛错；alice 持锁时 bob/未报被拒、alice 放行、office_snapshot 锁下可用
//   3.4 软锁不拒收保存 + 自动快照：被锁仍写盘且 lastCallback.lockNotice 含 alice；写回前 auto 快照字节=旧文件；解锁后 lockNotice===null；status 4 / stale key 不写盘也不打快照
//   3.5 自动快照上限：maxAutoSnapshots:3 只留最新 3 份 auto（副本文件也删）、手工全留；maxAutoSnapshots:0 回调前不建 auto 但回滚前备份仍建并留
//   3.6 回滚轮换 key：有会话 reopened:true/newKey(32hex≠旧)/generation+1，旧 key 回调 stale 不写、新 key 可写；无会话 reopened:false 无 newKey 且 doc-sessions.json 不新增条目
//   3.7 离线 / 持久化 / 泄露：不可达 docserverUrl 下 office_status.ok===false 但 6 个离线工具可用；快照/锁重启后仍在、持锁者放行回滚；扫描索引/locks/doc-sessions/last-callback/plugin.log 与工具返回值无 secret、token、Bearer、jwtSecret 等；无 .tmp-/.saving-/.restoring- 残留

import { describe, test } from 'node:test'
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import path from 'node:path'
import { signJwt } from '../index.js'
import { startFakeDs } from './helpers/fake-ds.mjs'
import { makeTempRoot, removeTempRoot, startOfficeBridge, postCallback } from './helpers/fake-ctx.mjs'

const SECRET = 'step4-step3-secret-not-real'
const UNREACHABLE = 'http://127.0.0.1:1'
const HEX32 = /^[0-9a-f]{32}$/
const SNAPID_RE = /^\d{17}-\d{3}-[0-9a-f]{6}$/
const docIdOf = (abs) => createHash('sha256').update(abs).digest('hex').slice(0, 16)

async function setup(t, { files = { 'doc.docx': Buffer.from('V1-DOC-CONTENT-STEP4') }, maxAutoSnapshots, docserverUrl = UNREACHABLE, ds } = {}) {
  const root = makeTempRoot('step3')
  const settingsDir = path.join(root, 'settings')
  const docsDir = path.join(root, 'docs')
  mkdirSync(docsDir, { recursive: true })
  const paths = {}
  for (const [name, buf] of Object.entries(files)) {
    const p = path.join(docsDir, name)
    writeFileSync(p, buf)
    paths[name] = p
  }
  const env = { root, settingsDir, docsDir, ds: ds || null, paths, bridges: [], docserverUrl }
  env.start = async (extra = {}) => {
    const b = await startOfficeBridge({
      jwtSecret: SECRET, docserverUrl, settingsDir, workspaceDir: docsDir,
      ...(maxAutoSnapshots !== undefined ? { maxAutoSnapshots } : {}),
      ...extra,
    })
    env.bridges.push(b)
    return b
  }
  env.bridge = await env.start()
  t.after(async () => {
    const errs = []
    for (const b of env.bridges.slice().reverse()) { try { await b.dispose() } catch (e) { errs.push(e) } }
    try { removeTempRoot(root) } catch (e) { errs.push(e) }
    if (errs.length) throw new AggregateError(errs, 'step3 用例清理失败')
  })
  return env
}

const snapDirOf = (env, p) => path.join(env.settingsDir, 'snapshots', docIdOf(p))
const snapBytes = (env, p, snap) => readFileSync(path.join(snapDirOf(env, p), `${snap.snapId}.${snap.ext || 'docx'}`))

/** 递归收集目录下所有文件（跳过插件 dispose 时 stage 的 .cleanup-runner 源码副本）。 */
function walkFiles(dir, out = []) {
  for (const ent of readdirSync(dir, { withFileTypes: true })) {
    if (ent.name === '.cleanup-runner') continue
    const full = path.join(dir, ent.name)
    if (ent.isDirectory()) walkFiles(full, out)
    else out.push(full)
  }
  return out
}

describe('Step 3 — 版本快照、回滚与软锁', () => {
  test('3.1 快照创建/列表/不可变：office_snapshot 返回 ok/snapId(17位时间-3位序号-6hex)/size；副本字节=当时文件；改原文件后副本与列表 size 仍旧；无快照文档 total:0；固定时钟同一毫秒快速建 3 份顺序仍按创建序、order 严格递增', { timeout: 30000 }, async (t) => {
    const V1 = Buffer.from('SNAP-V1-CONTENT-STEP4-0123456789')
    const env = await setup(t, { files: { 'doc.docx': V1 } })
    const p = env.paths['doc.docx']
    const id = docIdOf(p)
    const sdir = snapDirOf(env, p)

    let list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.ok, true)
    assert.equal(list.total, 0, '无快照文档应返回 total:0 而不是错误')
    assert.deepEqual(list.snapshots, [])

    const first = await env.bridge.callTool('office_snapshot', { path: p, label: 'first' })
    assert.equal(first.ok, true)
    assert.match(first.snapId, SNAPID_RE, 'snapId 应形如 <17位时间>-<3位order>-<6hex>')
    assert.equal(first.label, 'first')
    assert.equal(first.size, V1.length)
    assert.equal(first.auto, false)
    assert.equal(typeof first.createTime, 'number')
    assert.deepEqual(readFileSync(path.join(sdir, `${first.snapId}.docx`)), V1, '副本字节应等于当时原文件')

    // 固定 Date.now 到同一毫秒，连续快速建 3 份（验证排序靠显式 order，不靠时间戳/随机串字典序）
    const realNow = Date.now
    const fixed = realNow()
    let rapid = []
    try {
      Date.now = () => fixed
      for (const label of ['rapid-a', 'rapid-b', 'rapid-c']) {
        rapid.push(await env.bridge.callTool('office_snapshot', { path: p, label }))
      }
    } finally {
      Date.now = realNow
    }
    for (const r of rapid) {
      assert.equal(r.ok, true)
      assert.match(r.snapId, SNAPID_RE)
      assert.equal(r.createTime, fixed, '固定时钟下新快照的 createTime 应为同一毫秒')
    }
    list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.total, 4)
    assert.deepEqual(list.snapshots.map((s) => s.label), ['first', 'rapid-a', 'rapid-b', 'rapid-c'], '列表应按创建顺序（最旧→最新）')
    assert.deepEqual(list.snapshots.map((s) => s.order), [1, 2, 3, 4], 'order 应显式自增 1..4')
    for (let i = 1; i < list.snapshots.length; i += 1) assert.ok(list.snapshots[i].order > list.snapshots[i - 1].order)
    for (const s of list.snapshots) {
      assert.equal(s.auto, false)
      assert.equal(s.size, V1.length)
      assert.deepEqual(readFileSync(path.join(sdir, `${s.snapId}.docx`)), V1)
    }

    // 不可变：改原文件后，旧副本与列表 size 都不变
    const V2 = Buffer.from('SNAP-V2-MODIFIED-ORIGINAL-CONTENT-LONGER-THAN-V1')
    writeFileSync(p, V2)
    const after = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(after.total, 4)
    for (const s of after.snapshots) {
      assert.equal(s.size, V1.length, '修改原文件后列表里的旧快照 size 应仍是 V1 大小')
      assert.deepEqual(readFileSync(path.join(sdir, `${s.snapId}.docx`)), V1, '已建快照副本字节应仍是 V1')
    }
    // 索引里只有白名单字段、version:1
    const idx = JSON.parse(readFileSync(path.join(sdir, 'index.json'), 'utf8'))
    assert.equal(idx.version, 1)
    assert.equal(idx.docId, id)
    for (const it of idx.items) assert.deepEqual(Object.keys(it).sort(), ['auto', 'createTime', 'ext', 'label', 'order', 'size', 'snapId'])
  })

  test('3.2 回滚 + 自动备份：V1 快照 → 原文件改 V2 → restore 后原文件=V1、backupSnapId 新快照 auto:true/label 含「回滚前」/副本=V2；再回滚到 backup 拿回 V2；不存在与非法 snapId 抛错且不产生 backup、不改原文件、不碰目录外诱饵', { timeout: 30000 }, async (t) => {
    const V1 = Buffer.from('RESTORE-V1-CONTENT-STEP4')
    const V2 = Buffer.from('RESTORE-V2-CONTENT-CHANGED-STEP4-LONGER')
    const env = await setup(t, { files: { 'doc.docx': V1 } })
    const p = env.paths['doc.docx']
    const sdir = snapDirOf(env, p)

    const s1 = await env.bridge.callTool('office_snapshot', { path: p, label: 'V1' })
    writeFileSync(p, V2)
    const r = await env.bridge.callTool('office_restore_snapshot', { path: p, snapId: s1.snapId })
    assert.equal(r.ok, true)
    assert.equal(r.restoredSnapId, s1.snapId)
    assert.equal(r.restoredLabel, 'V1')
    assert.match(r.backupSnapId, SNAPID_RE)
    assert.notEqual(r.backupSnapId, s1.snapId, 'backupSnapId 应是新快照')
    assert.equal(r.reopened, false, '无编辑会话时 reopened:false')
    assert.equal(Object.prototype.hasOwnProperty.call(r, 'newKey'), false, '无会话时不应返回 newKey')
    assert.deepEqual(readFileSync(p), V1, '回滚后原文件字节应=V1')
    assert.deepEqual(readFileSync(path.join(sdir, `${r.backupSnapId}.docx`)), V2, '回滚前自动备份副本应=被替换的 V2')

    let list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.total, 2)
    const backup = list.snapshots.find((s) => s.snapId === r.backupSnapId)
    assert.ok(backup, '列表应含 backupSnapId')
    assert.equal(backup.auto, true, '回滚前备份应是 auto:true')
    assert.ok(backup.label.includes('回滚前'), `backup label 应含「回滚前」，实际：${backup.label}`)
    assert.equal(backup.size, V2.length)
    assert.deepEqual(snapBytes(env, p, s1), V1, '被恢复的快照本身不应被修改')

    // 可再回滚到 backup 拿回 V2；又产生一份新的 backup（内容=V1）
    const r2 = await env.bridge.callTool('office_restore_snapshot', { path: p, snapId: r.backupSnapId })
    assert.equal(r2.ok, true)
    assert.equal(r2.restoredSnapId, r.backupSnapId)
    assert.notEqual(r2.backupSnapId, r.backupSnapId, '再次回滚应产生新的备份快照')
    assert.notEqual(r2.backupSnapId, r2.restoredSnapId)
    assert.deepEqual(readFileSync(p), V2, '回滚到 backup 应拿回 V2')
    assert.deepEqual(readFileSync(path.join(sdir, `${r2.backupSnapId}.docx`)), V1, '第二次回滚的备份副本应=被替换的 V1')
    list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.total, 3)

    // 不存在 / 非法 snapId：拒绝、不产生 backup、不改原文件、不越界
    const decoy = path.join(env.root, 'decoy.txt')
    writeFileSync(decoy, 'DECOY-DO-NOT-TOUCH')
    const beforeBytes = readFileSync(p)
    await assert.rejects(() => env.bridge.callTool('office_restore_snapshot', { path: p, snapId: 'does-not-exist-000' }), /快照不存在/)
    for (const bad of ['../evil', '..\\evil', 'a/b', '..']) {
      await assert.rejects(() => env.bridge.callTool('office_restore_snapshot', { path: p, snapId: bad }), /非法 snapId/, `snapId=${JSON.stringify(bad)} 应被拒`)
    }
    await assert.rejects(() => env.bridge.callTool('office_restore_snapshot', { path: p, snapId: '' }), /snapId 不能为空/)
    assert.deepEqual(readFileSync(p), beforeBytes, '被拒的回滚不得改原文件')
    assert.equal(readFileSync(decoy, 'utf8'), 'DECOY-DO-NOT-TOUCH', '目录外诱饵文件不得被读/改')
    const after = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(after.total, 3, '被拒的回滚不得产生 backup 快照')
    assert.equal(existsSync(path.join(env.root, 'evil.docx')), false)
    assert.equal(existsSync(path.join(env.settingsDir, 'snapshots', 'evil')), false)
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.restoring-') || n.includes('.saving-')), [], '不应残留临时文件')
  })

  test('3.3 软锁工具与写拦截：默认 agent、重复加锁被拒含持有人、不匹配不能解、不传无条件解、无锁再解抛错；alice 持锁时 bob/未报调 restore 被拒且无 backup；报 alice 放行；锁下 office_snapshot 仍可用', { timeout: 30000 }, async (t) => {
    const V1 = Buffer.from('LOCK-V1-CONTENT-STEP4')
    const V2 = Buffer.from('LOCK-V2-CONTENT-STEP4-EDITED')
    const env = await setup(t, { files: { 'doc.docx': V1 } })
    const p = env.paths['doc.docx']
    const sdir = snapDirOf(env, p)

    // 默认 lockedBy=agent；lock / lock_status 一致
    let r = await env.bridge.callTool('office_lock', { path: p })
    assert.equal(r.ok, true)
    assert.equal(r.path, p)
    assert.equal(r.lock.lockedBy, 'agent')
    assert.equal(r.lock.note, '')
    assert.equal(typeof r.lock.lockedAt, 'number')
    let st = await env.bridge.callTool('office_lock_status', { path: p })
    assert.equal(st.ok, true)
    assert.equal(st.locked, true)
    assert.deepEqual(st.lock, r.lock)

    // 重复加锁被拒，错误包含当前持有人
    await assert.rejects(() => env.bridge.callTool('office_lock', { path: p, lockedBy: 'bob' }), (e) => e.message.includes('agent') && e.message.includes('软锁'), '重复加锁错误应含当前持有人与「软锁」')
    assert.equal((await env.bridge.callTool('office_lock_status', { path: p })).lock.lockedBy, 'agent', '被拒的加锁不得覆盖原锁')

    // 不匹配的 lockedBy 不能解锁；不传 lockedBy 无条件解锁；无锁再解抛错
    await assert.rejects(() => env.bridge.callTool('office_unlock', { path: p, lockedBy: 'other' }), /agent|不是持有者/)
    assert.equal((await env.bridge.callTool('office_lock_status', { path: p })).locked, true, '解锁失败后锁应仍在')
    r = await env.bridge.callTool('office_unlock', { path: p })
    assert.equal(r.ok, true)
    assert.deepEqual(await env.bridge.callTool('office_lock_status', { path: p }), { ok: true, path: p, locked: false, lock: null })
    await assert.rejects(() => env.bridge.callTool('office_unlock', { path: p }), /没有软锁/)

    // alice 持锁：bob / 未报持有者 → 拦截；原文件不变、无新 backup；office_snapshot 锁下仍可用
    const sV1 = await env.bridge.callTool('office_snapshot', { path: p, label: 'V1' })
    writeFileSync(p, V2)
    await env.bridge.callTool('office_lock', { path: p, lockedBy: 'alice', note: '审核中' })
    const totalBefore = (await env.bridge.callTool('office_snapshot_list', { path: p })).total
    await assert.rejects(() => env.bridge.callTool('office_restore_snapshot', { path: p, snapId: sV1.snapId, lockedBy: 'bob' }), (e) => e.message.includes('alice') && e.message.includes('审核中'), '被锁拦截的错误应含持有人与 note')
    await assert.rejects(() => env.bridge.callTool('office_restore_snapshot', { path: p, snapId: sV1.snapId }), /alice/, '未报 lockedBy 也应被拦截')
    assert.deepEqual(readFileSync(p), V2, '被拦截后原文件不得变')
    assert.equal((await env.bridge.callTool('office_snapshot_list', { path: p })).total, totalBefore, '被拦截不得产生 backup 快照')

    const underLock = await env.bridge.callTool('office_snapshot', { path: p, label: 'under-lock' })
    assert.equal(underLock.ok, true, 'office_snapshot 只读原文件，锁下仍可用')
    assert.deepEqual(snapBytes(env, p, underLock), V2, '锁下快照副本应为当前 V2')
    assert.equal((await env.bridge.callTool('office_lock_status', { path: p })).lock.lockedBy, 'alice', '快照不应动锁')

    // 报 alice 放行：回滚 + 备份 V2；回滚不自动解锁
    const okRestore = await env.bridge.callTool('office_restore_snapshot', { path: p, snapId: sV1.snapId, lockedBy: 'alice' })
    assert.equal(okRestore.ok, true)
    assert.equal(okRestore.restoredSnapId, sV1.snapId)
    assert.deepEqual(readFileSync(p), V1, '持有者放行后应回到 V1')
    assert.deepEqual(readFileSync(path.join(sdir, `${okRestore.backupSnapId}.docx`)), V2, '放行回滚的备份应是 V2')
    assert.equal((await env.bridge.callTool('office_lock_status', { path: p })).lock.lockedBy, 'alice', '回滚成功后锁仍归 alice')

    r = await env.bridge.callTool('office_unlock', { path: p, lockedBy: 'alice' })
    assert.equal(r.ok, true)
    assert.equal((await env.bridge.callTool('office_lock_status', { path: p })).locked, false)
    const freeRestore = await env.bridge.callTool('office_restore_snapshot', { path: p, snapId: okRestore.backupSnapId })
    assert.equal(freeRestore.ok, true, '解锁后无 lockedBy 的回滚应放行')
    assert.deepEqual(readFileSync(p), V2)
  })

  test('3.4 软锁不拒收保存 + 写回前自动快照：alice 持锁时合法 status 2 回调写盘成功、saved:true、lockNotice 含 alice/审核中、auto 快照字节=写回前旧文件；解锁后再保存 lockNotice===null 且 auto 快照 +1；status 4 / stale key 不写盘也不打快照', { timeout: 30000 }, async (t) => {
    const ds = await startFakeDs()
    t.after(() => ds.stop())
    const CB_V1 = Buffer.from('CALLBACK-OLD-CONTENT-STEP4-0001')
    const env = await setup(t, { ds, docserverUrl: ds.url, files: { 'cb.docx': CB_V1 } })
    const p = env.paths['cb.docx']
    const id = docIdOf(p)
    const sdir = snapDirOf(env, p)
    const tokens = []
    const sign = (payload) => { const tk = signJwt(SECRET, payload); tokens.push(tk); return tk }

    // /open 建立会话并拿 key（与浏览器首次渲染沿用同一 key）
    const opened = await env.bridge.request('GET', `/open?path=${encodeURIComponent(p)}`)
    assert.equal(opened.status, 200)
    assert.match(opened.json.key, HEX32)
    assert.equal(opened.json.id, id)
    const key = opened.json.key

    await env.bridge.callTool('office_lock', { path: p, lockedBy: 'alice', note: '审核中' })
    const saved1 = Buffer.from('SAVED-BY-CALLBACK-V1-STEP4-ALICE-LOCKED')
    const u1 = ds.publish(saved1)
    let r = await postCallback(env.bridge.port, id, { token: sign({ key, status: 2, url: u1 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 }, '软锁不得拒收用户保存')
    assert.deepEqual(readFileSync(p), saved1, '被锁文档的保存仍应写盘')
    let st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.key, key)
    assert.equal(typeof st.lastCallback.lockNotice, 'string')
    assert.ok(st.lastCallback.lockNotice.includes('alice') && st.lastCallback.lockNotice.includes('审核中'), `lockNotice 应含持有人与 note：${st.lastCallback.lockNotice}`)

    let list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.total, 1, '写回前应自动打一份快照')
    assert.equal(list.snapshots[0].auto, true, '保存前自动快照应 auto:true')
    assert.ok(list.snapshots[0].label.includes('保存回调前自动备份'))
    assert.equal(list.snapshots[0].size, CB_V1.length)
    assert.deepEqual(snapBytes(env, p, list.snapshots[0]), CB_V1, '自动快照字节应=写回前的旧文件')

    // 解锁后再次保存（status 6，同 key）：lockNotice === null，自动快照 +1 且内容=上一次写回的内容
    await env.bridge.callTool('office_unlock', { path: p })
    const saved2 = Buffer.from('SAVED-BY-CALLBACK-V2-STEP4-LONGER')
    const u2 = ds.publish(saved2)
    r = await postCallback(env.bridge.port, id, { token: sign({ key, status: 6, url: u2 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(p), saved2)
    st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(Object.prototype.hasOwnProperty.call(st.lastCallback, 'lockNotice'), true, 'lockNotice 字段应始终存在')
    assert.equal(st.lastCallback.lockNotice, null, '无锁时 lockNotice 应为 null')
    list = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.equal(list.total, 2, '第二次保存应再 +1 自动快照')
    assert.equal(list.snapshots[1].auto, true)
    assert.deepEqual(snapBytes(env, p, list.snapshots[1]), saved1, '第二份自动快照字节应=第二次写回前的内容')

    // status 4：不写盘、不产生自动快照
    const snapsBefore = list.total
    r = await postCallback(env.bridge.port, id, { token: sign({ key, status: 4 }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(p), saved2)
    assert.equal((await env.bridge.callTool('office_snapshot_list', { path: p })).total, snapsBefore, 'status 4 不应产生自动快照')
    st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.saved, false)
    assert.equal(st.lastCallback.status, 4)
    assert.equal(st.lastCallback.lockNotice, null)

    // stale key：不写盘、不产生自动快照、不下载
    const wrongKey = key === 'f'.repeat(32) ? '0'.repeat(32) : 'f'.repeat(32)
    const staleUrl = ds.publish(Buffer.from('STALE-KEY-MUST-NOT-BE-DOWNLOADED'))
    r = await postCallback(env.bridge.port, id, { token: sign({ key: wrongKey, status: 2, url: staleUrl }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(p), saved2, 'stale key 不得写盘')
    assert.equal((await env.bridge.callTool('office_snapshot_list', { path: p })).total, snapsBefore, 'stale key 不应产生自动快照')
    assert.equal(ds.requests.filter((x) => x.method === 'GET' && x.path === new URL(staleUrl).pathname).length, 0, 'stale key 不应下载')
    st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.error, 'stale key')
    assert.equal(st.lastCallback.saved, false)

    // 没有任何保存/恢复临时文件残留
    assert.deepEqual(readdirSync(env.docsDir).filter((n) => n.includes('.saving-') || n.includes('.restoring-')), [])
  })

  test('3.5 自动快照上限：maxAutoSnapshots:3 下 5 次保存 + 2 份手工 → 只留最新 3 份 auto（淘汰者副本文件也没了）、手工全在；maxAutoSnapshots:0 → 回调前不建 auto，但回滚前备份仍建并保留', { timeout: 30000 }, async (t) => {
    const ds = await startFakeDs()
    t.after(() => ds.stop())

    // ---- (a) maxAutoSnapshots: 3 ----
    {
      const env = await setup(t, { ds, docserverUrl: ds.url, maxAutoSnapshots: 3, files: { 'auto.docx': Buffer.from('AUTO-V0-INITIAL') } })
      const p = env.paths['auto.docx']
      const id = docIdOf(p)
      const sdir = snapDirOf(env, p)
      const opened = await env.bridge.request('GET', `/open?path=${encodeURIComponent(p)}`)
      assert.equal(opened.status, 200)
      const key = opened.json.key
      assert.match(key, HEX32)

      let current = 'AUTO-V0-INITIAL'
      const save = async (n, status = 2) => {
        const url = ds.publish(`AUTO-BODY-${n}`)
        const r = await postCallback(env.bridge.port, id, { token: signJwt(SECRET, { key, status, url }) })
        assert.equal(r.status, 200)
        assert.deepEqual(r.json, { error: 0 })
        current = `AUTO-BODY-${n}`
        assert.equal(readFileSync(p, 'utf8'), current, `第 ${n} 次保存后文件应为 ${current}`)
      }

      const manual1 = await env.bridge.callTool('office_snapshot', { path: p, label: 'MANUAL-1' })
      assert.equal(manual1.ok, true)
      await save(1)
      await save(2)
      const manual2 = await env.bridge.callTool('office_snapshot', { path: p, label: 'MANUAL-2' })
      assert.equal(manual2.ok, true)
      await save(3)
      await save(4)
      await save(5)

      const list = await env.bridge.callTool('office_snapshot_list', { path: p })
      const autos = list.snapshots.filter((s) => s.auto === true)
      const manuals = list.snapshots.filter((s) => s.auto === false)
      assert.equal(list.total, 5, '2 份手工 + 3 份 auto = 5')
      assert.equal(autos.length, 3, 'auto 只留最新 3 份')
      assert.equal(manuals.length, 2, '手工快照全部保留')
      assert.deepEqual(manuals.map((m) => m.label), ['MANUAL-1', 'MANUAL-2'])
      // 每次保存前的旧内容依次是：AUTO-V0-INITIAL, AUTO-BODY-1, AUTO-BODY-2, AUTO-BODY-3, AUTO-BODY-4
      // 只留最新 3 份 auto → 对应保存 3/4/5 之前的内容：AUTO-BODY-2, AUTO-BODY-3, AUTO-BODY-4
      assert.deepEqual(autos.map((a) => snapBytes(env, p, a).toString('utf8')), ['AUTO-BODY-2', 'AUTO-BODY-3', 'AUTO-BODY-4'], '保留的应是最新 3 份自动快照（按 order）')
      assert.equal(snapBytes(env, p, manual1).toString('utf8'), 'AUTO-V0-INITIAL', '手工快照 1 仍是 V0 内容')
      assert.equal(snapBytes(env, p, manual2).toString('utf8'), 'AUTO-BODY-2', '手工快照 2 仍是创建时内容')
      // 被淘汰的副本文件不在了：目录里只有 index.json + 5 个快照文件
      const files = readdirSync(sdir).filter((n) => n !== 'index.json')
      assert.equal(files.length, 5, '被淘汰者的副本文件应已删除（目录里只剩 5 个快照副本）')
      for (const s of list.snapshots) assert.ok(files.includes(`${s.snapId}.${s.ext || 'docx'}`), `列表里的 ${s.snapId} 应有副本文件`)
      const idx = JSON.parse(readFileSync(path.join(sdir, 'index.json'), 'utf8'))
      assert.equal(idx.items.length, 5, '索引里也不再有被淘汰者')
    }

    // ---- (b) maxAutoSnapshots: 0 ----
    {
      const env = await setup(t, { ds, docserverUrl: ds.url, maxAutoSnapshots: 0, files: { 'zero.docx': Buffer.from('ZERO-V0-INITIAL') } })
      const p = env.paths['zero.docx']
      const id = docIdOf(p)
      const sdir = snapDirOf(env, p)
      const opened = await env.bridge.request('GET', `/open?path=${encodeURIComponent(p)}`)
      assert.equal(opened.status, 200)
      const key = opened.json.key
      assert.match(key, HEX32)

      const url = ds.publish('ZERO-SAVED-1')
      let r = await postCallback(env.bridge.port, id, { token: signJwt(SECRET, { key, status: 2, url }) })
      assert.equal(r.status, 200)
      assert.deepEqual(r.json, { error: 0 })
      assert.equal(readFileSync(p, 'utf8'), 'ZERO-SAVED-1')
      assert.equal((await env.bridge.callTool('office_snapshot_list', { path: p })).total, 0, 'maxAutoSnapshots:0 时保存回调前不应建自动快照')

      const manual = await env.bridge.callTool('office_snapshot', { path: p, label: 'ZERO-MANUAL' })
      assert.equal(manual.ok, true)
      writeFileSync(p, 'ZERO-EXTERNAL-EDIT')
      const restored = await env.bridge.callTool('office_restore_snapshot', { path: p, snapId: manual.snapId })
      assert.equal(restored.ok, true)
      assert.equal(readFileSync(p, 'utf8'), 'ZERO-SAVED-1')
      const list = await env.bridge.callTool('office_snapshot_list', { path: p })
      const autos = list.snapshots.filter((s) => s.auto === true)
      assert.equal(list.total, 2, '0 语义下回滚前备份仍创建并保留（手工 1 + 备份 1）')
      assert.equal(autos.length, 1)
      assert.ok(autos[0].label.includes('回滚前'))
      assert.equal(snapBytes(env, p, autos[0]).toString('utf8'), 'ZERO-EXTERNAL-EDIT', '回滚前备份应=被替换的内容')
    }
  })

  test('3.6 回滚轮换 key：有会话 → reopened:true、newKey 32hex≠旧 key、generation+1、office_status 同步；旧 key 回调 stale 不写不下载、新 key 写盘；无会话文档 reopened:false、无 newKey、doc-sessions.json 不新增条目', { timeout: 30000 }, async (t) => {
    const ds = await startFakeDs()
    t.after(() => ds.stop())
    const env = await setup(t, {
      ds, docserverUrl: ds.url,
      files: { 'session.docx': Buffer.from('SESSION-V1-CONTENT-STEP4'), 'nosess.docx': Buffer.from('NOSESS-V1-CONTENT-STEP4') },
    })
    const pSess = env.paths['session.docx']
    const pNo = env.paths['nosess.docx']
    const idSess = docIdOf(pSess)
    const idNo = docIdOf(pNo)

    // 有会话文档：/open → K1 (generation 1)；快照 V1；改 V2；回滚
    const opened = await env.bridge.request('GET', `/open?path=${encodeURIComponent(pSess)}`)
    assert.equal(opened.status, 200)
    assert.equal(opened.json.id, idSess)
    const K1 = opened.json.key
    assert.match(K1, HEX32)
    const sV1 = await env.bridge.callTool('office_snapshot', { path: pSess, label: 'SESS-V1' })
    writeFileSync(pSess, 'SESSION-V2-EDITED')
    const r = await env.bridge.callTool('office_restore_snapshot', { path: pSess, snapId: sV1.snapId })
    assert.equal(r.ok, true)
    assert.equal(r.reopened, true, '有编辑会话时回滚应 reopened:true')
    assert.match(r.newKey, HEX32, 'newKey 应为 32 位小写 hex')
    assert.notEqual(r.newKey, K1, '回滚应轮换出新 key')
    assert.equal(r.generation, 2, 'generation 应 +1')
    assert.equal(readFileSync(pSess, 'utf8'), 'SESSION-V1-CONTENT-STEP4', '回滚应恢复 V1 内容')
    assert.equal(snapBytes(env, pSess, { snapId: r.backupSnapId }).toString('utf8'), 'SESSION-V2-EDITED', '回滚前备份应是编辑后的 V2')

    let st = await env.bridge.callTool('office_status', {})
    let reg = st.registered.find((d) => d.path === pSess)
    assert.ok(reg, 'office_status.registered 应含该文档')
    assert.equal(reg.key, r.newKey, 'office_status 应同步轮换后的 newKey')
    assert.equal(reg.generation, 2)

    // 旧 key K1：合法签名 status 2 → 200 {error:0} 但 stale key，不写盘不下载
    const oldUrl = ds.publish(Buffer.from('OLD-KEY-MUST-NOT-WRITE-STEP4'))
    let cb = await postCallback(env.bridge.port, idSess, { token: signJwt(SECRET, { key: K1, status: 2, url: oldUrl }) })
    assert.equal(cb.status, 200)
    assert.deepEqual(cb.json, { error: 0 })
    assert.equal(readFileSync(pSess, 'utf8'), 'SESSION-V1-CONTENT-STEP4', '旧 key 回调不得写盘')
    st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.error, 'stale key')
    assert.equal(st.lastCallback.saved, false)
    assert.equal(st.lastCallback.key, K1)
    assert.equal(ds.requests.filter((x) => x.method === 'GET' && x.path === new URL(oldUrl).pathname).length, 0, '旧 key 不应触发下载')

    // 新 key：合法签名 status 2 → 写盘成功
    const newBytes = Buffer.from('NEW-KEY-SAVED-CONTENT-STEP4')
    const newUrl = ds.publish(newBytes)
    cb = await postCallback(env.bridge.port, idSess, { token: signJwt(SECRET, { key: r.newKey, status: 2, url: newUrl }) })
    assert.equal(cb.status, 200)
    assert.deepEqual(cb.json, { error: 0 })
    assert.deepEqual(readFileSync(pSess), newBytes, '新 key 回调应写盘成功')
    st = await env.bridge.callTool('office_status', {})
    assert.equal(st.lastCallback.saved, true)
    assert.equal(st.lastCallback.error, null)
    assert.equal(st.lastCallback.key, r.newKey)
    reg = st.registered.find((d) => d.path === pSess)
    assert.equal(reg.key, r.newKey)

    // 无会话文档：/open 从未调用 → docs 里没有它；快照 V1 → 改 V2 → 回滚
    const sN = await env.bridge.callTool('office_snapshot', { path: pNo, label: 'NO-SESS-V1' })
    writeFileSync(pNo, 'NOSESS-V2-EDITED')
    const rn = await env.bridge.callTool('office_restore_snapshot', { path: pNo, snapId: sN.snapId })
    assert.equal(rn.ok, true)
    assert.equal(rn.reopened, false, '无编辑会话时回滚应 reopened:false')
    assert.equal(Object.prototype.hasOwnProperty.call(rn, 'newKey'), false, '无会话时不应返回 newKey')
    assert.equal(readFileSync(pNo, 'utf8'), 'NOSESS-V1-CONTENT-STEP4')
    const sess = JSON.parse(readFileSync(path.join(env.settingsDir, 'doc-sessions.json'), 'utf8'))
    assert.equal(idNo in sess.docs, false, '无会话文档回滚不应在 doc-sessions.json 凭空新增条目')
    assert.equal(idSess in sess.docs, true)
    assert.equal(sess.docs[idSess].key, r.newKey, '轮换后的新 key 应持久化到 doc-sessions.json')
    assert.equal(sess.docs[idSess].generation, 2)
  })

  test('3.7 离线/持久化/泄露：不可达 docserverUrl 下 office_status.ok===false 但 6 个离线工具照常工作；快照/锁重启后仍在且持锁者放行回滚；索引/locks/doc-sessions/last-callback/plugin.log 与工具返回值不含 secret/token/Bearer/jwtSecret；无临时文件残留', { timeout: 30000 }, async (t) => {
    const ds = await startFakeDs()
    t.after(() => ds.stop())
    const V_BASE = Buffer.from('PERSIST-BASE-CONTENT-STEP4')
    const env = await setup(t, { ds, docserverUrl: UNREACHABLE, files: { 'persist.docx': V_BASE } })
    const p = env.paths['persist.docx']
    const id = docIdOf(p)
    const sdir = snapDirOf(env, p)
    const tokens = []
    const sign = (payload) => { const tk = signJwt(SECRET, payload); tokens.push(tk); return tk }

    // 离线：office_status.ok===false，但 /open（真实 HTTP 路由，不依赖 DS）与 6 个离线工具都能用
    let st = await env.bridge.callTool('office_status', {})
    assert.equal(st.ok, false, 'DS 不可达时 office_status.ok 应为 false')
    assert.equal(st.docserverHealthy, false)
    assert.equal(st.docserver, UNREACHABLE)
    assert.equal(st.locksCount, 0)
    assert.equal(env.bridge.tools.length, 15)
    assert.deepEqual(env.bridge.tools.map((x) => x.name).sort(), ['office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status', 'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot', 'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc', 'office_status', 'office_unlock'])

    const opened = await env.bridge.request('GET', `/open?path=${encodeURIComponent(p)}`)
    assert.equal(opened.status, 200)
    assert.match(opened.json.key, HEX32)
    const K = opened.json.key

    // 一条合法保存回调（离线下载地址来自本地 fake 内容源）→ 生成 lastCallback 与一份 auto 快照
    const baseline = Buffer.from('LEAK-BASELINE-SAVED-STEP4')
    const url = ds.publish(baseline)
    let r = await postCallback(env.bridge.port, id, { token: sign({ key: K, status: 6, url }) })
    assert.equal(r.status, 200)
    assert.deepEqual(r.json, { error: 0 })
    assert.deepEqual(readFileSync(p), baseline)

    // 手工快照 + carol 加锁
    const snap = await env.bridge.callTool('office_snapshot', { path: p, label: 'PERSIST-CHECK' })
    assert.equal(snap.ok, true)
    const lock = await env.bridge.callTool('office_lock', { path: p, lockedBy: 'carol', note: 'pre-restart' })
    assert.equal(lock.ok, true)
    const lockedAt = lock.lock.lockedAt
    assert.equal(typeof lockedAt, 'number')
    const before = await env.bridge.callTool('office_snapshot_list', { path: p })
    assert.ok(before.total >= 2, '应至少有回调前 auto 快照 + 手工快照')
    const beforeIds = before.snapshots.map((s) => s.snapId)
    assert.equal((await env.bridge.callTool('office_status', {})).locksCount, 1)

    // dispose → 同 settingsDir / workspaceDir 新实例（仍指向不可达 DS）
    await env.bridge.dispose()
    const b2 = await env.start()
    st = await b2.callTool('office_status', {})
    assert.equal(st.ok, false)
    assert.equal(st.docserverHealthy, false)
    assert.equal(st.locksCount, 1)

    // 重启后：快照仍列得出、锁仍是 carol 同一 lockedAt
    const list2 = await b2.callTool('office_snapshot_list', { path: p })
    assert.equal(list2.total, before.total)
    for (const sid of beforeIds) assert.ok(list2.snapshots.some((s) => s.snapId === sid), `重启后快照 ${sid} 应仍在`)
    let ls = await b2.callTool('office_lock_status', { path: p })
    assert.equal(ls.ok, true)
    assert.equal(ls.locked, true)
    assert.equal(ls.lock.lockedBy, 'carol')
    assert.equal(ls.lock.note, 'pre-restart')
    assert.equal(ls.lock.lockedAt, lockedAt)

    // 持锁保护重启后仍生效：未报/错报被拒、carol 放行；原文件回到 baseline，备份=被替换的修改版
    writeFileSync(p, 'LEAK-MODIFIED-CONTENT')
    await assert.rejects(() => b2.callTool('office_restore_snapshot', { path: p, snapId: snap.snapId }), /carol/)
    await assert.rejects(() => b2.callTool('office_restore_snapshot', { path: p, snapId: snap.snapId, lockedBy: 'dave' }), /carol/)
    assert.equal(readFileSync(p, 'utf8'), 'LEAK-MODIFIED-CONTENT')
    const rr = await b2.callTool('office_restore_snapshot', { path: p, snapId: snap.snapId, lockedBy: 'carol' })
    assert.equal(rr.ok, true)
    assert.equal(rr.reopened, true, '会话在重启后恢复 → 有会话应 reopened:true')
    assert.match(rr.newKey, HEX32)
    // 手工快照 snap 是在第一次保存（baseline）之后创建的，所以回滚后应回到 baseline（不是更早的 V_BASE）
    assert.deepEqual(readFileSync(p), baseline, '回滚后文件应回到创建快照时的内容（baseline）')
    assert.equal(snapBytes(env, p, { snapId: rr.backupSnapId }).toString('utf8'), 'LEAK-MODIFIED-CONTENT', '回滚前备份应=被替换的修改版')

    // ---- 泄露扫描（在 carol 锁仍存在时扫描） ----
    const scanFiles = walkFiles(env.settingsDir).filter((f) => f.endsWith('.json') || path.basename(f) === 'plugin.log')
    const relNames = scanFiles.map((f) => path.relative(env.settingsDir, f))
    for (const required of ['locks.json', 'doc-sessions.json', 'last-callback.json', 'plugin.log', path.join(id, 'index.json').replace(/\\/g, path.sep)]) {
      // index.json 位于 snapshots/<id>/index.json
      if (required.endsWith('index.json')) assert.ok(relNames.some((n) => n.endsWith(`${id}${path.sep}index.json`)), `扫描应包含 snapshots/${id}/index.json（实际：${relNames.join(', ')}）`)
      else assert.ok(relNames.includes(required), `扫描应包含 ${required}（实际：${relNames.join(', ')}）`)
    }
    const sigSegments = tokens.map((t) => t.split('.')[2])
    assert.equal(sigSegments.length, 1)
    for (const f of scanFiles) {
      const text = readFileSync(f, 'utf8')
      const label = path.relative(env.settingsDir, f)
      assert.ok(!text.includes(SECRET), `${label} 不得含测试 secret`)
      assert.ok(!text.includes('eyJ'), `${label} 不得含 JWT/token 原文`)
      assert.ok(!text.includes('Bearer '), `${label} 不得含 Bearer`)
      assert.ok(!text.includes(tokens[0]), `${label} 不得含原始 token`)
      for (const sg of sigSegments) assert.ok(!text.includes(sg), `${label} 不得含 token 签名段`)
    }
    for (const f of scanFiles) {
      const base = path.basename(f)
      if (!(base === 'locks.json' || base === 'doc-sessions.json' || base === 'last-callback.json' || base === 'index.json')) continue
      const text = readFileSync(f, 'utf8')
      const label = path.relative(env.settingsDir, f)
      for (const word of ['"token"', 'authorization', 'jwtSecret']) assert.ok(!text.includes(word), `${label} 不得含 ${word}`)
    }
    // 白名单结构
    const lj = JSON.parse(readFileSync(path.join(env.settingsDir, 'locks.json'), 'utf8'))
    assert.equal(lj.version, 1)
    assert.equal(lj.locks[id].lockedBy, 'carol')
    assert.deepEqual(Object.keys(lj.locks[id]).sort(), ['lockedAt', 'lockedBy', 'note'])
    assert.equal(typeof lj.locks[id].lockedAt, 'number')
    const idx = JSON.parse(readFileSync(path.join(sdir, 'index.json'), 'utf8'))
    assert.equal(idx.version, 1)
    assert.equal(idx.docId, id)
    for (const it of idx.items) assert.deepEqual(Object.keys(it).sort(), ['auto', 'createTime', 'ext', 'label', 'order', 'size', 'snapId'])
    const lc = JSON.parse(readFileSync(path.join(env.settingsDir, 'last-callback.json'), 'utf8'))
    assert.equal(lc.saved, true)
    assert.equal(lc.key, K)
    assert.equal(lc.error, null)

    // 工具返回值也不泄露
    const outs = [
      await b2.callTool('office_status', {}),
      await b2.callTool('office_snapshot_list', { path: p }),
      await b2.callTool('office_lock_status', { path: p }),
    ]
    for (const out of outs) {
      const s = JSON.stringify(out)
      assert.ok(!s.includes(SECRET), '工具返回值不得含 secret')
      assert.ok(!s.includes('eyJ'), '工具返回值不得含 JWT/token 原文')
      assert.ok(!s.includes('Bearer '), '工具返回值不得含 Bearer')
      assert.ok(!s.includes(tokens[0]), '工具返回值不得含原始 token')
      for (const sg of sigSegments) assert.ok(!s.includes(sg), '工具返回值不得含 token 签名段')
    }

    // 无 .tmp- / .saving- / .restoring- 残留
    const names = []
    const collectNames = (dir) => {
      for (const ent of readdirSync(dir, { withFileTypes: true })) {
        if (ent.name === '.cleanup-runner') continue
        names.push(ent.name)
        if (ent.isDirectory()) collectNames(path.join(dir, ent.name))
      }
    }
    collectNames(env.settingsDir)
    collectNames(env.docsDir)
    for (const n of names) {
      assert.ok(!n.includes('.tmp-'), `不应残留 .tmp- 文件/目录：${n}`)
      assert.ok(!n.includes('.saving-'), `不应残留 .saving- 文件/目录：${n}`)
      assert.ok(!n.includes('.restoring-'), `不应残留 .restoring- 文件/目录：${n}`)
    }

    // 最后一个离线工具 office_unlock 也验证：carol 解锁后 locked:false
    const un = await b2.callTool('office_unlock', { path: p, lockedBy: 'carol' })
    assert.equal(un.ok, true)
    ls = await b2.callTool('office_lock_status', { path: p })
    assert.equal(ls.locked, false)
    assert.equal(ls.lock, null)
    assert.equal((await b2.callTool('office_status', {})).locksCount, 0)
  })
})
