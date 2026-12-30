// dsh-OnlyOffice —— 应用层软锁（Step 3）
//
// 存储：<settingsDir>/locks.json → { version:1, updatedAt:ISO, locks: { [docId]: { lockedBy, note, lockedAt } } }
// docId 与编辑会话/快照一致：sha256(绝对路径) 前 16 位 hex。lockedAt 是数字（Date.now() 毫秒时间戳）。
//
// 软锁只拦我们自己的写原文件操作（Step 3 里是 office_restore_snapshot；assertWritable 留给 Step 5）。
// 它拦不住人在 OnlyOffice 编辑器里改并保存 —— 保存回调不拒收，只在 lastCallback.lockNotice 里提示。
// 纯 Node 内置模块、零依赖、不 log（失败抛中文错误给调用方）。

import { randomBytes } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import path from 'node:path'

export const LOCKS_FILE = 'locks.json'
export const LOCKS_VERSION = 1
const DOC_ID_RE = /^[a-zA-Z0-9_-]{1,128}$/
const MAX_LOCKED_BY = 64
const MAX_NOTE = 2000

function normalizeLock(raw) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null
  if (typeof raw.lockedBy !== 'string' || !raw.lockedBy.trim()) return null
  return {
    lockedBy: raw.lockedBy.trim().slice(0, MAX_LOCKED_BY),
    note: typeof raw.note === 'string' ? raw.note : '',
    lockedAt: typeof raw.lockedAt === 'number' && Number.isFinite(raw.lockedAt) ? raw.lockedAt : 0,
  }
}

/** 读 locks.json → { [docId]: { lockedBy, note, lockedAt } }；缺文件/坏 JSON/结构不对 → {}（不抛）。 */
export function readLocks(settingsDir) {
  if (typeof settingsDir !== 'string' || !settingsDir) return {}
  let parsed
  try {
    parsed = JSON.parse(readFileSync(path.join(settingsDir, LOCKS_FILE), 'utf8'))
  } catch {
    return {}
  }
  const raw = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed.locks : undefined
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {}
  const out = {}
  for (const [id, e] of Object.entries(raw)) {
    if (!DOC_ID_RE.test(id)) continue
    const lk = normalizeLock(e)
    if (lk) out[id] = lk
  }
  return out
}

/** 原子写 locks.json：同目录 .locks.json.tmp-<random> → rename；失败删 tmp 并抛错。 */
function writeLocks(settingsDir, locks) {
  if (typeof settingsDir !== 'string' || !settingsDir) throw new Error('settingsDir 不能为空')
  mkdirSync(settingsDir, { recursive: true })
  const payload = { version: LOCKS_VERSION, updatedAt: new Date().toISOString(), locks }
  const file = path.join(settingsDir, LOCKS_FILE)
  const tmp = path.join(settingsDir, `.${LOCKS_FILE}.tmp-${randomBytes(4).toString('hex')}`)
  try {
    writeFileSync(tmp, JSON.stringify(payload, null, 2), 'utf8')
    renameSync(tmp, file)
  } catch (e) {
    try { if (existsSync(tmp)) unlinkSync(tmp) } catch { /* ignore */ }
    throw e
  }
  return file
}

function assertDocId(docId) {
  if (typeof docId !== 'string' || !DOC_ID_RE.test(docId)) throw new Error(`非法 docId：${String(docId).slice(0, 40)}`)
}

/** lockedBy 规范化：空/缺省 → fallback；过长或含控制字符 → 抛错。 */
function normHolder(lockedBy, fallback) {
  const v = lockedBy === undefined || lockedBy === null ? '' : String(lockedBy).trim()
  if (!v) return fallback
  if (v.length > MAX_LOCKED_BY) throw new Error(`lockedBy 过长（最多 ${MAX_LOCKED_BY} 字符）`)
  if (/[\r\n\0]/.test(v)) throw new Error('lockedBy 不能包含换行或控制字符')
  return v
}

/** 当前锁 → lock | null。 */
export function lockOf(settingsDir, docId) {
  return readLocks(settingsDir)[docId] || null
}

/**
 * 加锁：lockedBy 缺省 'agent'、note 缺省 ''、lockedAt=Date.now()。
 * 已被锁 → 抛错（含当前持有人与时间），绝不静默覆盖。成功 → { ok:true, lock }。
 */
export function acquireLock(settingsDir, docId, { lockedBy, note } = {}) {
  assertDocId(docId)
  const holder = normHolder(lockedBy, 'agent')
  const noteStr = note === undefined || note === null ? '' : String(note).trim()
  if (noteStr.length > MAX_NOTE) throw new Error(`note 过长（最多 ${MAX_NOTE} 字符）`)
  const locks = readLocks(settingsDir)
  const cur = locks[docId]
  if (cur) {
    throw new Error(`文档已被 ${cur.lockedBy} 软锁（lockedAt=${new Date(cur.lockedAt).toISOString()}${cur.note ? `，note：${cur.note}` : ''}），不能重复加锁；先 office_unlock（lockedBy=${cur.lockedBy}）或等对方释放`)
  }
  const lock = { lockedBy: holder, note: noteStr, lockedAt: Date.now() }
  locks[docId] = lock
  writeLocks(settingsDir, locks)
  return { ok: true, lock: { ...lock } }
}

/**
 * 解锁：传 lockedBy 时必须与当前持有人一致才放行；不传 lockedBy = 无条件解锁。
 * 无锁 / 不匹配 → 抛错；成功 → { ok:true, unlockedBy, unconditional, previous }。
 */
export function releaseLock(settingsDir, docId, { lockedBy } = {}) {
  assertDocId(docId)
  const locks = readLocks(settingsDir)
  const cur = locks[docId]
  if (!cur) throw new Error('文档当前没有软锁，无需解锁')
  const who = normHolder(lockedBy, '')
  if (who && who !== cur.lockedBy) {
    throw new Error(`文档被 ${cur.lockedBy} 软锁，lockedBy='${who}' 不是持有者，不能解锁（需同一 lockedBy，或不传 lockedBy 无条件解锁）`)
  }
  delete locks[docId]
  writeLocks(settingsDir, locks)
  return { ok: true, unlockedBy: who || cur.lockedBy, unconditional: !who, previous: cur }
}

/**
 * 写原文件前的软锁守卫（给 Step 5 的原地修改工具预留）：无锁放行；有锁且调用方自报的 lockedBy 与持有人一致放行；否则抛中文错。
 */
export function assertWritable(settingsDir, docId, { lockedBy } = {}) {
  const lk = lockOf(settingsDir, docId)
  if (!lk) return
  const who = lockedBy === undefined || lockedBy === null ? '' : String(lockedBy).trim()
  if (who && who === lk.lockedBy) return
  throw new Error(`文档被 ${lk.lockedBy} 软锁${lk.note ? `（${lk.note}）` : ''}。先 office_unlock（需同一 lockedBy）或等对方释放；软锁详情用 office_lock_status 查`)
}

/** 保存回调写盘后的提示：有锁 → 一段中文提示（写进 lastCallback.lockNotice）；无锁 → null。 */
export function lockNoticeFor(settingsDir, docId) {
  let lk
  try { lk = lockOf(settingsDir, docId) } catch { return null }
  if (!lk) return null
  return `文档被 ${lk.lockedBy} 软锁${lk.note ? `（${lk.note}）` : ''}——此次保存仍已写盘；修改前请留意并发`
}
