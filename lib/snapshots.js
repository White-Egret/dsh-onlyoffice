// dsh-OnlyOffice —— 文档版本快照（Step 3）
//
// 存储布局（都在 <settingsDir> 下）：
//   snapshots/<docId>/index.json        { version:1, docId, items:[ { snapId, label, createTime, order, size, ext, auto } ] }
//   snapshots/<docId>/<snapId>.<ext>    不可变副本（copyFile，之后只读不改）
//
// 纯 Node 内置模块、零依赖、不 log（失败抛给调用方：回调里 log warn 不阻断保存，工具里抛中文错误）。
// 绝不存 secret / token；条目走白名单构造。

import { randomBytes, createHash } from 'node:crypto'
import { copyFileSync, existsSync, mkdirSync, readFileSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import path from 'node:path'

export const SNAPSHOTS_DIR = 'snapshots'
export const SNAPSHOT_INDEX_VERSION = 1

const DOC_ID_RE = /^[a-zA-Z0-9_-]{1,128}$/
const SNAP_ID_RE = /^[a-zA-Z0-9-]{1,128}$/
const EXT_RE = /^[a-z0-9]{1,8}$/

/** 与编辑会话一致的 docId：sha256(绝对路径) 前 16 位 hex。 */
export function docIdOf(absPath) {
  return createHash('sha256').update(String(absPath)).digest('hex').slice(0, 16)
}

function assertSafeDocId(docId) {
  if (typeof docId !== 'string' || !DOC_ID_RE.test(docId)) throw new Error(`非法 docId：${String(docId).slice(0, 40)}`)
}

/** 校验并返回 <settingsDir>/snapshots/<docId>（docId 只允许字母数字下划线连字符；越界直接抛错）。 */
export function snapshotDirOf(settingsDir, docId) {
  if (typeof settingsDir !== 'string' || !settingsDir) throw new Error('settingsDir 不能为空')
  assertSafeDocId(docId)
  const root = path.resolve(settingsDir, SNAPSHOTS_DIR)
  const dir = path.resolve(root, docId)
  const rel = path.relative(root, dir)
  if (!rel || rel.startsWith('..') || path.isAbsolute(rel) || rel.includes(path.sep)) throw new Error(`非法 docId（路径越界）：${String(docId).slice(0, 40)}`)
  return dir
}

/** 校验并返回 dir 内的快照副本路径 <snapId>.<ext>；snapId/ext 非法或越界直接抛错。 */
function snapshotFileOf(dir, snapId, ext) {
  if (typeof snapId !== 'string' || !SNAP_ID_RE.test(snapId)) throw new Error(`非法 snapId：${String(snapId).slice(0, 40)}`)
  if (typeof ext !== 'string' || !EXT_RE.test(ext)) throw new Error(`非法快照扩展名：${String(ext).slice(0, 20)}`)
  const candidate = path.resolve(dir, `${snapId}.${ext}`)
  const rel = path.relative(dir, candidate)
  if (!rel || rel.startsWith('..') || path.isAbsolute(rel) || rel.includes(path.sep)) throw new Error('非法快照路径（越界）')
  return candidate
}

/** 白名单规范化一个索引条目；不合法 → null。 */
function normalizeItem(raw) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null
  if (typeof raw.snapId !== 'string' || !SNAP_ID_RE.test(raw.snapId)) return null
  if (typeof raw.ext !== 'string' || !EXT_RE.test(raw.ext)) return null
  return {
    snapId: raw.snapId,
    label: typeof raw.label === 'string' ? raw.label : '',
    createTime: typeof raw.createTime === 'number' && Number.isFinite(raw.createTime) ? raw.createTime : 0,
    order: typeof raw.order === 'number' && Number.isFinite(raw.order) ? raw.order : 0,
    size: typeof raw.size === 'number' && Number.isFinite(raw.size) ? raw.size : 0,
    ext: raw.ext,
    auto: raw.auto === true,
  }
}

/** 读索引；缺文件 / 坏 JSON / 结构不对 → { version:1, docId, items:[] }（不抛）。docId 非法则抛。 */
export function readSnapshotIndex(settingsDir, docId) {
  const dir = snapshotDirOf(settingsDir, docId)
  const empty = { version: SNAPSHOT_INDEX_VERSION, docId, items: [] }
  let parsed
  try {
    parsed = JSON.parse(readFileSync(path.join(dir, 'index.json'), 'utf8'))
  } catch {
    return empty
  }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed) || !Array.isArray(parsed.items)) return empty
  const items = []
  const seen = new Set()
  for (const raw of parsed.items) {
    const it = normalizeItem(raw)
    if (!it || seen.has(it.snapId)) continue
    seen.add(it.snapId)
    items.push(it)
  }
  return { version: SNAPSHOT_INDEX_VERSION, docId, items }
}

/** 原子写索引：同目录 .index.json.tmp-<random> → rename；失败删 tmp 并抛错。 */
function writeSnapshotIndex(settingsDir, docId, items) {
  const dir = snapshotDirOf(settingsDir, docId)
  mkdirSync(dir, { recursive: true })
  const payload = { version: SNAPSHOT_INDEX_VERSION, docId, items: items.map(normalizeItem).filter(Boolean) }
  const file = path.join(dir, 'index.json')
  const tmp = path.join(dir, `.index.json.tmp-${randomBytes(4).toString('hex')}`)
  try {
    writeFileSync(tmp, JSON.stringify(payload, null, 2), 'utf8')
    renameSync(tmp, file)
  } catch (e) {
    try { if (existsSync(tmp)) unlinkSync(tmp) } catch { /* ignore */ }
    throw e
  }
  return file
}

/** 按显式 order 升序（最旧→最新）；同 order 用 createTime / snapId 兜底，保证同毫秒连续创建的顺序稳定。 */
export function listSnapshots(settingsDir, docId) {
  return readSnapshotIndex(settingsDir, docId).items.slice().sort((a, b) =>
    (a.order - b.order) || (a.createTime - b.createTime) || String(a.snapId).localeCompare(String(b.snapId)))
}

function stampOf(ms) {
  const d = new Date(ms)
  const p = (n, w = 2) => String(n).padStart(w, '0')
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}${p(d.getMilliseconds(), 3)}`
}

/**
 * 给一份文件打不可变快照：copy 当前内容到 snapshots/<docId>/<snapId>.<ext>，索引里追加条目（order 显式自增）。
 * snapId = <YYYYMMDDHHmmssSSS>-<三位序号>-<3 字节随机 hex>；返回 { snapId, label, createTime, order, size, ext, auto, docId, dir, file }。
 */
export function createSnapshot({ settingsDir, absPath, docId, label = '', auto = false } = {}) {
  const dir = snapshotDirOf(settingsDir, docId)
  if (typeof absPath !== 'string' || !absPath) throw new Error('absPath 不能为空')
  let st
  try { st = statSync(absPath) } catch { throw new Error(`文件不存在：${absPath}`) }
  if (!st.isFile()) throw new Error(`不是普通文件：${absPath}`)
  let ext = path.extname(absPath).slice(1).toLowerCase()
  if (!EXT_RE.test(ext)) ext = 'bin'
  const idx = readSnapshotIndex(settingsDir, docId)
  const maxOrder = idx.items.reduce((m, it) => Math.max(m, it.order), 0)
  const order = maxOrder + 1
  const createTime = Date.now()
  const stamp = stampOf(createTime)
  mkdirSync(dir, { recursive: true })
  let snapId = ''
  let file = ''
  for (let i = 0; i < 16; i += 1) {
    const candidate = `${stamp}-${String(order % 1000).padStart(3, '0')}-${randomBytes(3).toString('hex')}`
    const candidateFile = snapshotFileOf(dir, candidate, ext)
    if (!idx.items.some((it) => it.snapId === candidate) && !existsSync(candidateFile)) { snapId = candidate; file = candidateFile; break }
  }
  if (!snapId) throw new Error('无法生成唯一的 snapId')
  copyFileSync(absPath, file)
  const item = {
    snapId,
    label: typeof label === 'string' ? label : (label === undefined || label === null ? '' : String(label)),
    createTime, order, size: st.size, ext,
    auto: auto === true,
  }
  try {
    writeSnapshotIndex(settingsDir, docId, [...idx.items, item])
  } catch (e) {
    try { unlinkSync(file) } catch { /* ignore */ }
    throw e
  }
  return { ...item, docId, dir, file }
}

/**
 * 回滚：先校验 snapId 存在（不存在/非法 → 抛错，绝不先备份），再把「当前版本」自动备份成一份 auto 快照，
 * 最后把快照副本复制到目标同目录临时文件并 renameSync 原子替换。快照本身只读不改。
 * → { ok:true, restoredSnapId, restoredLabel, backupSnapId, backup, restored }
 */
export function restoreSnapshot({ settingsDir, absPath, docId, snapId } = {}) {
  const dir = snapshotDirOf(settingsDir, docId)
  if (typeof snapId !== 'string' || !SNAP_ID_RE.test(snapId)) throw new Error(`非法 snapId：${String(snapId).slice(0, 40)}（不允许路径分隔符或 ..）`)
  if (typeof absPath !== 'string' || !absPath) throw new Error('absPath 不能为空')
  if (docIdOf(absPath) !== docId) throw new Error('docId 与 absPath 不匹配')
  const idx = readSnapshotIndex(settingsDir, docId)
  const item = idx.items.find((it) => it.snapId === snapId)
  if (!item) throw new Error(`快照不存在：${snapId}`)
  const src = snapshotFileOf(dir, item.snapId, item.ext)
  if (!existsSync(src)) throw new Error(`快照文件缺失：${item.snapId}.${item.ext}`)
  // 1) 回滚前先把当前版本备份成新快照（auto），绝不丢内容
  const backup = createSnapshot({ settingsDir, absPath, docId, label: `回滚前自动备份（回滚到 ${item.snapId}）`, auto: true })
  // 2) 同目录临时文件 → rename 原子替换目标
  const tmp = path.join(path.dirname(absPath), `.${path.basename(absPath)}.restoring-${randomBytes(4).toString('hex')}`)
  try {
    copyFileSync(src, tmp)
    renameSync(tmp, absPath)
  } catch (e) {
    try { unlinkSync(tmp) } catch { /* ignore */ }
    throw e
  }
  return { ok: true, restoredSnapId: item.snapId, restoredLabel: item.label, backupSnapId: backup.snapId, backup, restored: item }
}

/**
 * 自动快照淘汰：每个文档的 auto:true 快照只保留 order 最新的 maxAuto 份（删副本 + 删索引项）；手工快照永不删。
 * maxAuto ≤ 0 或非有限数 = 不淘汰（0 在调用方语义是「关闭保存回调的自动快照」）。
 * → { removed:[snapId...], kept: 剩余条目数 }
 */
export function pruneAutoSnapshots(settingsDir, docId, maxAuto = 20) {
  const dir = snapshotDirOf(settingsDir, docId)
  const idx = readSnapshotIndex(settingsDir, docId)
  const n = Number(maxAuto)
  if (!Number.isFinite(n) || n <= 0) return { removed: [], kept: idx.items.length }
  const limit = Math.floor(n)
  const autos = idx.items.filter((it) => it.auto === true).sort((a, b) => (a.order - b.order) || (a.createTime - b.createTime))
  if (autos.length <= limit) return { removed: [], kept: idx.items.length }
  const drop = autos.slice(0, autos.length - limit)
  const removedIds = new Set()
  const removed = []
  for (const it of drop) {
    try {
      const f = snapshotFileOf(dir, it.snapId, it.ext)
      if (existsSync(f)) unlinkSync(f)
      removedIds.add(it.snapId)
      removed.push(it.snapId)
    } catch { /* 删不掉就保留索引项，下次再试 */ }
  }
  if (!removedIds.size) return { removed: [], kept: idx.items.length }
  const remain = idx.items.filter((it) => !removedIds.has(it.snapId))
  writeSnapshotIndex(settingsDir, docId, remain)
  return { removed, kept: remain.length }
}
