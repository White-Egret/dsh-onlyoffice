// dsh-OnlyOffice —— 编辑会话持久化（Step 2）
//
// 只做三件事：读 / 写 <settingsDir>/doc-sessions.json、生成随机 session key。
// 纯 Node 内置模块、零依赖、不 log（失败由调用方 log）。绝不存 secret / token。

import { randomBytes } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import path from 'node:path'

export const SESSIONS_FILE = 'doc-sessions.json'
export const SESSIONS_VERSION = 1

/** 白名单：每个会话条目只落盘这些字段。 */
const FIELDS = ['id', 'path', 'name', 'key', 'generation', 'renderCount', 'openedAt', 'savedAt', 'lastStatus', 'keyIssuedAt']

/** 32 位小写 hex 随机 session key（128 bit）。 */
export function newSessionKey() {
  return randomBytes(16).toString('hex')
}

const sessionsFileOf = (settingsDir) => path.join(settingsDir, SESSIONS_FILE)
const num = (v, d = 0) => (typeof v === 'number' && Number.isFinite(v) ? v : d)
const numOrNull = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null)

/**
 * 读 <settingsDir>/doc-sessions.json → 普通对象 docs 映射（{ [docId]: entry }）。
 * 文件缺失 / 坏 JSON / 结构不对 → {}（不抛）。坏文件由调用方按「文件存在且解析为空」打 warn。
 * 逐条校验：entry 是对象、path 非空字符串、id === 键；其余字段做类型兜底。
 */
export function loadSessions(settingsDir) {
  if (typeof settingsDir !== 'string' || !settingsDir) return {}
  let parsed
  try {
    parsed = JSON.parse(readFileSync(sessionsFileOf(settingsDir), 'utf8'))
  } catch {
    return {}
  }
  const raw = parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed.docs : undefined
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return {}
  const out = {}
  for (const [id, e] of Object.entries(raw)) {
    if (!e || typeof e !== 'object' || Array.isArray(e)) continue
    if (typeof e.path !== 'string' || !e.path) continue
    if (typeof e.id !== 'string' || e.id !== id) continue
    out[id] = {
      id,
      path: e.path,
      name: typeof e.name === 'string' && e.name ? e.name : path.basename(e.path),
      key: typeof e.key === 'string' ? e.key : '',
      generation: num(e.generation),
      renderCount: num(e.renderCount),
      openedAt: numOrNull(e.openedAt),
      savedAt: numOrNull(e.savedAt),
      lastStatus: numOrNull(e.lastStatus),
      keyIssuedAt: num(e.keyIssuedAt),
    }
  }
  return out
}

/**
 * 把 docs（Map 或普通对象）按白名单序列化为 { version:1, savedAt, docs:{ [id]: {...} } } 并原子写盘：
 * 同目录 `.doc-sessions.json.tmp-<random>` → renameSync 覆盖；失败删 tmp 并把错误抛给调用方。
 * settingsDir 为空 → no-op。返回写入的路径（或 ''）。
 */
export function saveSessions(settingsDir, docs) {
  if (typeof settingsDir !== 'string' || !settingsDir) return ''
  const docsObj = {}
  const entries = docs instanceof Map ? docs.entries() : Object.entries(docs && typeof docs === 'object' ? docs : {})
  for (const [id, e] of entries) {
    if (!e || typeof e !== 'object') continue
    const rec = {}
    for (const f of FIELDS) {
      if (e[f] !== undefined) rec[f] = e[f]
    }
    rec.id = typeof rec.id === 'string' ? rec.id : String(id)
    docsObj[rec.id] = rec
  }
  const payload = { version: SESSIONS_VERSION, savedAt: new Date().toISOString(), docs: docsObj }
  mkdirSync(settingsDir, { recursive: true })
  const file = sessionsFileOf(settingsDir)
  const tmp = path.join(settingsDir, `.${SESSIONS_FILE}.tmp-${randomBytes(4).toString('hex')}`)
  try {
    writeFileSync(tmp, JSON.stringify(payload, null, 2), 'utf8')
    renameSync(tmp, file)
  } catch (e) {
    try { if (existsSync(tmp)) unlinkSync(tmp) } catch { /* ignore */ }
    throw e
  }
  return file
}
