// dsh-OnlyOffice —— Step 5 离线 OOXML 工具执行层（页眉页脚 / 合并 / 拆分）。
//
// 纯本地文件与 zip/XML 处理：不调用 requireHealthy、不发网络请求、不 import @deepseek-ai/*。
// 顶层只静态 import node:* 与本项目纯函数模块；jszip 在调用时经 loadZip() 懒加载内置 lib/vendor 副本，
// 因此 .cleanup-runner 副本（没有 lib/vendor）也能在模块顶层正常 import 本文件。

import { randomBytes } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs'
import path from 'node:path'

import { loadZip } from './optional-deps.js'
import { docIdOf, createSnapshot, pruneAutoSnapshots } from './snapshots.js'
import { assertWritable } from './locks.js'
import { detectKind } from './ooxml.js'
import { setHeaderFooter } from './docx-parts.js'
import { mergeDocx, splitDocxBySection } from './docx-structure.js'
import { mergePptx, splitPptxBySlide } from './pptx-structure.js'

export const MAX_OOXML_BYTES = 128 * 1024 * 1024

function requireRegularFile(p, label = 'path') {
  if (typeof p !== 'string' || !p.trim()) throw new Error(`${label} 不能为空（需为本地文件路径）`)
  const abs = path.resolve(p.trim())
  if (!existsSync(abs)) throw new Error(`文件不存在：${abs}`)
  const st = statSync(abs)
  if (!st.isFile()) throw new Error(`不是普通文件：${abs}`)
  return { abs, size: st.size }
}

function assertSizeLimit(size, abs) {
  if (size > MAX_OOXML_BYTES) throw new Error(`文件超过大小上限（128 MB）：${abs}`)
}

/** 默认输出路径重名顺延 -1 / -2（never overwrite）。 */
function uniquePath(dir, name) {
  const ext = path.extname(name)
  const stem = name.slice(0, name.length - ext.length)
  let candidate = path.join(dir, name)
  let i = 1
  while (existsSync(candidate)) {
    candidate = path.join(dir, `${stem}-${i}${ext}`)
    i += 1
  }
  return candidate
}

function uniqueDirPath(baseDir) {
  if (!existsSync(baseDir)) return baseDir
  let i = 1
  let candidate = `${baseDir}-${i}`
  while (existsSync(candidate)) {
    i += 1
    candidate = `${baseDir}-${i}`
  }
  return candidate
}

/** 用排他创建（wx）写新文件，绝不覆盖已存在文件；默认路径遇竞态冲突时自动顺延。 */
function writeNewFile(dir, name, buffer) {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const target = attempt === 0 ? path.join(dir, name) : uniquePath(dir, name)
    try {
      writeFileSync(target, buffer, { flag: 'wx' })
      return target
    } catch (e) {
      if (e && e.code === 'EEXIST') continue
      throw e
    }
  }
  throw new Error(`无法为输出文件分配不冲突的路径：${dir}/${name}`)
}

function writeExplicitNewFile(target, buffer) {
  try {
    writeFileSync(target, buffer, { flag: 'wx' })
  } catch (e) {
    if (e && e.code === 'EEXIST') throw new Error(`输出文件已存在，拒绝覆盖：${target}`)
    throw e
  }
}

function checkOutputOption(outputRaw, expectedExt, origAbs) {
  if (outputRaw === undefined || outputRaw === null || (typeof outputRaw === 'string' && !outputRaw.trim())) {
    return null
  }
  if (typeof outputRaw !== 'string') throw new Error('output 必须是字符串路径')
  const outAbs = path.resolve(outputRaw.trim())
  if (path.extname(outAbs).toLowerCase() !== expectedExt) {
    throw new Error(`output 扩展名必须是 ${expectedExt}（与操作类型一致的文件路径）：${outAbs}`)
  }
  if (origAbs && outAbs === origAbs) {
    throw new Error('output 与原文件路径相同；原地修改请不要传 output')
  }
  if (existsSync(outAbs)) {
    throw new Error(`输出文件已存在，拒绝覆盖：${outAbs}`)
  }
  return outAbs
}

/**
 * office_set_header_footer：默认原地修改（自动快照 + 软锁 + 原子替换 + 有会话轮换 key），传 output 写新文件。
 * deps = { settingsDir, maxAutoSnapshots, getSessionEntry(id), rotateSession(entry), warn(msg) }
 */
export async function setHeaderFooterTool(args = {}, deps = {}) {
  const { abs, size } = requireRegularFile(args.path)
  assertSizeLimit(size, abs)
  if (path.extname(abs).toLowerCase() !== '.docx') {
    throw new Error(`office_set_header_footer 仅支持 .docx 文件：${abs}`)
  }

  const outAbs = checkOutputOption(args.output, '.docx', abs)
  const headerText = args.header !== undefined ? args.header : args.headerText
  const footerText = args.footer !== undefined ? args.footer : args.footerText
  const enablePageNumber = args.pageNumber !== undefined ? args.pageNumber : args.enablePageNumber

  const id = docIdOf(abs)
  // 软锁只拦原地写原文件；output 另存新文件不动原文件不受锁限制
  if (!outAbs) assertWritable(deps.settingsDir, id, { lockedBy: args.lockedBy })

  const jszip = await loadZip()
  // 先在内存里完成所有 XML 改写与校验：若参数非法/zip 损坏/无 sectPr 抛错，这里直接抛出，不打快照不写文件
  const result = await setHeaderFooter({
    buffer: readFileSync(abs),
    jszip,
    headerText,
    footerText,
    enablePageNumber: Boolean(enablePageNumber),
    differentFirstPage: args.differentFirstPage,
  })

  const baseRet = {
    sections: result.sections,
    hasHeader: result.hasHeader,
    hasFooter: result.hasFooter,
    pageNumber: result.pageNumber,
    differentFirstPage: result.differentFirstPage,
  }

  if (outAbs) {
    mkdirSync(path.dirname(outAbs), { recursive: true })
    writeExplicitNewFile(outAbs, result.buffer)
    return {
      ok: true,
      path: outAbs,
      source: abs,
      output: outAbs,
      backupPath: null,
      ...baseRet,
      reopened: false,
      msg: `已生成另存副本（${result.sections} 个分节已设置页眉/页脚），原文件未改动：${outAbs}`,
    }
  }

  // 原地模式：先给当前（旧）原文件打 auto 快照备份，再原子替换
  const backup = createSnapshot({
    settingsDir: deps.settingsDir,
    absPath: abs,
    docId: id,
    label: '页眉页脚修改前自动备份',
    auto: true,
  })
  const tmp = path.join(path.dirname(abs), `.${path.basename(abs)}.hf-${randomBytes(4).toString('hex')}`)
  try {
    writeFileSync(tmp, result.buffer)
    renameSync(tmp, abs)
  } catch (e) {
    try { unlinkSync(tmp) } catch { /* 可能已 rename 或不存在 */ }
    throw new Error(`页眉页脚写入原文件失败（原文件未改动，修改前备份为 ${backup.snapId}）：${e?.message || e}`)
  }
  if (deps.maxAutoSnapshots > 0) {
    try { pruneAutoSnapshots(deps.settingsDir, id, deps.maxAutoSnapshots) } catch (e) {
      deps.warn?.(`页眉页脚自动快照淘汰失败（不影响修改结果）：${e?.message || e}`)
    }
  }

  const entry = deps.getSessionEntry ? deps.getSessionEntry(id) : null
  let sessionInfo = { reopened: false }
  if (entry && deps.rotateSession) {
    const next = deps.rotateSession(entry)
    sessionInfo = { reopened: true, newKey: next.key, generation: next.generation }
  }
  return {
    ok: true,
    path: abs,
    source: abs,
    output: abs,
    backupPath: backup.file,
    backupSnapId: backup.snapId,
    ...baseRet,
    ...sessionInfo,
    msg: sessionInfo.reopened
      ? '原文件已设置页眉页脚并自动备份旧版；旧编辑页的会话 key 已失效，请重新 office_open（用新 key 调 office_forcesave）'
      : '原文件已设置页眉页脚并自动备份旧版（该文档当前无编辑会话，未轮换 key）',
  }
}

/** office_merge_docs：合并多个全 docx 或全 pptx 为新文件，永不改源文件、永不覆盖已存在文件。 */
export async function mergeDocsTool(args = {}) {
  const rawList = args.paths
  if (!Array.isArray(rawList) || rawList.length < 2) {
    throw new Error(`合并至少需要 2 个文档（paths 至少 2 项），当前收到 ${Array.isArray(rawList) ? rawList.length : typeof rawList}`)
  }
  const resolved = rawList.map((p, idx) => {
    if (typeof p !== 'string' || !p.trim()) throw new Error(`paths[${idx}] 必须是非空文件路径`)
    const item = requireRegularFile(p, `paths[${idx}]`)
    assertSizeLimit(item.size, item.abs)
    const ext = path.extname(item.abs).slice(1).toLowerCase()
    if (ext !== 'docx' && ext !== 'pptx') {
      throw new Error(`office_merge_docs 仅支持 .docx 或 .pptx 文件，paths[${idx}] 收到 .${ext}：${item.abs}`)
    }
    return { ...item, ext }
  })

  const exts = new Set(resolved.map((r) => r.ext))
  if (exts.size > 1) throw new Error(`不能混合合并 docx 与 pptx：收到 ${resolved.map((r) => `.${r.ext}`).join('、')}`)
  const type = resolved[0].ext

  const first = resolved[0].abs
  const explicitOut = args.output !== undefined && args.output !== null && String(args.output).trim() !== ''
  const outAbs = explicitOut
    ? checkOutputOption(args.output, `.${type}`, null)
    : uniquePath(path.dirname(first), `${path.basename(first, path.extname(first))}-merged.${type}`)

  const jszip = await loadZip()
  const buffers = resolved.map((r) => readFileSync(r.abs))
  for (let i = 0; i < buffers.length; i += 1) {
    const kind = await detectKind(buffers[i], jszip)
    if (kind !== type) {
      if (kind === 'docx' || kind === 'pptx') throw new Error(`不能混合合并 docx 与 pptx（第 ${i + 1} 个文件实际是 .${kind}，扩展名为 .${type}）`)
      throw new Error(`第 ${i + 1} 个文件不是有效的 ${type}（zip 内缺少主文档部件）：${resolved[i].abs}`)
    }
  }

  // 在内存里完成全部合并计算后再建目录写盘：任何输入错误都不产生输出文件
  const result = type === 'docx'
    ? await mergeDocx({ buffers, jszip })
    : await mergePptx({ buffers, jszip })

  mkdirSync(path.dirname(outAbs), { recursive: true })
  let finalOut = outAbs
  if (explicitOut) {
    writeExplicitNewFile(finalOut, result.buffer)
  } else {
    finalOut = writeNewFile(path.dirname(outAbs), path.basename(outAbs), result.buffer)
  }

  return {
    ok: true,
    output: finalOut,
    type,
    sources: resolved.length,
    notes: result.notes || [],
    ...(type === 'pptx' ? { appendedSlides: result.appended } : {}),
    msg: type === 'pptx'
      ? `已按顺序合并 ${resolved.length} 个 pptx（追加 ${result.appended} 页）→ ${finalOut}`
      : `已按顺序合并 ${resolved.length} 个 docx → ${finalOut}`,
  }
}

/** office_split_doc：docx 按节（单节均分兜底）、pptx 按页拆成多个新文件，永不覆盖已有文件。 */
export async function splitDocTool(args = {}) {
  const modeRaw = args.mode === undefined || args.mode === null || args.mode === '' ? 'auto' : args.mode
  if (modeRaw !== 'auto' && modeRaw !== 'section' && modeRaw !== 'slide') {
    throw new Error(`mode 只能是 auto / section / slide（收到：${String(modeRaw)}）`)
  }
  const { abs, size } = requireRegularFile(args.path)
  assertSizeLimit(size, abs)
  const ext = path.extname(abs).slice(1).toLowerCase()
  if (ext !== 'docx' && ext !== 'pptx') {
    throw new Error(`office_split_doc 仅支持 .docx 或 .pptx 文件：${abs}`)
  }
  if (modeRaw === 'slide' && ext !== 'pptx') throw new Error('mode=slide 只适用于 pptx')
  if (modeRaw === 'section' && ext !== 'docx') throw new Error('mode=section 只适用于 docx')

  const hasExplicitDir = args.outputDir !== undefined && args.outputDir !== null && String(args.outputDir).trim() !== ''
  if (args.outputDir !== undefined && args.outputDir !== null && typeof args.outputDir !== 'string') {
    throw new Error('outputDir 必须是字符串目录路径')
  }
  const explicitDirAbs = hasExplicitDir ? path.resolve(String(args.outputDir).trim()) : null
  if (explicitDirAbs && existsSync(explicitDirAbs) && !statSync(explicitDirAbs).isDirectory()) {
    throw new Error(`outputDir 已存在且不是目录：${explicitDirAbs}`)
  }

  const jszip = await loadZip()
  const buffer = readFileSync(abs)
  const kind = await detectKind(buffer, jszip)
  if (kind !== ext) {
    throw new Error(kind === 'unknown'
      ? `文件不是有效的 Office 文档（zip 内缺少 ${ext === 'docx' ? 'word/document.xml' : 'ppt/presentation.xml'}）：${abs}`
      : `文件扩展名是 .${ext}，但实际内容是 ${kind}，请用正确的文件类型`)
  }

  // 内存里先把全部拆分结果算出来，失败则不写任何输出文件
  const result = kind === 'docx'
    ? await splitDocxBySection({ buffer, jszip })
    : await splitPptxBySlide({ buffer, jszip })

  const stem = path.basename(abs, path.extname(abs))
  const outDirAbs = explicitDirAbs
    ? explicitDirAbs
    : uniqueDirPath(path.join(path.dirname(abs), `${stem}-parts`))
  mkdirSync(outDirAbs, { recursive: true })

  const files = []
  const label = kind === 'docx' ? 'part' : 'slide'
  for (let i = 0; i < result.buffers.length; i += 1) {
    const name = `${stem}-${label}-${String(i + 1).padStart(2, '0')}.${ext}`
    files.push(writeNewFile(outDirAbs, name, result.buffers[i]))
  }

  return {
    ok: true,
    outputDir: outDirAbs,
    mode: result.mode,
    files,
    count: files.length,
    notes: result.notes || [],
    msg: `已拆分为 ${files.length} 个 .${ext} 文件（${result.mode}），输出目录：${outDirAbs}`,
  }
}
