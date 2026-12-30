// @ts-check
// PPT（pptx）：按源演示文稿页序合并幻灯片（闭包复制版式/母版/主题与媒体）、按页拆分。
//
// 思路源自 dsh-onlyoffice-bridge（https://github.com/lianghui-cmd/dsh-onlyoffice-bridge）
// lib/layout.js 的 mergePptx / splitPptxBySlide（MIT License, Copyright (c) 2026 lianghui-cmd），经本项目修正：
//   - 页序严格按 presentation.xml 的 p:sldIdLst（而非部件文件名数字或 rels 顺序）；
//   - 闭包复制先占位防环（layout↔master 互引不会复制出幽灵副本），rId 与相对路径全部重算；
//   - 新复制的 slideMaster 注册进 p:sldMasterIdLst 与 presentation.xml.rels（id ≥ 2147483648 且唯一）；
//   - 每个复制部件登记 Override / Default 内容类型；跳过 notesSlide 并在 notes 说明；
//   - 拆分按每页 slide 自身 rels 定位其 notesSlide 精确删除，Override 按 PartName 属性精确过滤不误杀保留页。

import {
  CT,
  REL,
  appendRel,
  attrOf,
  copyPartClosure,
  emptyRels,
  makeRelIdAllocator,
  openPackage,
  readRels,
  relsPathFor,
  removeOverrides,
  relativeTarget,
  resolvePartPath,
  stripUnmappedRelIds,
} from './ooxml.js'

const PRES_PATH = 'ppt/presentation.xml'
const MIN_MASTER_ID = 2147483648 // 2^31：ST_SlideMasterId 合法起始值

function requirePptxParts(pkg, label) {
  if (!pkg.has(PRES_PATH)) throw new Error(`${label}：不是有效的 pptx（缺少 ppt/presentation.xml）`)
  if (!pkg.has('[Content_Types].xml')) throw new Error(`${label}：不是有效的 pptx（缺少 [Content_Types].xml）`)
}

/** 按 p:sldIdLst 的文档顺序解析出 [{ rid, sldId, part }]，不按文件名排序。 */
function readSlidesInOrder(pkg, presXml, presRels, notes) {
  const out = []
  const listMatch = /<p:sldIdLst\b[^>]*>([\s\S]*?)<\/p:sldIdLst>/.exec(presXml)
  if (!listMatch) return out
  const entriesById = new Map(presRels.entries.map((r) => [r.id, r]))
  for (const m of listMatch[1].matchAll(/<p:sldId\b[^>]*?(?:\/>|>[\s\S]*?<\/p:sldId>)/g)) {
    const tag = m[0]
    const rid = attrOf(tag, 'r:id')
    const sldId = attrOf(tag, 'id')
    if (!rid) continue
    const rel = entriesById.get(rid)
    if (!rel || rel.type !== REL.slide) {
      if (notes) notes.push(`p:sldIdLst 引用的关系 ${rid} 不是 slide 关系，已跳过`)
      continue
    }
    const part = resolvePartPath(PRES_PATH, rel.target)
    if (!part || !pkg.has(part)) {
      if (notes) notes.push(`幻灯片部件缺失（${rel.target}），已跳过`)
      continue
    }
    out.push({ rid: rel.id, sldId: sldId || '', part })
  }
  return out
}

/** 把 inner 写入 p:sldIdLst（支持已有成对、自闭合或无该标签三种情况；无标签时插在 sldSz 之前符合 CT_Presentation 顺序）。 */
function withSldIdListInner(presXml, innerXml) {
  const el = `<p:sldIdLst>${innerXml}</p:sldIdLst>`
  if (/<p:sldIdLst\b[^>]*>[\s\S]*?<\/p:sldIdLst>/.test(presXml)) {
    return presXml.replace(/<p:sldIdLst\b[^>]*>[\s\S]*?<\/p:sldIdLst>/, el)
  }
  if (/<p:sldIdLst\b[^>]*\/>/.test(presXml)) {
    return presXml.replace(/<p:sldIdLst\b[^>]*\/>/, el)
  }
  // sldMasterIdLst / notesMasterIdLst 已在前面，sldIdLst 应在 sldSz 之前
  const sizeAnchor = /<p:(?:sldSz|notesSz)\b/.exec(presXml)
  if (sizeAnchor) return presXml.slice(0, sizeAnchor.index) + el + presXml.slice(sizeAnchor.index)
  return presXml.replace(/<\/p:presentation>/, `${el}</p:presentation>`)
}

/** 把新增母版 id 片段加入 p:sldMasterIdLst（保持 CT_Presentation 中 sldMasterIdLst 在最前区域）。 */
function appendMasterIds(presXml, addedXml) {
  if (!addedXml) return presXml
  if (/<p:sldMasterIdLst\b[^>]*>[\s\S]*?<\/p:sldMasterIdLst>/.test(presXml)) {
    return presXml.replace(/<p:sldMasterIdLst\b[^>]*>[\s\S]*?<\/p:sldMasterIdLst>/, (block) =>
      block.replace('</p:sldMasterIdLst>', `${addedXml}</p:sldMasterIdLst>`))
  }
  const newBlock = `<p:sldMasterIdLst>${addedXml}</p:sldMasterIdLst>`
  if (/<p:sldMasterIdLst\b[^>]*\/>/.test(presXml)) return presXml.replace(/<p:sldMasterIdLst\b[^>]*\/>/, newBlock)
  const nextTag = /<p:(?:notesMasterIdLst|handoutMasterIdLst|sldIdLst|sldSz)\b/.exec(presXml)
  if (nextTag) return presXml.slice(0, nextTag.index) + newBlock + presXml.slice(nextTag.index)
  return presXml.replace(/(<p:presentation\b[^>]*>)/, `$1${newBlock}`)
}

function existingSldIdListInner(presXml) {
  const m = /<p:sldIdLst\b[^>]*>([\s\S]*?)<\/p:sldIdLst>/.exec(presXml)
  return m ? m[1] : ''
}

function existingMasterIds(presXml) {
  const ids = []
  for (const m of presXml.matchAll(/<p:sldMasterId\b[^>]*>/g)) {
    const id = Number(attrOf(m[0], 'id'))
    if (Number.isInteger(id)) ids.push(id)
  }
  return ids
}

function slideSizeOf(presXml) {
  const tag = /<p:sldSz\b[^>]*>/.exec(presXml)?.[0]
  if (!tag) return ''
  return `${attrOf(tag, 'cx') || ''}x${attrOf(tag, 'cy') || ''}`
}

export async function mergePptx(input) {
  const buffers = input.buffers
  if (!Array.isArray(buffers) || buffers.length < 2) throw new Error('合并至少需要 2 个 pptx 文档')
  const jszip = input.jszip
  const target = await openPackage(buffers[0], jszip)
  requirePptxParts(target, '第一个文档')

  const basePresXml = await target.read(PRES_PATH)
  const baseRels = await readRels(target, PRES_PATH)
  let presRelsXml = baseRels.xml
  const allocPresRid = makeRelIdAllocator(baseRels.entries)

  let maxSlideId = 255
  for (const m of existingSldIdListInner(basePresXml).matchAll(/<p:sldId\b[^>]*>/g)) {
    const id = Number(attrOf(m[0], 'id'))
    if (Number.isInteger(id)) maxSlideId = Math.max(maxSlideId, id)
  }
  const masterIdsUsed = new Set(existingMasterIds(basePresXml))
  let nextMasterId = Math.max(MIN_MASTER_ID, ...[...masterIdsUsed, 0].map((n) => n + 1))

  const notes = []
  const addNote = (s) => { if (s && !notes.includes(s)) notes.push(s) }
  const usedNames = new Set(target.names())
  const baseSize = slideSizeOf(basePresXml)
  const appendedIds = []
  const addedMasterXml = []
  const registeredMasterParts = new Set()

  for (let i = 1; i < buffers.length; i += 1) {
    const label = `第 ${i + 1} 个文档`
    const source = await openPackage(buffers[i], jszip)
    requirePptxParts(source, label)
    const srcPresXml = await source.read(PRES_PATH)
    const srcPresRels = await readRels(source, PRES_PATH)

    const srcSize = slideSizeOf(srcPresXml)
    if (srcSize && baseSize && srcSize !== baseSize) {
      addNote(`${label}页面尺寸（${srcSize}）与首个文档（${baseSize}）不同，合并后统一采用首个文档页面尺寸`)
    }

    const sourceSlides = readSlidesInOrder(source, srcPresXml, srcPresRels, notes)
    if (!sourceSlides.length) {
      addNote(`${label}没有可追加的幻灯片`)
      continue
    }

    // 同一源文档共享 cache：多页共用的 layout/master/theme 只复制一次；跨源文档各自独立 cache
    const cache = new Map()
    for (const slide of sourceSlides) {
      const copied = await copyPartClosure({
        target,
        source,
        sourcePart: slide.part,
        usedNames,
        cache,
        skipRel: (rel) => rel.type === REL.notesSlide,
        notes,
        notesLabel: label,
      })
      const newRid = allocPresRid()
      presRelsXml = appendRel(presRelsXml, {
        id: newRid,
        type: REL.slide,
        target: relativeTarget(PRES_PATH, copied.newPart),
      })
      maxSlideId += 1
      appendedIds.push(`<p:sldId id="${maxSlideId}" r:id="${newRid}"/>`)
    }

    // 本源新复制出的 slideMaster 注册进目标 p:sldMasterIdLst 与 presentation rels
    for (const entry of cache.values()) {
      const isMaster = entry.contentType === CT.slideMaster || /(?:^|\/)slideMasters\/[^/]+\.xml$/.test(entry.sourcePart)
      if (!isMaster || registeredMasterParts.has(entry.newPart)) continue
      registeredMasterParts.add(entry.newPart)
      const mRid = allocPresRid()
      presRelsXml = appendRel(presRelsXml, {
        id: mRid,
        type: REL.slideMaster,
        target: relativeTarget(PRES_PATH, entry.newPart),
      })
      while (nextMasterId < MIN_MASTER_ID || masterIdsUsed.has(nextMasterId)) nextMasterId += 1
      masterIdsUsed.add(nextMasterId)
      addedMasterXml.push(`<p:sldMasterId id="${nextMasterId}" r:id="${mRid}"/>`)
      nextMasterId += 1
    }
  }

  if (!appendedIds.length) throw new Error('没有可追加的幻灯片')

  let nextPresXml = withSldIdListInner(basePresXml, existingSldIdListInner(basePresXml) + appendedIds.join(''))
  nextPresXml = appendMasterIds(nextPresXml, addedMasterXml.join(''))
  target.write(PRES_PATH, nextPresXml)
  target.write(baseRels.path, presRelsXml)

  addNote('无法合并分节信息（p14:sectionLst），源演示文稿的分节结构不保留')
  addNote('演讲者备注未随合并搬运')
  addNote('源页面内的跨页超链接若指向未被复制的幻灯片或未映射关系，不额外修复')
  return { buffer: await target.save(), appended: appendedIds.length, notes }
}

function removeElementTags(xml, tagFullName) {
  const escaped = tagFullName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  return String(xml).replace(new RegExp(`<${escaped}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${escaped}>)`, 'g'), '')
}

export async function splitPptxBySlide(input) {
  const jszip = input.jszip
  const pkg = await openPackage(input.buffer, jszip)
  requirePptxParts(pkg, '文档')

  const presXml = await pkg.read(PRES_PATH)
  const presRels = await readRels(pkg, PRES_PATH)
  const slides = readSlidesInOrder(pkg, presXml, presRels, null)
  if (!slides.length) throw new Error('pptx 里没有幻灯片')

  // 每页 slide 自己的 rels 指向哪个 notesSlide；notePart 反向对应哪些 slide（避免共享备注页被误删）
  const notesBySlide = new Map()
  const noteOwners = new Map()
  for (const slide of slides) {
    const sRels = await readRels(pkg, slide.part)
    const nRel = sRels.entries.find((r) => r.type === REL.notesSlide)
    if (!nRel) continue
    const notePart = resolvePartPath(slide.part, nRel.target)
    if (!notePart || !pkg.has(notePart)) continue
    notesBySlide.set(slide.part, notePart)
    if (!noteOwners.has(notePart)) noteOwners.set(notePart, new Set())
    noteOwners.get(notePart).add(slide.part)
  }

  const packageBytes = await pkg.save()
  const buffers = []
  for (const keep of slides) {
    const part = await openPackage(packageBytes, jszip)
    const removedParts = []
    const removedNoteParts = new Set()

    for (const other of slides) {
      if (other.part === keep.part) continue
      part.remove(other.part)
      part.remove(relsPathFor(other.part))
      removedParts.push(other.part)

      const notePart = notesBySlide.get(other.part)
      if (notePart && !removedNoteParts.has(notePart)) {
        const owners = noteOwners.get(notePart)
        const sharedWithKeep = owners && [...owners].some((ownerPart) => ownerPart === keep.part)
        if (!sharedWithKeep) {
          removedNoteParts.add(notePart)
          part.remove(notePart)
          part.remove(relsPathFor(notePart))
          removedParts.push(notePart)
        }
      }
    }

    await removeOverrides(part, removedParts.map((p) => `/${p}`))

    // presentation.xml：sldIdLst 只留这一页（id=256、沿用保留页的 rId），清理分节/自定义放映引用
    let nextPres = withSldIdListInner(presXml, `<p:sldId id="256" r:id="${keep.rid}"/>`)
    nextPres = removeElementTags(nextPres, 'p14:sectionLst')
    nextPres = removeElementTags(nextPres, 'p:custShowLst')
    nextPres = nextPres.replace(/<p:ext\b[^>]*>\s*<\/p:ext>/g, '')

    const keptEntries = presRels.entries.filter((rel) => rel.type !== REL.slide || rel.id === keep.rid)
    const keptRelIds = new Set(keptEntries.map((rel) => rel.id))
    nextPres = stripUnmappedRelIds(nextPres, keptRelIds)
    part.write(PRES_PATH, nextPres)

    let keptRelsXml = emptyRels()
    for (const rel of keptEntries) {
      keptRelsXml = appendRel(keptRelsXml, {
        id: rel.id,
        type: rel.type,
        target: rel.target,
        external: rel.external,
      })
    }
    part.write(relsPathFor(PRES_PATH), keptRelsXml)
    buffers.push(await part.save())
  }

  return {
    buffers,
    mode: 'slide',
    slides: slides.length,
    notes: ['单页文件保留原母版/版式/主题与本页备注；跨页超链接在单页内可能失效，原分节与自定义放映列表已清理'],
  }
}
