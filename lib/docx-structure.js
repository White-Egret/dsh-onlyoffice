// @ts-check
// Word（docx）：按顺序合并多个文档、按分节拆分（单节按正文元素数量均分兜底）。
//
// 思路源自 dsh-onlyoffice-bridge（https://github.com/lianghui-cmd/dsh-onlyoffice-bridge）
// lib/layout.js 的 mergeDocx / splitDocxBySection / rebuildDocx（MIT License, Copyright (c) 2026 lianghui-cmd），
// 经本项目重写与修正：
//   - 不用全局 sectPr 正则抹掉段落 pPr 内的分节属性，也不把 sectPr 游离拼到 body 中间；
//     上一文档的末尾分节包进段落 pPr（Word 分节符标准形态），中间/末尾分节位置均合法；
//   - 源分节里的 header/footer 引用连同部件闭包一并复制并重映射 rId，杜绝悬空 rId；
//   - 源路径换算用 resolvePartPath / relativeTarget，剔除脚注尾注与批注引用标记并在 notes 说明；
//   - 拆分按顶层元素扫描（表格等非 w:p 元素不丢失），把分节 sectPr 提到 body 末尾使每份恰含 1 个 sectPr。

import {
  REL,
  copyPartClosure,
  extractRelIds,
  makeRelIdAllocator,
  openPackage,
  readRels,
  remapRelIds,
  relativeTarget,
  resolvePartPath,
  splitTopLevelElements,
  stripUnmappedRelIds,
  appendRel,
} from './ooxml.js'

const BODY_RE = /(<w:body\b[^>]*>)([\s\S]*?)(<\/w:body>)/

const SKIP_DOC_REL_TYPES = new Set([
  REL.styles, REL.settings, REL.numbering, REL.fontTable, REL.theme, REL.footnotes, REL.endnotes,
  REL.comments,
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
])

function requireDocxParts(pkg, label) {
  if (!pkg.has('word/document.xml')) throw new Error(`${label}：不是有效的 docx（缺少 word/document.xml）`)
  if (!pkg.has('[Content_Types].xml')) throw new Error(`${label}：不是有效的 docx（缺少 [Content_Types].xml）`)
}

function lastSectIndex(elements) {
  for (let i = elements.length - 1; i >= 0; i -= 1) {
    if (elements[i].tag === 'w:sectPr') return i
  }
  return -1
}

const wrapSectionBreakPara = (sectPrXml) => `<w:p><w:pPr>${sectPrXml}</w:pPr></w:p>`

/** 删除源正文无法跨文档搬运的引用标记，返回 { xml, removedNote, removedComment, hasNumPr }。 */
function sanitizeSourceFragment(fragmentXml) {
  let xml = String(fragmentXml)
  const hadNote = /<w:(?:footnoteReference|endnoteReference)\b/.test(xml)
  const hadComment = /<w:(?:commentRangeStart|commentRangeEnd|commentReference)\b/.test(xml)
  xml = xml
    .replace(/<w:footnoteReference\b[^>]*?(?:\/>|>[\s\S]*?<\/w:footnoteReference>)/g, '')
    .replace(/<w:endnoteReference\b[^>]*?(?:\/>|>[\s\S]*?<\/w:endnoteReference>)/g, '')
    .replace(/<w:commentRangeStart\b[^>]*?(?:\/>|>[\s\S]*?<\/w:commentRangeStart>)/g, '')
    .replace(/<w:commentRangeEnd\b[^>]*?(?:\/>|>[\s\S]*?<\/w:commentRangeEnd>)/g, '')
    .replace(/<w:commentReference\b[^>]*?(?:\/>|>[\s\S]*?<\/w:commentReference>)/g, '')
  return { xml, removedNote: hadNote, removedComment: hadComment, hasNumPr: /<w:numPr\b/.test(xml) }
}

export async function mergeDocx(input) {
  const buffers = input.buffers
  if (!Array.isArray(buffers) || buffers.length < 2) throw new Error('合并至少需要 2 个文档（docx）')
  const jszip = input.jszip
  const docPath = 'word/document.xml'
  const target = await openPackage(buffers[0], jszip)
  requireDocxParts(target, '第一个文档')
  const baseXml = await target.read(docPath)
  const baseMatch = BODY_RE.exec(baseXml)
  if (!baseMatch) throw new Error('第一个文档结构异常：找不到 w:body')

  const baseElements = splitTopLevelElements(baseMatch[2])
  const baseSectIdx = lastSectIndex(baseElements)
  const baseTailSect = baseSectIdx >= 0 ? baseElements[baseSectIdx].xml : ''
  const baseContent = baseElements.filter((_e, idx) => idx !== baseSectIdx).map((e) => e.xml)

  /** 合并后 body 的各段内容（末尾 body 级 sectPr 单独最后拼上）。 */
  const chunks = [...baseContent]
  if (baseTailSect) chunks.push(wrapSectionBreakPara(baseTailSect))

  const notes = []
  const addNote = (s) => { if (s && !notes.includes(s)) notes.push(s) }
  const usedTargetNames = new Set(target.names())
  let finalTailSect = ''

  for (let i = 1; i < buffers.length; i += 1) {
    const label = `第 ${i + 1} 个文档`
    const source = await openPackage(buffers[i], jszip)
    requireDocxParts(source, label)
    const srcXml = await source.read(docPath)
    const srcMatch = BODY_RE.exec(srcXml)
    if (!srcMatch) throw new Error(`${label}结构异常：找不到 w:body`)
    const srcElements = splitTopLevelElements(srcMatch[2])
    const srcSectIdx = lastSectIndex(srcElements)
    const srcTailSect = srcSectIdx >= 0 ? srcElements[srcSectIdx].xml : ''
    const rawContent = srcElements.filter((_e, idx) => idx !== srcSectIdx).map((e) => e.xml)

    let noteRemoved = false
    let commentRemoved = false
    let hasNumPr = false
    const cleanContent = rawContent.map((frag) => {
      const r = sanitizeSourceFragment(frag)
      if (r.removedNote) noteRemoved = true
      if (r.removedComment) commentRemoved = true
      if (r.hasNumPr) hasNumPr = true
      return r.xml
    })
    if (noteRemoved) addNote(`第 ${i + 1} 个文档的脚注/尾注引用已移除（脚注尾注部件不跨文档搬运）`)
    if (commentRemoved) addNote(`第 ${i + 1} 个文档的批注引用已移除（批注不跨文档搬运）`)
    if (hasNumPr) addNote(`第 ${i + 1} 个文档含编号列表：numbering.xml 未跨文档合并，列表编号可能丢失或沿用基底定义`)

    const combinedXml = [...cleanContent, srcTailSect].join('')
    const neededIds = extractRelIds(combinedXml)

    const srcRels = await readRels(source, docPath)
    const targetRels = await readRels(target, docPath)
    let targetRelsXml = targetRels.xml
    const allocTargetRid = makeRelIdAllocator(targetRels.entries)
    const ridMap = new Map()
    const closureCache = new Map()

    for (const rel of srcRels.entries) {
      if (!neededIds.has(rel.id)) continue
      if (SKIP_DOC_REL_TYPES.has(rel.type)) continue

      if (rel.external) {
        const newId = allocTargetRid()
        targetRelsXml = appendRel(targetRelsXml, { id: newId, type: rel.type, target: rel.target, external: true })
        ridMap.set(rel.id, newId)
        continue
      }

      const sourcePart = resolvePartPath(docPath, rel.target)
      if (!sourcePart || sourcePart.startsWith('..') || !source.has(sourcePart)) {
        addNote(`${label}的关系 ${rel.id} 指向缺失部件（${rel.target}），已跳过`)
        continue
      }
      const copied = await copyPartClosure({
        target,
        source,
        sourcePart,
        usedNames: usedTargetNames,
        cache: closureCache,
        notes,
        notesLabel: label,
      })
      const newId = allocTargetRid()
      targetRelsXml = appendRel(targetRelsXml, {
        id: newId,
        type: rel.type,
        target: relativeTarget(docPath, copied.newPart),
      })
      ridMap.set(rel.id, newId)
    }
    target.write(targetRels.path, targetRelsXml)

    const remapFragment = (frag) => {
      if (!frag) return ''
      return remapRelIds(stripUnmappedRelIds(frag, new Set(ridMap.keys())), ridMap)
    }
    for (const elXml of cleanContent) chunks.push(remapFragment(elXml))
    const mappedTail = remapFragment(srcTailSect)

    if (i < buffers.length - 1) {
      // 非最后一个源：它的末尾节属性包进段落 pPr 作为分节结束，正文落在该分节之后延续
      if (mappedTail) chunks.push(wrapSectionBreakPara(mappedTail))
      else addNote(`${label}缺少末尾 sectPr，后续正文沿用前一节页面设置`)
    } else {
      finalTailSect = mappedTail || baseTailSect
      if (!mappedTail) addNote(`${label}缺少末尾 sectPr，已用第一个文档的末尾节属性收尾`)
    }
  }

  if (!finalTailSect) finalTailSect = baseTailSect
  const mergedBodyInner = `${chunks.join('')}${finalTailSect}`
  target.write(docPath, baseXml.replace(BODY_RE, (_m, openTag, _inner, closeTag) => `${openTag}${mergedBodyInner}${closeTag}`))

  addNote('脚注/尾注与批注不跨文档搬运；编号列表定义（numbering.xml）不跨文档合并，源列表编号可能丢失或沿用基底编号')
  addNote('图表、SmartArt、OLE 等复杂对象按关系闭包尽力复制，嵌入对象跨文档后不保证全部完整可用')
  return { buffer: await target.save(), notes, sources: buffers.length }
}

/** 找出元素字符串里最后一个 sectPr 标签块（含自闭合），返回 { full, index } 或 null。 */
function lastSectPrBlock(xml) {
  const paired = /<w:sectPr(?:\s[^<>]*?)?>[\s\S]*?<\/w:sectPr>/g
  const selfClose = /<w:sectPr(?:\s[^<>]*?)?\/>/g
  let best = null
  for (const m of xml.matchAll(paired)) best = { full: m[0], index: m.index }
  for (const m of xml.matchAll(selfClose)) {
    if (!best || m.index >= best.index) {
      // 排除成对标签开头被自闭合正则误中的情况：自闭合正则只匹配以 /> 结尾的标签
      best = { full: m[0], index: m.index }
    }
  }
  return best
}

export async function splitDocxBySection(input) {
  const jszip = input.jszip
  const docPath = 'word/document.xml'
  const pkg = await openPackage(input.buffer, jszip)
  requireDocxParts(pkg, '文档')
  const xml = await pkg.read(docPath)
  const bodyMatch = BODY_RE.exec(xml)
  if (!bodyMatch) throw new Error('document.xml 结构异常：找不到 w:body')

  const allElements = splitTopLevelElements(bodyMatch[2])
  const tailIdx = lastSectIndex(allElements)
  const tailSectXml = tailIdx >= 0 ? allElements[tailIdx].xml : ''
  const contentElements = allElements.filter((_e, idx) => idx !== tailIdx).map((e) => e.xml)

  /** @type {Array<{ content: string, sectPr: string }>} */
  const sections = []
  let current = []
  for (const elXml of contentElements) {
    if (/<w:sectPr(?=[\s/>])/.test(elXml)) {
      const block = lastSectPrBlock(elXml)
      if (block) {
        let clean = elXml.slice(0, block.index) + elXml.slice(block.index + block.full.length)
        clean = clean.replace(/<w:pPr>\s*<\/w:pPr>/, '')
        current.push(clean)
        sections.push({ content: current.join(''), sectPr: block.full })
        current = []
        continue
      }
    }
    current.push(elXml)
  }
  if (current.length > 0) {
    sections.push({ content: current.join(''), sectPr: tailSectXml })
  }

  const packageBytes = await pkg.save()
  const rebuild = async (contentXml, sectXml) => {
    const cloneZip = await jszip.loadAsync(packageBytes)
    const nextXml = xml.replace(BODY_RE, (_m, openTag, _inner, closeTag) => `${openTag}${contentXml}${sectXml}${closeTag}`)
    cloneZip.file(docPath, nextXml)
    return /** @type {Buffer} */ (await cloneZip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } }))
  }

  if (sections.length < 2) {
    if (contentElements.length < 2) {
      throw new Error('文档只有一个分节且段落/内容不足 2 个，无法拆分')
    }
    const half = Math.ceil(contentElements.length / 2)
    const first = contentElements.slice(0, half).join('')
    const second = contentElements.slice(half).join('')
    const buffers = [await rebuild(first, tailSectXml), await rebuild(second, tailSectXml)]
    return {
      buffers,
      mode: 'section-fallback',
      notes: ['文档只有一个分节，已按正文内容均分为 2 份（两份沿用原分节页面设置）'],
    }
  }

  const buffers = []
  for (const section of sections) {
    buffers.push(await rebuild(section.content, section.sectPr))
  }
  return { buffers, mode: 'section', notes: [] }
}
