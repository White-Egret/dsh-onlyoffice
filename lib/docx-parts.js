// @ts-check
// Word：设置页眉页脚（部件级 OOXML 改写，保留原有样式、分节与页边距）。
//
// 移植自 dsh-onlyoffice-bridge（https://github.com/lianghui-cmd/dsh-onlyoffice-bridge）
// lib/layout.js 的 setHeaderFooter（MIT License, Copyright (c) 2026 lianghui-cmd），经本项目修正：
//   - 修复参考实现 rid 恒为 '' 导致输出 r:id="undefined" 的缺陷；
//   - 兼容自闭合 <w:sectPr/>、default 引用属性乱序及省略 w:type（默认为 default）的情况；
//   - titlePg 按 CT_SectPr schema 顺序插入（pgSz/pgMar/cols 之后、docGrid 等之前），不放到 sectPr 开头；
//   - differentFirstPage 区分 true / false / 未传三态；即使设置了 default 也不动保留的 even 引用。

import {
  CT,
  REL,
  allocPartName,
  appendRel,
  attrOf,
  ensureOverride,
  escapeXmlText,
  makeRelIdAllocator,
  openPackage,
  readRels,
  relativeTarget,
} from './ooxml.js'

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function buildHeaderXml(text) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}">` +
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r></w:p>` +
    '</w:hdr>'
}

function buildFooterXml(footerText, pageNumber) {
  const parts = []
  if (typeof footerText === 'string' && footerText.trim() !== '') {
    parts.push(`<w:r><w:t xml:space="preserve">${escapeXmlText(footerText)}</w:t></w:r>`)
  }
  if (pageNumber) {
    if (footerText && footerText.trim() !== '') parts.push('<w:r><w:t xml:space="preserve">  </w:t></w:r>')
    parts.push('<w:r><w:t xml:space="preserve">第 </w:t></w:r>')
    parts.push('<w:r><w:fldChar w:fldCharType="begin"/></w:r>')
    parts.push('<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>')
    parts.push('<w:r><w:fldChar w:fldCharType="separate"/></w:r>')
    parts.push('<w:r><w:t>1</w:t></w:r>')
    parts.push('<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    parts.push('<w:r><w:t xml:space="preserve"> 页</w:t></w:r>')
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}">` +
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${parts.join('')}</w:p></w:ftr>`
}

function buildBlankXml(tag) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:${tag} xmlns:w="${W_NS}" xmlns:r="${R_NS}">` +
    '<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>' +
    `</w:${tag}>`
}

/** 从字符串中移除指定标签（<w:xxx .../> 或成对形式）。 */
function removeTags(xml, tagLocalName) {
  const re = new RegExp(`<w:${tagLocalName}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/w:${tagLocalName}>)`, 'g')
  return String(xml).replace(re, '')
}

function extractTags(xml, tagLocalName) {
  const re = new RegExp(`<w:${tagLocalName}\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/w:${tagLocalName}>)`, 'g')
  return [...String(xml).matchAll(re)].map((m) => m[0])
}

function refType(tag) {
  const t = attrOf(tag, 'w:type') ?? attrOf(tag, 'type')
  return t === undefined || t === '' ? 'default' : t
}

/** titlePg 在 CT_SectPr 中位于 cols/vAlign/noEndnote 之后、textDirection/bidi/rtlGutter/docGrid/printerSettings/sectPrChange 之前。 */
function insertTitlePg(inner) {
  const later = /<w:(?:textDirection|bidi|rtlGutter|docGrid|printerSettings|sectPrChange)(?=[\s/>])/.exec(inner)
  if (later) return inner.slice(0, later.index) + '<w:titlePg/>' + inner.slice(later.index)
  return `${inner}<w:titlePg/>`
}

export async function setHeaderFooter(input) {
  const { headerText, footerText } = input
  for (const [label, v] of [['header/headerText', headerText], ['footer/footerText', footerText]]) {
    if (v !== undefined && v !== null && typeof v !== 'string') throw new Error(`${label} 必须是字符串`)
    if (typeof v === 'string' && v.length > 10000) throw new Error(`${label} 文本过长（最多 10000 字符）`)
  }
  for (const [label, v] of [['pageNumber/enablePageNumber', input.enablePageNumber], ['differentFirstPage', input.differentFirstPage]]) {
    if (v !== undefined && v !== null && typeof v !== 'boolean') throw new Error(`${label} 必须是布尔值（true/false）`)
  }

  const hasHeaderText = typeof headerText === 'string' && headerText.trim() !== ''
  const hasFooterText = typeof footerText === 'string' && footerText.trim() !== ''
  const wantPageNumber = Boolean(input.enablePageNumber)
  if (!hasHeaderText && !hasFooterText && !wantPageNumber) {
    throw new Error('至少要设置 header / footer / pageNumber 其中一项（非空页眉、页脚文字或开启页码）')
  }

  const dfp = input.differentFirstPage
  const isDfpTrue = dfp === true
  const isDfpFalse = dfp === false

  const pkg = await openPackage(input.buffer, input.jszip)
  const docPath = 'word/document.xml'
  if (!pkg.has(docPath)) throw new Error('不是有效的 docx：缺少 word/document.xml')
  if (!pkg.has('[Content_Types].xml')) throw new Error('不是有效的 docx：缺少 [Content_Types].xml')
  let xml = await pkg.read(docPath)

  const rels = await readRels(pkg, docPath)
  let relsXml = rels.xml
  const allocRelId = makeRelIdAllocator(rels.entries)

  const installPart = async (kind, fullXml) => {
    const partName = allocPartName(pkg, 'word', kind, 'xml')
    pkg.write(partName, fullXml)
    await ensureOverride(pkg, `/${partName}`, kind === 'header' ? CT.header : CT.footer)
    const id = allocRelId()
    relsXml = appendRel(relsXml, {
      id,
      type: kind === 'header' ? REL.header : REL.footer,
      target: relativeTarget(docPath, partName),
    })
    return id
  }

  const defaultHeaderRid = hasHeaderText ? await installPart('header', buildHeaderXml(headerText)) : ''
  const defaultFooterRid = (hasFooterText || wantPageNumber) ? await installPart('footer', buildFooterXml(footerText, wantPageNumber)) : ''
  const firstHeaderRid = isDfpTrue ? await installPart('header', buildBlankXml('hdr')) : ''
  const firstFooterRid = isDfpTrue ? await installPart('footer', buildBlankXml('ftr')) : ''
  if (relsXml !== rels.xml) pkg.write(rels.path, relsXml)

  // 单个组合正则同时匹配 <w:sectPr .../>（含带空格自闭合）与 <w:sectPr ...>...</w:sectPr>，不匹配 <w:sectPrChange>
  const sectRe = /<w:sectPr(?<attrs>(?:\s[^<>]*?)?)(?:\/>|>(?<body>[\s\S]*?)<\/w:sectPr>)/g
  let sections = 0
  const rewriteOneSect = (attrsRaw, innerRaw) => {
    sections += 1
    const attrs = (attrsRaw || '').trim()
    let inner = innerRaw || ''
    const hTags = extractTags(inner, 'headerReference')
    const fTags = extractTags(inner, 'footerReference')
    inner = removeTags(inner, 'headerReference')
    inner = removeTags(inner, 'footerReference')

    const isType = (t) => (tag) => refType(tag) === t
    const hDefault = defaultHeaderRid
      ? [`<w:headerReference w:type="default" r:id="${defaultHeaderRid}"/>`]
      : hTags.filter(isType('default'))
    const fDefault = defaultFooterRid
      ? [`<w:footerReference w:type="default" r:id="${defaultFooterRid}"/>`]
      : fTags.filter(isType('default'))
    const hEven = hTags.filter(isType('even'))
    const fEven = fTags.filter(isType('even'))
    const hFirst = isDfpTrue
      ? [`<w:headerReference w:type="first" r:id="${firstHeaderRid}"/>`]
      : hTags.filter(isType('first'))
    const fFirst = isDfpTrue
      ? [`<w:footerReference w:type="first" r:id="${firstFooterRid}"/>`]
      : fTags.filter(isType('first'))

    // header/footer 引用都属于 EG_HdrFtrReferences，统一放在 sectPr 最前（pgSz 等之前）
    const refsBlock = [...hDefault, ...hFirst, ...hEven, ...fDefault, ...fFirst, ...fEven].join('')

    if (isDfpTrue || isDfpFalse) inner = removeTags(inner, 'titlePg')
    if (isDfpTrue) inner = insertTitlePg(inner)
    return `<w:sectPr${attrs ? ` ${attrs}` : ''}>${refsBlock}${inner}</w:sectPr>`
  }

  xml = xml.replace(sectRe, (_whole, attrs, body) => rewriteOneSect(attrs, body || ''))

  if (!sections) throw new Error('不是有效的 docx：word/document.xml 的 w:body 中没有 w:sectPr')
  pkg.write(docPath, xml)

  return {
    buffer: await pkg.save(),
    sections,
    hasHeader: Boolean(defaultHeaderRid),
    hasFooter: Boolean(defaultFooterRid),
    pageNumber: wantPageNumber,
    differentFirstPage: Boolean(input.differentFirstPage),
  }
}
