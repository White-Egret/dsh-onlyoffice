// @ts-check
// OOXML 包操作原语：zip 读写、关系（rels）解析与增删、内容类型登记、部件名分配、rId 重映射与闭包复制。
//
// 基础实现移植自 dsh-onlyoffice-bridge（https://github.com/lianghui-cmd/dsh-onlyoffice-bridge）
// lib/ooxml.js（MIT License, Copyright (c) 2026 lianghui-cmd），经本项目修改与扩展：
//   - 内容类型增删按属性解析而非固定属性顺序正则；
//   - splitTopLevelElements 排除带空白的自闭合内层标签与注释/CDATA；
//   - 新增 POSIX 路径换算、未映射 rId 剔除、非连续 rId 发号、内容类型查询与防环闭包复制 copyPartClosure。
//
// 刻意不引入 XML 解析器，只做「定位 + 改写 + 结构校验」，避免序列化整棵树时丢掉 Word/PowerPoint 的命名空间声明。

import path from 'node:path'

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
  fontTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  slide: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
  slideLayout: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout',
  slideMaster: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster',
  notesMaster: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster',
  notesSlide: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide',
  chart: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
}

export const CT = {
  header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  footer: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
  document: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  presentation: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  slide: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
  slideLayout: 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml',
  slideMaster: 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml',
  notesSlide: 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
  notesMaster: 'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
}

const CONTENT_TYPES = '[Content_Types].xml'
const RELS_CT = 'application/vnd.openxmlformats-package.relationships+xml'
const XML_CT = 'application/xml'

const MIME_FALLBACK = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  xml: XML_CT,
  rels: RELS_CT,
}

/** 打开一个 OOXML zip 包。 */
export async function openPackage(buffer, jszip) {
  let zip
  try {
    zip = await jszip.loadAsync(buffer)
  } catch (error) {
    throw new Error(
      `文件不是有效的 Office 文档（zip 结构损坏或不是 OOXML 格式）：${error instanceof Error ? error.message : String(error)}`,
    )
  }
  return {
    zip,
    names() {
      return Object.keys(zip.files).filter((name) => !zip.files[name].dir)
    },
    has(name) {
      const clean = String(name).replace(/^\/+/, '')
      const entry = zip.file(clean)
      return !!entry && !entry.dir
    },
    async read(name) {
      const clean = String(name).replace(/^\/+/, '')
      const entry = zip.file(clean)
      if (!entry) throw new Error(`部件不存在：${clean}`)
      return entry.async('string')
    },
    async readBinary(name) {
      const clean = String(name).replace(/^\/+/, '')
      const entry = zip.file(clean)
      if (!entry) throw new Error(`部件不存在：${clean}`)
      return /** @type {Buffer} */ (await entry.async('nodebuffer'))
    },
    write(name, content) {
      zip.file(String(name).replace(/^\/+/, ''), content)
    },
    remove(name) {
      zip.remove(String(name).replace(/^\/+/, ''))
    },
    async save() {
      return /** @type {Buffer} */ (
        await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } })
      )
    },
  }
}

/** 判断 buffer 是 docx 还是 pptx（按主部件存在性；zip 损坏抛中文错）。 */
export async function detectKind(buffer, jszip) {
  const pkg = await openPackage(buffer, jszip)
  if (pkg.has('word/document.xml')) return 'docx'
  if (pkg.has('ppt/presentation.xml')) return 'pptx'
  return 'unknown'
}

// ---------------------------------------------------------------------------
// 内容类型
// ---------------------------------------------------------------------------

const normPartName = (p) => `/${String(p || '').replace(/^\/+/, '')}`.toLowerCase()

/** 确保 [Content_Types].xml 里登记了某个部件的 Override（属性顺序无关、去重大小写不敏感；写入保留原大小写路径）。 */
export async function ensureOverride(pkg, partName, contentType) {
  if (!pkg.has(CONTENT_TYPES)) return
  const xml = await pkg.read(CONTENT_TYPES)
  const norm = normPartName(partName)
  let exists = false
  for (const m of xml.matchAll(/<Override\b[^>]*>/gi)) {
    if (normPartName(attrOf(m[0], 'PartName')) === norm) { exists = true; break }
  }
  if (exists) return
  const exactPartName = `/${String(partName).replace(/^\/+/, '')}` // zip 部件名大小写敏感，不能用小写路径写 Override！
  const override = `<Override PartName="${escapeAttr(exactPartName)}" ContentType="${escapeAttr(contentType)}"/>`
  if (xml.includes('</Types>')) pkg.write(CONTENT_TYPES, xml.replace('</Types>', `${override}</Types>`))
}

/** 确保登记了某个扩展名的 Default 内容类型。 */
export async function ensureDefaultExtension(pkg, ext, contentType) {
  if (!ext || !contentType || !pkg.has(CONTENT_TYPES)) return
  const xml = await pkg.read(CONTENT_TYPES)
  const want = String(ext).replace(/^\./, '').toLowerCase()
  for (const m of xml.matchAll(/<Default\b[^>]*>/gi)) {
    if (String(attrOf(m[0], 'Extension') || '').toLowerCase() === want) return
  }
  const el = `<Default Extension="${escapeAttr(want)}" ContentType="${escapeAttr(contentType)}"/>`
  pkg.write(CONTENT_TYPES, xml.replace(/(<Types\b[^>]*>)/, `$1${el}`))
}

/** 移除一个或一批部件的 Override 登记（其余 Override 原样保留，属性顺序无关）。 */
export async function removeOverride(pkg, partName) {
  return removeOverrides(pkg, [partName])
}

export async function removeOverrides(pkg, partNames) {
  if (!pkg.has(CONTENT_TYPES)) return
  const drop = new Set([...partNames].map(normPartName))
  if (!drop.size) return
  const xml = await pkg.read(CONTENT_TYPES)
  const cleaned = xml.replace(/<Override\b[^>]*?(?:\/>|>[\s\S]*?<\/Override>)/gi, (tag) => {
    return drop.has(normPartName(attrOf(tag, 'PartName'))) ? '' : tag
  })
  pkg.write(CONTENT_TYPES, cleaned)
}

/** 查询源包某部件的 Override ContentType（找不到返回 undefined）。 */
export function lookupOverrideContentType(contentTypesXml, partName) {
  if (!contentTypesXml || !partName) return undefined
  const want = normPartName(partName)
  for (const m of contentTypesXml.matchAll(/<Override\b[^>]*>/gi)) {
    if (normPartName(attrOf(m[0], 'PartName')) === want) return attrOf(m[0], 'ContentType') || undefined
  }
  return undefined
}

/** 查询源包某扩展名的 Default ContentType（找不到返回 undefined）。 */
export function lookupDefaultContentType(contentTypesXml, ext) {
  if (!contentTypesXml || !ext) return undefined
  const want = String(ext).replace(/^\./, '').toLowerCase()
  for (const m of contentTypesXml.matchAll(/<Default\b[^>]*>/gi)) {
    if (String(attrOf(m[0], 'Extension') || '').toLowerCase() === want) return attrOf(m[0], 'ContentType') || undefined
  }
  return undefined
}

// ---------------------------------------------------------------------------
// 关系（.rels）
// ---------------------------------------------------------------------------

/** 主部件的 rels 路径：word/document.xml → word/_rels/document.xml.rels */
export function relsPathFor(partPath) {
  const clean = String(partPath).replace(/^\/+/, '')
  const slash = clean.lastIndexOf('/')
  const dir = slash >= 0 ? clean.slice(0, slash) : ''
  const file = slash >= 0 ? clean.slice(slash + 1) : clean
  return dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`
}

/** 解码 XML 属性实体（与 escapeAttr 互逆，避免 rels 读出再写回时把 &amp; 二次转义成 &amp;amp;）。 */
export function decodeXmlEntities(value) {
  return String(value ?? '').replace(/&(?:amp|lt|gt|quot|apos|#x[0-9a-fA-F]+|#\d+);/g, (whole) => {
    if (whole === '&amp;') return '&'
    if (whole === '&lt;') return '<'
    if (whole === '&gt;') return '>'
    if (whole === '&quot;') return '"'
    if (whole === '&apos;') return "'"
    const num = whole.startsWith('&#x') || whole.startsWith('&#X') ? parseInt(whole.slice(3, -1), 16) : parseInt(whole.slice(2, -1), 10)
    return Number.isFinite(num) && num > 0 && num <= 0x10ffff ? String.fromCodePoint(num) : whole
  })
}

/** 解析 rels 里的条目（属性顺序与引号风格无关；属性值已解码 XML 实体，传给 appendRel 时会再转义一次）。 */
export function parseRels(relsXml) {
  /** @type {Array<{ id: string, type: string, target: string, external: boolean }>} */
  const out = []
  if (!relsXml) return out
  const pattern = /<Relationship\b[^>]*?(?:\/>|>[\s\S]*?<\/Relationship>)/gi
  for (const m of relsXml.matchAll(pattern)) {
    const tag = m[0]
    const id = attrOf(tag, 'Id')
    const type = attrOf(tag, 'Type') || ''
    const target = attrOf(tag, 'Target') || ''
    const mode = attrOf(tag, 'TargetMode')
    if (!id) continue
    out.push({ id: decodeXmlEntities(id), type: decodeXmlEntities(type), target: decodeXmlEntities(target), external: mode === 'External' })
  }
  return out
}

export function appendRel(relsXml, rel) {
  const element =
    `<Relationship Id="${escapeAttr(rel.id)}" Type="${escapeAttr(rel.type)}" Target="${escapeAttr(rel.target)}"` +
    `${rel.external ? ' TargetMode="External"' : ''}/>`
  if (relsXml && /<\/Relationships>/.test(relsXml)) {
    return relsXml.replace('</Relationships>', `${element}</Relationships>`)
  }
  return emptyRels().replace('</Relationships>', `${element}</Relationships>`)
}

export function nextRelId(rels) {
  let max = 0
  for (const rel of rels || []) {
    const match = /(?:^|[^A-Za-z0-9])rId(\d+)$/.exec(rel.id) || /rId(\d+)/.exec(rel.id)
    if (match) max = Math.max(max, Number(match[1]))
  }
  return `rId${max + 1}`
}

/** 生成一个不撞已有 Id（含非数字 Id）的发号器：alloc() 每次返回未占用的新 rId 并占用它。 */
export function makeRelIdAllocator(existing) {
  const used = new Set()
  let max = 0
  for (const item of existing || []) {
    const id = typeof item === 'string' ? item : item.id
    used.add(id)
    const m = /rId(\d+)/.exec(String(id))
    if (m) max = Math.max(max, Number(m[1]))
  }
  return () => {
    let candidate = ''
    do {
      max += 1
      candidate = `rId${max}`
    } while (used.has(candidate))
    used.add(candidate)
    return candidate
  }
}

export function emptyRels() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
}

export async function readRels(pkg, partPath) {
  const p = relsPathFor(partPath)
  if (!pkg.has(p)) return { path: p, xml: emptyRels(), entries: [] }
  const xml = await pkg.read(p)
  return { path: p, xml, entries: parseRels(xml) }
}

// ---------------------------------------------------------------------------
// 部件名分配
// ---------------------------------------------------------------------------

export function allocPartName(pkg, dir, base, ext) {
  const existing = new Set(pkg.names())
  for (let index = 1; index < 99999; index += 1) {
    const candidate = `${dir}/${base}${index}.${ext}`
    if (!existing.has(candidate)) return candidate
  }
  throw new Error(`无法分配部件名：${dir}/${base}*.${ext}`)
}

/** 在 usedSet 中分配 `${dir}/${baseStem}<n>.${ext}`（从现有最大序号+1起，避开所有已占用路径并加入 usedSet）。 */
export function allocNumberedPart(usedSet, dir, baseStem, ext) {
  const prefix = dir ? `${dir}/` : ''
  const escPrefix = escapeRe(prefix)
  const escStem = escapeRe(baseStem)
  const escExt = escapeRe(ext)
  const re = new RegExp(`^${escPrefix}${escStem}(\\d+)\\.${escExt}$`, 'i')
  let max = 0
  for (const name of usedSet) {
    const m = re.exec(String(name).replace(/^\/+/, ''))
    if (m) max = Math.max(max, Number(m[1]))
  }
  let n = max + 1
  let candidate = `${prefix}${baseStem}${n}.${ext}`
  while (usedSet.has(candidate)) {
    n += 1
    candidate = `${prefix}${baseStem}${n}.${ext}`
  }
  usedSet.add(candidate)
  return candidate
}

// ---------------------------------------------------------------------------
// 小工具与 XML 片段处理
// ---------------------------------------------------------------------------

export function attrOf(attrsOrTag, name) {
  if (!attrsOrTag) return undefined
  const pattern = new RegExp(`(?:^|[\\s<])${escapeRe(name)}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`)
  const match = pattern.exec(String(attrsOrTag))
  if (!match) return undefined
  return match[1] !== undefined ? match[1] : match[2]
}

export function escapeAttr(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** 转义 XML 文本节点，并剔除 XML 1.0 非法控制字符（否则 Word 会报文件损坏）。 */
export function escapeXmlText(value) {
  return String(value ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

export function escapeRe(value) {
  return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

/**
 * 把 XML 片段按顶层元素切成数组（保留原切片字符串）。
 * 正确处理：带引号属性值里的 '>'、自闭合标签（含 `<w:p />` 这类名字后带空格的自闭合）、XML 声明、注释、CDATA。
 * 返回 [{ xml, tag }]，按原先后顺序。
 */
export function splitTopLevelElements(bodyXml) {
  const s = String(bodyXml || '')
  const out = []
  let index = 0
  const skipSpecial = (pos) => {
    if (s.startsWith('<!--', pos)) {
      const end = s.indexOf('-->', pos + 4)
      return end < 0 ? s.length : end + 3
    }
    if (s.startsWith('<![CDATA[', pos)) {
      const end = s.indexOf(']]>', pos + 9)
      return end < 0 ? s.length : end + 3
    }
    if (s.startsWith('<?', pos)) {
      const end = s.indexOf('?>', pos + 2)
      return end < 0 ? s.length : end + 2
    }
    if (s.startsWith('<!', pos)) {
      const end = s.indexOf('>', pos + 2)
      return end < 0 ? s.length : end + 1
    }
    return -1
  }

  /** 从 pos（指向 '<'）找到未在引号内的 '>' 后的位置；同时返回是否自闭合。 */
  const scanTagEnd = (pos) => {
    let quote = ''
    for (let i = pos + 1; i < s.length; i += 1) {
      const ch = s[i]
      if (quote) {
        if (ch === quote) quote = ''
      } else if (ch === '"' || ch === "'") {
        quote = ch
      } else if (ch === '>') {
        let j = i - 1
        while (j > pos && /\s/.test(s[j])) j -= 1
        return { end: i + 1, selfClosing: s[j] === '/' }
      }
    }
    return { end: s.length, selfClosing: false }
  }

  while (index < s.length) {
    const lt = s.indexOf('<', index)
    if (lt < 0) break
    index = lt
    const sp = skipSpecial(index)
    if (sp >= 0) { index = sp; continue }
    if (s[index + 1] === '/') {
      const nextGt = s.indexOf('>', index)
      index = nextGt < 0 ? s.length : nextGt + 1
      continue
    }
    const nameMatch = /^<([A-Za-z_][\w:.-]*)/.exec(s.slice(index))
    if (!nameMatch) { index += 1; continue }
    const tag = nameMatch[1]
    const start = index
    const openInfo = scanTagEnd(start)
    if (openInfo.selfClosing) {
      out.push({ xml: s.slice(start, openInfo.end), tag })
      index = openInfo.end
      continue
    }
    // 配对查找闭合标签（忽略注释/CDATA/指令与自闭合的同名标签）
    const pattern = new RegExp(
      `<!--[\\s\\S]*?-->|<!\\[CDATA\\[[\\s\\S]*?\\]\\]>|<\\?[\\s\\S]*?\\?>|</[A-Za-z_][\\w:.-]*\\s*>|<${escapeRe(tag)}(?=[\\s/>])(?:"[^"]*"|'[^']*'|[^'">])*>`,
      'g',
    )
    pattern.lastIndex = openInfo.end
    let depth = 1
    let end = -1
    let match
    while ((match = pattern.exec(s)) !== null) {
      const tok = match[0]
      if (tok.startsWith('<!--') || tok.startsWith('<![') || tok.startsWith('<?')) continue
      if (tok.startsWith('</')) {
        if (tok.slice(2, -1).trim() === tag) depth -= 1
      } else if (!/\/\s*>$/.test(tok)) {
        depth += 1
      }
      if (depth === 0) { end = pattern.lastIndex; break }
    }
    if (end < 0) end = s.length
    out.push({ xml: s.slice(start, end), tag })
    index = end
  }
  return out
}

export function hasNoteReferences(xml) {
  return /<w:footnoteReference|<w:endnoteReference/.test(xml || '')
}

const REL_ID_ATTR_RE = /(\s(?:r:id|r:embed|r:link|o:relid)\s*=\s*)(["'])([^"']*)\2/g

/** 重写 XML 里引用的 rId 映射（只改 map 里有的；单双引号与原引号保留）。 */
export function remapRelIds(xml, map) {
  if (!map || !map.size) return xml
  return String(xml).replace(REL_ID_ATTR_RE, (whole, prefix, quote, id) => {
    return map.has(id) ? `${prefix}${quote}${map.get(id)}${quote}` : whole
  })
}

/** 删除值不在 validIds（源侧有效 rId 集合）内的关系属性（连同前导空白一起删干净）。在 remapRelIds 之前调用。 */
export function stripUnmappedRelIds(xml, validIds) {
  return String(xml).replace(REL_ID_ATTR_RE, (whole, _prefix, _quote, id) => (validIds.has(id) ? whole : ''))
}

export function extractRelIds(xml) {
  const out = new Set()
  const re = /(?:r:id|r:embed|r:link|o:relid)\s*=\s*(?:"([^"]*)"|'([^']*)')/g
  for (const m of String(xml || '').matchAll(re)) out.add(m[1] !== undefined ? m[1] : m[2])
  return out
}

// ---------------------------------------------------------------------------
// POSIX 包内路径换算（不要用 Windows path.join / resolve）
// ---------------------------------------------------------------------------

export function resolvePartPath(fromPart, target) {
  const t = String(target || '').trim().replace(/\\/g, '/')
  if (!t) return ''
  if (t.startsWith('/')) return t.replace(/^\/+/, '')
  const baseDir = path.posix.dirname(String(fromPart).replace(/^\/+/, ''))
  return path.posix.normalize(path.posix.join(baseDir === '.' ? '' : baseDir, t))
}

export function relativeTarget(fromPart, toPart) {
  const fromDir = path.posix.dirname(String(fromPart).replace(/^\/+/, ''))
  const to = String(toPart).replace(/^\/+/, '')
  const rel = path.posix.relative(fromDir === '.' ? '' : fromDir, to)
  return rel || path.posix.basename(to)
}

// ---------------------------------------------------------------------------
// 通用防环闭包复制（slide→layout→master→layout 等成环引用安全）
// ---------------------------------------------------------------------------

/**
 * 把一个部件及其非跳过关系的闭包复制到 target 包（重新分配部件名与新 rels 内的顺序 rId、改写 XML 的 rId、登记内容类型）。
 * @param {{
 *   target: any, source: any, sourcePart: string,
 *   usedNames: Set<string>, cache: Map<string, { sourcePart:string, newPart:string, contentType:string|null }>,
 *   skipRel?: (rel:{id:string,type:string,target:string,external:boolean}) => boolean,
 *   notes?: string[], notesLabel?: string, onCopiedPart?: (entry:{sourcePart:string,newPart:string,contentType:string|null}) => void,
 * }} input
 */
export async function copyPartClosure(input) {
  const { target, source, usedNames, cache } = input
  const sourcePart = String(input.sourcePart).replace(/^\/+/, '')
  if (cache.has(sourcePart)) return cache.get(sourcePart)
  if (!source.has(sourcePart)) throw new Error(`源包缺少要复制的部件：${sourcePart}`)

  // 1) 先分配目标部件名并占位（防环关键：递归子部件之前必须已在 cache 里）
  const dir = path.posix.dirname(sourcePart)
  const cleanDir = dir === '.' ? '' : dir
  const base = path.posix.basename(sourcePart)
  const dot = base.lastIndexOf('.')
  const ext = dot > 0 ? base.slice(dot + 1).toLowerCase() : 'bin'
  const stemRaw = dot > 0 ? base.slice(0, dot) : base
  const stemPrefix = stemRaw.replace(/\d+$/, '') || stemRaw
  const newPart = allocNumberedPart(usedNames, cleanDir, stemPrefix, ext)

  const sourceCtXml = source.has(CONTENT_TYPES) ? await source.read(CONTENT_TYPES) : ''
  const entry = { sourcePart, newPart, contentType: null }
  cache.set(sourcePart, entry)

  // 2) 复制子关系闭包，构造该部件自己的新 rels（全新 rId1..rIdN 顺序，不撞号）
  const srcRels = await readRels(source, sourcePart)
  let newRelsXml = emptyRels()
  /** @type {Map<string, string>} */
  const ridMap = new Map()
  let hasRel = false
  for (const rel of srcRels.entries) {
    if (input.skipRel && input.skipRel(rel)) continue
    if (rel.external) {
      const newChildRid = `rId${ridMap.size + 1}`
      newRelsXml = appendRel(newRelsXml, { id: newChildRid, type: rel.type, target: rel.target, external: true })
      ridMap.set(rel.id, newChildRid)
      hasRel = true
      continue
    }
    const childSourcePart = resolvePartPath(sourcePart, rel.target)
    if (!childSourcePart || childSourcePart.startsWith('..') || !source.has(childSourcePart)) {
      if (input.notes) {
        const label = input.notesLabel ? `${input.notesLabel}：` : ''
        const msg = `${label}部件 ${sourcePart} 的关系 ${rel.id} 指向缺失部件（${rel.target}），已跳过该关系引用`
        if (!input.notes.includes(msg)) input.notes.push(msg)
      }
      continue
    }
    const child = await copyPartClosure({ ...input, sourcePart: childSourcePart })
    const newChildRid = `rId${ridMap.size + 1}`
    newRelsXml = appendRel(newRelsXml, {
      id: newChildRid,
      type: rel.type,
      target: relativeTarget(newPart, child.newPart),
      external: false,
    })
    ridMap.set(rel.id, newChildRid)
    hasRel = true
  }

  // 3) 写部件内容（先按源侧有效 rId 集合剔除未映射引用，再重映射）
  if (ext === 'xml') {
    const xml = await source.read(sourcePart)
    const clean = stripUnmappedRelIds(xml, new Set(ridMap.keys()))
    target.write(newPart, remapRelIds(clean, ridMap))
  } else {
    target.write(newPart, await source.readBinary(sourcePart))
  }
  if (source.has(relsPathFor(sourcePart)) || hasRel) {
    target.write(relsPathFor(newPart), newRelsXml)
  }

  // 4) 内容类型登记
  await ensureDefaultExtension(target, 'rels', RELS_CT)
  if (ext === 'xml') {
    await ensureDefaultExtension(target, 'xml', lookupDefaultContentType(sourceCtXml, 'xml') || XML_CT)
    const ct = lookupOverrideContentType(sourceCtXml, sourcePart)
    if (ct) {
      await ensureOverride(target, `/${newPart}`, ct)
      entry.contentType = ct
    }
  } else if (ext !== 'rels') {
    const ct = lookupDefaultContentType(sourceCtXml, ext) || MIME_FALLBACK[ext]
    if (ct) {
      await ensureDefaultExtension(target, ext, ct)
      entry.contentType = ct
    }
  }

  if (input.onCopiedPart) input.onCopiedPart(entry)
  return entry
}
