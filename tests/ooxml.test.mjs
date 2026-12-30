// dsh-OnlyOffice 1.2.0 Step 5 动态测试 —— 三个离线 OOXML 工具（纯 Node + 内置 jszip，零外部依赖）
//
// 测试缝：真实 apply() 起的桥接（docserverUrl 默认不可达 http://127.0.0.1:1）→ 注册出的工具 spec.execute。
// jszip 经生产 lib/optional-deps.js 的 loadZip() 获取，用于现场生成最小 OOXML 夹具并重新打开输出 zip 断言。
// 不依赖 Python、不依赖真实 Document Server、不联网。文件全在 tests/.tmp-step4 下按用例自建自删。

import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import { after, describe, test } from 'node:test'

import { loadZip } from '../lib/optional-deps.js'
import { parseRels, relsPathFor, resolvePartPath } from '../lib/ooxml.js'
import { docIdOf, listSnapshots } from '../lib/snapshots.js'
import {
  finalizeTestEnvironment,
  makeTempRoot,
  removeTempRoot,
  sleep,
  startOfficeBridge,
} from './helpers/fake-ctx.mjs'
import { startFakeDs } from './helpers/fake-ds.mjs'

const SECRET = 'step5-ooxml-secret'

// 已用 Pillow 验证过的 1x1 PNG（70 字节）
const PNG_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const PNG_BYTES = Buffer.from(PNG_B64, 'base64')

const SORTED_15_TOOLS = [
  'office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status',
  'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot',
  'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc',
  'office_status', 'office_unlock',
]

// 即使单独 `node tests/ooxml.test.mjs` 运行也清隔离 DSH_HOME 与临时目录（Windows NTFS 删除挂起偶发延迟，重试几次）
after(async () => {
  let lastErr
  for (let i = 0; i < 5; i += 1) {
    try { await finalizeTestEnvironment(); return } catch (e) { lastErr = e; await sleep(150) }
  }
  throw lastErr
})

// ---------------------------------------------------------------------------
// 断言与通用 OOXML 图检查
// ---------------------------------------------------------------------------

const sha256 = (buf) => createHash('sha256').update(buf).digest('hex')

function escapeXml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

/** 检查整个 zip：非 External 关系目标部件存在；所有 XML 里的 r:id/r:embed/r:link 都在其 rels 里；Override 有效且不重复。 */
async function assertPackageConsistent(J, buffer, label = 'package') {
  const zip = await J.loadAsync(buffer)
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir)

  // [Content_Types].xml
  const ctEntry = zip.file('[Content_Types].xml')
  assert.ok(ctEntry, `${label}: 缺 [Content_Types].xml`)
  const ctXml = await ctEntry.async('string')
  const overrides = new Set()
  for (const m of ctXml.matchAll(/<Override\b[^>]*>/g)) {
    const pn = /PartName="([^"]+)"/.exec(m[0])?.[1]
    assert.ok(pn && pn.startsWith('/'), `${label}: Override 缺 PartName: ${m[0]}`)
    const key = pn.toLowerCase()
    assert.ok(!overrides.has(key), `${label}: Override 重复 ${pn}`)
    overrides.add(key)
    assert.ok(zip.file(pn.slice(1)), `${label}: Override 指向不存在的部件 ${pn}`)
  }
  const defaults = new Set()
  for (const m of ctXml.matchAll(/<Default\b[^>]*>/g)) {
    const ext = /Extension="([^"]+)"/.exec(m[0])?.[1]?.toLowerCase()
    assert.ok(ext && !defaults.has(ext), `${label}: Default 扩展名重复或缺失 ${ext}`)
    defaults.add(ext)
  }

  // 每个非 External 的 Relationship Target 都解析到存在的部件
  for (const relsName of names.filter((n) => n.endsWith('.rels'))) {
    const xml = await zip.file(relsName).async('string')
    // rels 路径反推源部件目录：a/b/_rels/c.xml.rels → 源部件 a/b/c.xml，基准目录 a/b
    let baseDir = ''
    if (relsName !== '_rels/.rels') {
      const idx = relsName.lastIndexOf('/_rels/')
      assert.ok(idx > 0, `${label}: 异常 rels 路径 ${relsName}`)
      baseDir = relsName.slice(0, idx)
    }
    for (const rel of parseRels(xml)) {
      if (rel.external) continue
      const targetPart = rel.target.startsWith('/')
        ? rel.target.replace(/^\/+/, '')
        : resolvePartPath(`${baseDir}/_part.xml`, rel.target)
      assert.ok(zip.file(targetPart), `${label}: rels ${relsName} 的 Target=${rel.target} 解析为 ${targetPart} 但 zip 内不存在`)
    }
  }

  // 每个 XML 里的关系属性 r:id / r:embed / r:link 都必须在本部件的 rels 里存在
  for (const xmlName of names.filter((n) => n.endsWith('.xml') && n !== '[Content_Types].xml')) {
    const xml = await zip.file(xmlName).async('string')
    const rids = new Set()
    for (const m of xml.matchAll(/\s(?:r:id|r:embed|r:link)="([^"]+)"/g)) rids.add(m[1])
    if (!rids.size) continue
    const relsName = relsPathFor(xmlName)
    const relsEntry = zip.file(relsName)
    assert.ok(relsEntry, `${label}: ${xmlName} 引用了 rId（${[...rids].join(',')}）但没有 rels 文件`)
    const relIds = new Set(parseRels(await relsEntry.async('string')).map((r) => r.id))
    for (const rid of rids) {
      assert.ok(relIds.has(rid), `${label}: 悬空 rId！${xmlName} 引用了 ${rid}，但 ${relsName} 里没有这个 Id（或指向 undefined）`)
    }
  }
  return { zip, names, overrides, defaults }
}

const readXml = async (zip, name) => {
  const f = zip.file(name)
  assert.ok(f, `zip 内应存在部件 ${name}`)
  return f.async('string')
}

const sectPrCount = (xml) => (xml.match(/<w:sectPr(?=[\s/>])/g) || []).length
const sldIdTags = (xml) => [...xml.matchAll(/<p:sldId\b[^>]*>/g)].map((m) => m[0])
const slidePartsInZip = (zip) => Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide[^/]*\.xml$/.test(n) && !zip.files[n].dir)
const notesPartsInZip = (zip) => Object.keys(zip.files).filter((n) => /^ppt\/notesSlides\/notesSlide[^/]*\.xml$/.test(n) && !zip.files[n].dir)

function listTree(rootDir) {
  const out = []
  const walk = (dir, relBase) => {
    if (!fs.existsSync(dir)) return
    for (const e of fs.readdirSync(dir, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      const rel = relBase ? `${relBase}/${e.name}` : e.name
      if (rel.startsWith('settings/') || rel.startsWith('settings\\')) continue // 桥接自身日志/会话不算工具输出
      out.push(rel + (e.isDirectory() ? '/' : ''))
      if (e.isDirectory()) walk(path.join(dir, e.name), rel)
    }
  }
  walk(rootDir, '')
  return out.sort()
}

// ---------------------------------------------------------------------------
// docx 夹具
// ---------------------------------------------------------------------------

/**
 * 生成最小但结构合法的 docx（含 [Content_Types]、_rels/.rels、styles、header/footer 部件与 rels、可选图片与超链接）。
 * opts.sections: [{ paras: string[], headerText?, footerText?, firstHeaderText?, evenHeaderText?, omitTypeOnDefault?, swapAttrs?, marginLeft?, selfClosing? }]
 * opts.lastSectSelfClosing: body 末尾 sectPr 写成 <w:sectPr/>
 */
async function makeDocx(J, opts = {}) {
  const secs = opts.sections || [{ paras: ['默认段落'] }]
  const z = new J()
  const docRels = [{ id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', target: 'styles.xml' }]
  const overrides = ['<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>']
  const defaults = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>', '<Default Extension="xml" ContentType="application/xml"/>']

  let hSeq = 1, fSeq = 1
  let relSeq = 10 // 非连续起始，避免“恰好 rId1/rId2”掩盖重映射问题
  let mediaSeq = 1

  const addHfPart = (kind, text) => {
    const n = kind === 'header' ? hSeq++ : fSeq++
    const part = `word/${kind}${n}.xml`
    const tag = kind === 'header' ? 'hdr' : 'ftr'
    z.file(part, `<?xml version="1.0" encoding="UTF-8"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>${escapeXml(text)}</w:t></w:r></w:p></w:${tag}>`)
    overrides.push(`<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`)
    const id = `rId${relSeq++ * 3}`
    docRels.push({ id, type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`, target: `${kind}${n}.xml` })
    return id
  }

  const buildSectInner = (s) => {
    const parts = []
    const refTag = (kind, type, id) => {
      const tAttr = type === 'default' && s.omitTypeOnDefault ? '' : ` w:type="${type}"`
      return s.swapAttrs
        ? `<w:${kind}Reference r:id="${id}"${tAttr}/>`
        : `<w:${kind}Reference${tAttr} r:id="${id}"/>`
    }
    if (s.headerText) parts.push(refTag('header', 'default', addHfPart('header', s.headerText)))
    if (s.firstHeaderText) parts.push(refTag('header', 'first', addHfPart('header', s.firstHeaderText)))
    if (s.evenHeaderText) parts.push(refTag('header', 'even', addHfPart('header', s.evenHeaderText)))
    if (s.footerText) parts.push(refTag('footer', 'default', addHfPart('footer', s.footerText)))
    if (s.includeTitlePg) parts.push('<w:titlePg/>')
    parts.push(`<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="${s.marginLeft || 1440}" w:right="1440" w:top="1440" w:bottom="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/>`)
    return parts.join('')
  }

  const paraXml = (text, pPrInner = '') => {
    if (typeof text === 'object' && text.raw) return text.raw
    const pPr = pPrInner ? `<w:pPr>${pPrInner}</w:pPr>` : ''
    return `<w:p>${pPr}<w:r><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`
  }

  const bodyParts = []
  for (let i = 0; i < secs.length; i += 1) {
    const s = secs[i]
    const isLast = i === secs.length - 1
    for (let j = 0; j < (s.paras || []).length; j += 1) {
      const text = s.paras[j]
      const isBreakPara = !isLast && j === (s.paras.length - 1)
      bodyParts.push(paraXml(text, isBreakPara ? `<w:sectPr>${buildSectInner(s)}</w:sectPr>` : ''))
    }
    for (const extra of s.extraXml || []) bodyParts.push(extra)
    if (isLast) {
      if (opts.lastSectSelfClosing) {
        bodyParts.push(`<w:sectPr w:rsidR="00ABCDEF"/>`)
      } else {
        bodyParts.push(`<w:sectPr>${buildSectInner(s)}</w:sectPr>`)
      }
    }
  }

  if (opts.bodyInner) bodyParts.length = 0, bodyParts.push(opts.bodyInner)

  if (opts.withImage) {
    const mediaName = `word/media/image${mediaSeq++}.png`
    z.file(mediaName, PNG_BYTES)
    defaults.push('<Default Extension="png" ContentType="image/png"/>')
    const imgRelId = 'rId5'
    docRels.push({ id: imgRelId, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: 'media/image1.png' })
    const drawingPara = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="${imgRelId}"/></pic:blipFill><pic:spPr><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    bodyParts.splice(1, 0, drawingPara)
  }

  if (opts.hyperlinkUrl) {
    const hlId = 'rId20'
    docRels.push({ id: hlId, type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', target: opts.hyperlinkUrl, external: true })
    bodyParts.push(`<w:p><w:hyperlink r:id="${hlId}"><w:r><w:t>LINK-TEXT</w:t></w:r></w:hyperlink></w:p>`)
  }

  z.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults.join('')}${overrides.join('')}</Types>`)
  z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  z.file('word/styles.xml', '<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>')
  z.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyParts.join('')}</w:body></w:document>`)
  z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    docRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('') +
    '</Relationships>')
  return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

// ---------------------------------------------------------------------------
// pptx 夹具（支持部件文件名顺序与 sldIdLst 页序不一致、layout↔master 循环、图片与备注页）
// ---------------------------------------------------------------------------

/**
 * opts.slideParts: [{ partName: 'slide1.xml', text, layout?: 1|2, notesText?, image?: bool }]
 * opts.order: slideParts 下标数组，决定 p:sldIdLst 顺序（默认 [0,1,...]）
 */
async function makePptx(J, opts = {}) {
  const slideDefs = opts.slideParts || [{ partName: 'slide1.xml', text: 'P1' }]
  const order = opts.order || slideDefs.map((_s, i) => i)
  const z = new J()
  const presRels = []
  const overrides = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
  ]
  const defaults = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    '<Default Extension="png" ContentType="image/png"/>',
  ]

  // 母版引用两个版式（layout1、layout2），两版式又指回母版（闭包环）
  presRels.push({ id: 'rIdM', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster', target: 'slideMasters/slideMaster1.xml' })
  z.file('ppt/slideMasters/slideMaster1.xml', '<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree/></p:cSld><p:clrMap/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdL1"/><p:sldLayoutId id="2147483650" r:id="rIdL2"/></p:sldLayoutIdLst></p:sldMaster>')
  z.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rIdL2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/><Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>')

  for (const n of [1, 2]) {
    z.file(`ppt/slideLayouts/slideLayout${n}.xml`, `<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" type="obj"><p:cSld name="L${n}"><p:spTree/></p:cSld></p:sldLayout>`)
    z.file(`ppt/slideLayouts/_rels/slideLayout${n}.xml.rels`, '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
  }
  z.file('ppt/theme/theme1.xml', '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TestTheme"><a:themeElements><a:clrScheme name="c"/><a:fontScheme name="f"/><a:fmtScheme name="x"/></a:themeElements></a:theme>')

  // sldIdLst 用不按文件名顺序的非连续 rId（例如 rId40, rId10, rId25）
  const slideRelIds = slideDefs.map((_s, i) => `rId${(i + 1) * 13}`)
  order.forEach((srcIdx) => {
    const def = slideDefs[srcIdx]
    presRels.push({ id: slideRelIds[srcIdx], type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide', target: `slides/${def.partName}` })
    const slidePath = `ppt/slides/${def.partName}`
    overrides.push(`<Override PartName="/${slidePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
    const layoutNum = def.layout || 1
    const sRels = [{ id: 'rId7', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout', target: `../slideLayouts/slideLayout${layoutNum}.xml` }]
    let extraBody = ''
    if (def.image) {
      const mediaPath = `ppt/media/${def.partName.replace('.xml', '')}-pic.png`
      z.file(mediaPath, PNG_BYTES)
      sRels.push({ id: 'rId12', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', target: `../media/${path.posix.basename(mediaPath)}` })
      extraBody += `<p:pic xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:blipFill><a:blip r:embed="rId12"/></p:blipFill></p:pic>`
    }
    if (def.notesText) {
      // 让备注页文件名也不总等于页码（验证按 slide rels 找备注页，而不是猜文件名）
      const noteNum = (srcIdx % 3) + 10
      const notePath = `ppt/notesSlides/notesSlide${noteNum}.xml`
      if (!z.file(notePath)) {
        overrides.push(`<Override PartName="/${notePath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`)
        z.file(notePath, `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>${escapeXml(def.notesText)}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`)
        z.file(`ppt/notesSlides/_rels/notesSlide${noteNum}.xml.rels`, '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdBack" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/' + def.partName + '"/></Relationships>')
      }
      sRels.push({ id: 'rId9', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide', target: `../notesSlides/notesSlide${noteNum}.xml` })
    }
    z.file(slidePath, `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>${escapeXml(def.text)}</a:t></a:r></a:p></p:txBody></p:sp>${extraBody}</p:spTree></p:cSld></p:sld>`)
    z.file(`ppt/slides/_rels/${def.partName}.rels`, '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`).join('') + '</Relationships>')
  })

  const sldIdLstXml = order.map((srcIdx, i) => `<p:sldId id="${256 + i}" r:id="${slideRelIds[srcIdx]}"/>`).join('')
  const extraPres = opts.withSectionsAndCustomShow
    ? '<p:extLst><p:ext uri="{BBBB}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="sec1"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>'
    : ''
  z.file('ppt/presentation.xml', `<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst><p:sldIdLst>${sldIdLstXml}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>${extraPres}</p:presentation>`)
  z.file('ppt/_rels/presentation.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    presRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`).join('') + '</Relationships>')
  z.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults.join('')}${overrides.join('')}</Types>`)
  z.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
  return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

const extractTexts = (xml) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('')

// ---------------------------------------------------------------------------
// 共享环境：离线桥接 + 临时目录
// ---------------------------------------------------------------------------

async function withOfflineBridge(t, label, extra = {}) {
  const root = makeTempRoot(label)
  const settingsDir = path.join(root, 'settings')
  const workspaceDir = path.join(root, 'docs')
  fs.mkdirSync(settingsDir, { recursive: true })
  fs.mkdirSync(workspaceDir, { recursive: true })
  const bridge = await startOfficeBridge({
    jwtSecret: SECRET,
    docserverUrl: extra.docserverUrl || 'http://127.0.0.1:1',
    settingsDir,
    workspaceDir,
    ...(extra.maxAutoSnapshots !== undefined ? { maxAutoSnapshots: extra.maxAutoSnapshots } : {}),
  })
  t.after(async () => {
    await bridge.dispose()
    if (extra.closeDs) await extra.closeDs()
    removeTempRoot(root)
  })
  return { bridge, root, settingsDir, workspaceDir }
}

// ---------------------------------------------------------------------------
// 测试用例
// ---------------------------------------------------------------------------

describe('Step 5 — 离线 OOXML 工具（页眉页脚 / 合并 / 拆分）', { concurrency: 1 }, () => {
  test('5.1 注册 15 个工具、schema required 精确，DS 不可达下三个新工具照常工作', { timeout: 60000 }, async (t) => {
    const { bridge } = await withOfflineBridge(t, 's5-5-1')
    assert.equal(bridge.tools.length, 15)
    assert.deepEqual([...bridge.toolNames].sort(), SORTED_15_TOOLS)

    const spec = (n) => bridge.tools.find((x) => x.name === n)
    assert.deepEqual(spec('office_set_header_footer').parameters.required, ['path'])
    assert.deepEqual(spec('office_merge_docs').parameters.required, ['paths'])
    assert.deepEqual(spec('office_split_doc').parameters.required, ['path'])
    assert.ok(spec('office_split_doc').parameters.properties.mode.enum.includes('slide'))
    for (const [name, optKeys] of [
      ['office_set_header_footer', ['header', 'footer', 'pageNumber', 'differentFirstPage', 'output']],
      ['office_merge_docs', ['output']],
      ['office_split_doc', ['mode', 'outputDir']],
    ]) {
      const req = spec(name).parameters.required
      for (const k of optKeys) assert.ok(!req.includes(k), `${name} 可选参数 ${k} 不应在 required`)
    }

    const st = await bridge.callTool('office_status')
    assert.equal(st.ok, false, 'Document Server 不可达时 office_status.ok 应为 false')

    const J = await loadZip()
    const pA = path.join(bridge.workspaceDir, 'a.docx')
    const pB = path.join(bridge.workspaceDir, 'b.docx')
    fs.writeFileSync(pA, await makeDocx(J, { sections: [{ paras: ['A1'] }] }))
    fs.writeFileSync(pB, await makeDocx(J, { sections: [{ paras: ['B1'] }] }))

    // 用别名参数（headerText / footerText / enablePageNumber）也接受
    const hf = await bridge.callTool('office_set_header_footer', {
      path: pA, headerText: '页眉', footerText: '页脚', enablePageNumber: true,
      output: path.join(bridge.workspaceDir, 'out-hf.docx'),
    })
    assert.equal(hf.ok, true)
    assert.equal(hf.sections, 1)

    const mg = await bridge.callTool('office_merge_docs', { paths: [pA, pB] })
    assert.equal(mg.ok, true)
    const sp = await bridge.callTool('office_split_doc', { path: mg.output })
    assert.equal(sp.ok, true)
    assert.equal(sp.files.length, 2)

    // 在线工具仍要求 DS 可达（没有被改成离线放行）
    await assert.rejects(() => bridge.callTool('office_open', { path: pA }), /Document Server 不可达/)
  })

  test('5.2 页眉页脚 output 模式：部件/rels/Override 闭环、rId 非 undefined、XML 转义与 PAGE 域、原文件字节不动', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-2')
    const J = await loadZip()
    const src = path.join(workspaceDir, 'src.docx')
    const originalBytes = await makeDocx(J, {
      sections: [
        { paras: ['第一节'], headerText: '旧页眉一', footerText: '旧页脚一' },
        { paras: ['第二节'], headerText: '旧页眉二' },
      ],
    })
    fs.writeFileSync(src, originalBytes)
    const beforeHash = sha256(originalBytes)
    const out = path.join(workspaceDir, 'sub', 'hf-copy.docx')

    const r = await bridge.callTool('office_set_header_footer', {
      path: src, header: '研发 & <机密>', footer: '内部资料', pageNumber: true, output: out,
    })
    assert.equal(r.ok, true)
    assert.equal(r.sections, 2)
    assert.equal(r.hasHeader, true)
    assert.equal(r.hasFooter, true)
    assert.equal(r.pageNumber, true)
    assert.equal(r.backupPath, null)
    assert.equal(r.reopened, false)
    assert.equal(r.path, path.resolve(out))
    assert.equal(sha256(fs.readFileSync(src)), beforeHash, 'output 模式下原文件字节必须完全不变')

    const { zip } = await assertPackageConsistent(J, fs.readFileSync(out), 'hf-output')
    const docXml = await readXml(zip, 'word/document.xml')
    assert.ok(!docXml.includes('undefined'), 'document.xml 绝不能出现 undefined rId')
    assert.equal(sectPrCount(docXml), 2)
    const hfRels = parseRels(await readXml(zip, 'word/_rels/document.xml.rels'))
    const relById = new Map(hfRels.map((x) => [x.id, x]))
    for (const tag of docXml.matchAll(/<w:(header|footer)Reference\b[^>]*>/g)) {
      const rid = /r:id="([^"]+)"/.exec(tag[0])?.[1]
      assert.ok(rid && rid !== 'undefined', `非法 r:id：${tag[0]}`)
      const rel = relById.get(rid)
      assert.ok(rel, `rId ${rid} 应在 document.xml.rels 中存在`)
      assert.ok(zip.file(resolvePartPath('word/document.xml', rel.target)), `页眉页脚部件应存在：${rel.target}`)
    }

    // 找到被 sectPr default 引用指向的新 header / footer 部件并核对内容
    const headerTargets = hfRels.filter((x) => x.type.endsWith('/header')).map((x) => resolvePartPath('word/document.xml', x.target))
    const headerXmls = await Promise.all(headerTargets.map((p) => readXml(zip, p)))
    const newHeader = headerXmls.find((h) => h.includes('研发 &amp; &lt;机密&gt;'))
    assert.ok(newHeader, '新页眉部件存在且 & < > 已正确 XML 转义')
    const footerTargets = hfRels.filter((x) => x.type.endsWith('/footer')).map((x) => resolvePartPath('word/document.xml', x.target))
    const footerXmls = await Promise.all(footerTargets.map((p) => readXml(zip, p)))
    const newFooter = footerXmls.find((f) => f.includes('内部资料') && f.includes('instrText'))
    assert.ok(newFooter, '新页脚部件含固定文字')
    assert.ok(/<w:instrText[^>]*>\s*PAGE\s*<\/w:instrText>/.test(newFooter), '页脚含 PAGE 域')
    assert.ok(newFooter.includes('第 ') && newFooter.includes('页'), '页脚含「第 … 页」')
    assert.ok(newFooter.includes('w:jc w:val="center"'), '页脚居中')
    // 每个 sectPr 的 default header 引用恰 1 个
    const sectBlocks = [...docXml.matchAll(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0])
    for (const sb of sectBlocks) {
      const hRefs = [...sb.matchAll(/<w:headerReference\b[^>]*>/g)].map((x) => x[0])
      const fRefs = [...sb.matchAll(/<w:footerReference\b[^>]*>/g)].map((x) => x[0])
      assert.equal(hRefs.filter((h) => /w:type="default"/.test(h) || !/w:type=/.test(h)).length, 1, '每节恰 1 个 default header 引用')
      assert.equal(fRefs.filter((h) => /w:type="default"/.test(h) || !/w:type=/.test(h)).length, 1, '每节恰 1 个 default footer 引用')
    }
  })

  test('5.3 sectPr 三形态（自闭合/属性乱序/省略 type）、三态 differentFirstPage、titlePg schema 顺序与保留 first/even', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-3')
    const J = await loadZip()
    // 段落里放 <w:sectPr/>（自闭合），另一个段落放复杂 sectPr（属性颠倒 + 无 type default + first + even + titlePg + pgSz/pgMar/cols/docGrid），末尾再一个普通 sectPr
    const customSect = '<w:sectPr>' +
      '<w:headerReference r:id="rId101" w:type="default"/>' +
      '<w:headerReference r:id="rId102"/>' + // 省略 w:type = default，必须一并被替换避免双 default
      '<w:headerReference w:type="first" r:id="rId103"/>' +
      '<w:headerReference r:id="rId104" w:type="even"/>' +
      '<w:footerReference w:type="default" r:id="rId105"/>' +
      '<w:titlePg/>' +
      '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1440"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/>' +
      '</w:sectPr>'
    const bodyInner =
      `<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>SEC1</w:t></w:r></w:p>` +
      `<w:p><w:pPr>${customSect}</w:pPr><w:r><w:t>SEC2</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1200"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>`

    // 构造带 rId101..105 的原始 header/footer 部件
    const makeCustom = async () => {
      const z = new J()
      const base = await makeDocx(J, { bodyInner })
      const bz = await J.loadAsync(base)
      for (const [id, kind, txt] of [
        ['rId101', 'header', 'OLD-H1'], ['rId102', 'header', 'OLD-H2'], ['rId103', 'header', 'OLD-FIRST-H'],
        ['rId104', 'header', 'OLD-EVEN-H'], ['rId105', 'footer', 'OLD-F1'],
      ]) {
        const part = `word/${kind}-orig-${id}.xml`
        bz.file(part, `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>${txt}</w:t></w:r></w:p></w:hdr>`)
        const rp = 'word/_rels/document.xml.rels'
        bz.file(rp, (await bz.file(rp).async('string')).replace('</Relationships>', `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${path.posix.basename(part)}"/></Relationships>`))
        const ct = '[Content_Types].xml'
        bz.file(ct, (await bz.file(ct).async('string')).replace('</Types>', `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/></Types>`))
      }
      return bz.generateAsync({ type: 'nodebuffer' })
    }

    const mkCase = async (name) => {
      const p = path.join(workspaceDir, `${name}.docx`)
      fs.writeFileSync(p, await makeCustom())
      return p
    }

    // 1) 只设 header、不传 differentFirstPage：替换 default（含属性颠倒与省略 w:type），保留 first/even 与 titlePg
    const p1 = await mkCase('omitted-dfp')
    const r1 = await bridge.callTool('office_set_header_footer', { path: p1, header: 'NEW-ONLY-H', output: path.join(workspaceDir, 'omitted-out.docx') })
    assert.equal(r1.sections, 3)
    const z1 = await J.loadAsync(fs.readFileSync(r1.path))
    const x1 = await readXml(z1, 'word/document.xml')
    assertPackageConsistent(J, fs.readFileSync(r1.path), 'omitted-dfp')
    const s1Blocks = [...x1.matchAll(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0])
    assert.equal(s1Blocks.length, 3)
    for (const sb of s1Blocks) {
      const hRefs = sb.match(/<w:headerReference\b[^>]*>/g) || []
      const defaults = hRefs.filter((tag) => /w:type="default"/.test(tag) || !/w:type=/.test(tag))
      assert.equal(defaults.length, 1, `每个 sectPr 只能有 1 个 default header 引用：${sb}`)
      if (sb.includes('<w:pgSz')) assert.ok(sb.indexOf('headerReference') < sb.indexOf('<w:pgSz'), 'headerReference 在 pgSz 之前')
    }
    // 旧 default 引用（rId101 / rId102，footer rId105）已被新分配的 rId（从 max+1 起，不会撞旧号）替换
    assert.ok(!x1.includes('r:id="rId101"') && !x1.includes('r:id="rId102"'), '旧 default header 引用已移除')
    assert.ok(x1.includes('r:id="rId105"'), '本次未设置 footer，原 default footer 引用 rId105 保留不动')
    // 含 customSect 的那一节：first / even 引用被保留（rId103 / rId104 未被移除），titlePg 保留
    const sec2Block = s1Blocks.find((b) => b.includes('rId103'))
    assert.ok(sec2Block, '原有 type="first" 页眉引用在未指定 differentFirstPage 时保留')
    for (const sb of s1Blocks) {
      if (sb === sec2Block) assert.equal((sb.match(/<w:headerReference\b[^>]*w:type="first"/g) || []).length, 1)
      else assert.equal((sb.match(/w:type="first"/g) || []).length, 0, '原本无 first 引用的节不会凭空多出 first 引用')
    }
    assert.ok(sec2Block.includes('rId104'), 'type="even" 页眉引用保留')
    assert.ok(sec2Block.includes('titlePg'), '未指定 differentFirstPage 时原 titlePg 保留')

    // 2) differentFirstPage: true
    const p2 = await mkCase('true-dfp')
    const r2 = await bridge.callTool('office_set_header_footer', {
      path: p2, header: 'NEW-H2', footer: 'NEW-F2', pageNumber: true, differentFirstPage: true,
      output: path.join(workspaceDir, 'true-out.docx'),
    })
    const { zip: z2 } = await assertPackageConsistent(J, fs.readFileSync(r2.path), 'true-dfp')
    const x2 = await readXml(z2, 'word/document.xml')
    assert.ok(!/<w:sectPr(?:\s[^<>]*)?\/>/.test(x2), '处理后不应残留自闭合 sectPr（已全部写入引用）')
    const s2Blocks = [...x2.matchAll(/<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0])
    assert.equal(s2Blocks.length, 3)
    for (const sb of s2Blocks) {
      assert.equal((sb.match(/<w:headerReference\b[^>]*w:type="default"/g) || []).length, 1)
      assert.equal((sb.match(/<w:footerReference\b[^>]*w:type="default"/g) || []).length, 1)
      assert.equal((sb.match(/<w:headerReference\b[^>]*w:type="first"/g) || []).length, 1, '恰 1 个 first header')
      assert.equal((sb.match(/<w:footerReference\b[^>]*w:type="first"/g) || []).length, 1, '恰 1 个 first footer')
      assert.equal((sb.match(/<w:titlePg\b/g) || []).length, 1, '恰 1 个 titlePg')
      const iRefEnd = sb.lastIndexOf('Reference')
      const iPgSz = sb.indexOf('<w:pgSz')
      const iPgMar = sb.indexOf('<w:pgMar')
      const iCols = sb.indexOf('<w:cols')
      const iTitle = sb.indexOf('<w:titlePg')
      const iGrid = sb.indexOf('<w:docGrid')
      if (iPgSz >= 0) assert.ok(iRefEnd < iPgSz, '所有引用在 pgSz 之前')
      if (iPgSz >= 0 && iPgMar >= 0) assert.ok(iPgSz < iPgMar, 'pgSz 在 pgMar 前')
      if (iPgMar >= 0 && iCols >= 0) assert.ok(iPgMar < iCols, 'pgMar 在 cols 前')
      assert.ok(iTitle > iRefEnd, 'titlePg 在所有 header/footer 引用之后')
      if (iCols >= 0) assert.ok(iTitle > iCols, 'titlePg 在 cols 之后')
      else if (iPgMar >= 0) assert.ok(iTitle > iPgMar, '无 cols 时 titlePg 在 pgMar 之后')
      if (iGrid >= 0) assert.ok(iTitle < iGrid, 'titlePg 在 docGrid 之前')
    }
    // first 引用指向空首页页眉（不含正文 header 文字 NEW-H2，也不含旧 first 内容 OLD-FIRST-H）
    const r2Rels = parseRels(await readXml(z2, 'word/_rels/document.xml.rels'))
    const firstHRef = /<w:headerReference w:type="first" r:id="([^"]+)"/.exec(s2Blocks[0])?.[1]
    const firstHRel = r2Rels.find((r) => r.id === firstHRef)
    const firstHXml = await readXml(z2, resolvePartPath('word/document.xml', firstHRel.target))
    assert.ok(!firstHXml.includes('NEW-H2') && !firstHXml.includes('OLD-FIRST-H'), '首页独立页眉应为空白页眉')

    // 3) differentFirstPage: false（显式）→ 移除 titlePg，保留原 first 引用
    const p3 = await mkCase('false-dfp')
    const r3 = await bridge.callTool('office_set_header_footer', {
      path: p3, header: 'NEW-H3', differentFirstPage: false,
      output: path.join(workspaceDir, 'false-out.docx'),
    })
    const x3 = await readXml((await J.loadAsync(fs.readFileSync(r3.path))), 'word/document.xml')
    assert.ok(!x3.includes('<w:titlePg'), 'differentFirstPage:false 移除 titlePg')
    assert.ok(x3.includes('rId103'), 'differentFirstPage:false 不误删原 first 引用')
  })

  test('5.4 页眉页脚原地模式：自动快照、软锁拦截与持有者放行、会话 key 轮换、maxAutoSnapshots:0 仍备份、失败零副作用', { timeout: 60000 }, async (t) => {
    const ds = await startFakeDs()
    const root = makeTempRoot('s5-5-4')
    const settingsDir = path.join(root, 'settings'), workspaceDir = path.join(root, 'docs')
    fs.mkdirSync(settingsDir, { recursive: true }); fs.mkdirSync(workspaceDir, { recursive: true })
    const bridge = await startOfficeBridge({ jwtSecret: SECRET, docserverUrl: ds.url, settingsDir, workspaceDir })
    t.after(async () => { await bridge.dispose(); await ds.stop(); removeTempRoot(root) })

    const J = await loadZip()
    const p = path.join(workspaceDir, 'live.docx')
    const orig = await makeDocx(J, { sections: [{ paras: ['原文'], headerText: '旧H' }] })
    fs.writeFileSync(p, orig)

    const openRes = await bridge.callTool('office_open', { path: p })
    assert.equal(openRes.ok, true)
    const k1 = openRes.key
    assert.match(k1, /^[0-9a-f]{32}$/)

    // 加软锁 alice：他人或未报 lockedBy 原地改被拒、原文件不动、快照数不增
    await bridge.callTool('office_lock', { path: p, lockedBy: 'alice', note: '审核中' })
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: p, header: 'H-x' }), /alice/)
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: p, header: 'H-x', lockedBy: 'bob' }), /软锁|alice/)
    assert.equal(sha256(fs.readFileSync(p)), sha256(orig))
    assert.equal((await bridge.callTool('office_snapshot_list', { path: p })).total, 0)

    // output 模式不受锁限制且不动原文件
    const outCopy = await bridge.callTool('office_set_header_footer', { path: p, header: '锁下副本', output: path.join(workspaceDir, 'lock-out.docx') })
    assert.equal(outCopy.ok, true)
    assert.equal(sha256(fs.readFileSync(p)), sha256(orig))

    // 持有者 alice 原地改 → 成功、先自动备份旧字节、轮换 key
    const okIn = await bridge.callTool('office_set_header_footer', { path: p, header: 'ALICE-HEADER', pageNumber: true, lockedBy: 'alice' })
    assert.equal(okIn.ok, true)
    assert.equal(okIn.reopened, true)
    assert.match(okIn.newKey, /^[0-9a-f]{32}$/)
    assert.notEqual(okIn.newKey, k1)
    assert.equal(okIn.backupPath && fs.existsSync(okIn.backupPath), true)
    assert.equal(sha256(fs.readFileSync(okIn.backupPath)), sha256(orig), '备份副本必须是修改前的原文件字节')
    const snapList = await bridge.callTool('office_snapshot_list', { path: p })
    assert.ok(snapList.snapshots.some((s) => s.auto && s.label.includes('页眉页脚')))
    // office_status 里会话 key 已更新；旧 key 回调 stale 不写盘
    const st = await bridge.callTool('office_status')
    assert.equal(st.registered.find((d) => d.path === p).key, okIn.newKey)

    // 解锁后测无参数错误 → 不打快照、不改文件、无临时残留
    await bridge.callTool('office_unlock', { path: p })
    const beforeCount = (await bridge.callTool('office_snapshot_list', { path: p })).total
    const beforeSha = sha256(fs.readFileSync(p))
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: p }), /至少要设置/)
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: p, header: 123 }), /字符串/)
    assert.equal(sha256(fs.readFileSync(p)), beforeSha)
    assert.equal((await bridge.callTool('office_snapshot_list', { path: p })).total, beforeCount)
    assert.equal(fs.readdirSync(workspaceDir).filter((n) => n.includes('.hf-')).length, 0)

    // maxAutoSnapshots: 0 的独立实例：原地页眉页脚修改前备份仍然创建
    const ds0 = await startFakeDs()
    const root0 = makeTempRoot('s5-5-4-zero')
    const b0 = await startOfficeBridge({ jwtSecret: SECRET, docserverUrl: ds0.url, settingsDir: path.join(root0, 's'), workspaceDir: path.join(root0, 'w'), maxAutoSnapshots: 0 })
    t.after(async () => { await b0.dispose(); await ds0.stop(); removeTempRoot(root0) })
    const p0 = path.join(b0.workspaceDir, 'zero.docx')
    fs.mkdirSync(path.dirname(p0), { recursive: true })
    fs.writeFileSync(p0, await makeDocx(J, { sections: [{ paras: ['Z'] }] }))
    const zr = await b0.callTool('office_set_header_footer', { path: p0, header: 'ZERO-H' })
    assert.equal(zr.ok, true)
    assert.ok(zr.backupPath && fs.existsSync(zr.backupPath), 'maxAutoSnapshots:0 下原地页眉页脚修改前备份仍创建')
    // 而保存回调自动快照在 maxAutoSnapshots:0 下关闭（与 Step 3 语义一致，由旧用例覆盖）
  })

  test('5.5 docx 合并：正文顺序、段落分节保留、源 header 闭包复制与重映射、图片/超链接关系无悬空', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-5')
    const J = await loadZip()
    const pA = path.join(workspaceDir, 'A.docx'), pB = path.join(workspaceDir, 'B.docx')
    fs.writeFileSync(pA, await makeDocx(J, {
      sections: [{ paras: ['A-P1', 'A-P2'], headerText: 'HDR-FROM-A', footerText: 'FTR-A', marginLeft: 1000 }],
      withImage: true,
      hyperlinkUrl: 'https://example.com/?x=1&y=2',
    }))
    fs.writeFileSync(pB, await makeDocx(J, {
      sections: [
        { paras: ['B-P1', 'B-BREAK-END'], headerText: 'HDR-FROM-B', marginLeft: 2000 },
        { paras: ['B-P2-LAST'] },
      ],
      withImage: true,
    }))
    const hashA = sha256(fs.readFileSync(pA)), hashB = sha256(fs.readFileSync(pB))

    const m = await bridge.callTool('office_merge_docs', { paths: [pA, pB] })
    assert.equal(m.ok, true)
    assert.equal(m.type, 'docx')
    assert.equal(m.sources, 2)
    assert.ok(path.basename(m.output).startsWith('A-merged'))
    assert.ok(Array.isArray(m.notes) && m.notes.length > 0)
    assert.equal(sha256(fs.readFileSync(pA)), hashA, '源 A 未改动')
    assert.equal(sha256(fs.readFileSync(pB)), hashB, '源 B 未改动')

    const { zip } = await assertPackageConsistent(J, fs.readFileSync(m.output), 'merged-docx')
    const xml = await readXml(zip, 'word/document.xml')
    assert.ok(xml.indexOf('A-P1') < xml.indexOf('B-P1') && xml.indexOf('B-P1') < xml.indexOf('B-P2-LAST'), '正文顺序 A 在前 B 在后')

    // sectPr 位置合法性：body 直属 sectPr 只能在末尾（1 个），其余 sectPr 必须在 w:pPr 内
    assert.equal(sectPrCount(xml), 3, 'A 尾节 + B 中段分节 + B 尾节 = 3 个 sectPr 都保留')
    const bodyInner = /<w:body\b[^>]*>([\s\S]*)<\/w:body>/.exec(xml)[1]
    const lastChildSect = bodyInner.trimEnd().endsWith('</w:sectPr>')
    assert.ok(lastChildSect, 'body 末尾由 sectPr 收尾')

    // 页眉引用：A 的 header 与 B 的 header 部件都在 zip 里，且分别被某个 sectPr 的 r:id 引用到（闭包复制验证）
    const rels = parseRels(await readXml(zip, 'word/_rels/document.xml.rels'))
    const headerRelTargets = rels.filter((r) => r.type.endsWith('/header')).map((r) => resolvePartPath('word/document.xml', r.target))
    const headerTexts = []
    for (const hp of [...new Set(headerRelTargets)]) {
      if (zip.file(hp)) headerTexts.push(await (await zip.file(hp).async('string')))
    }
    assert.ok(headerTexts.some((h) => h.includes('HDR-FROM-A')), '合并包里有 A 的页眉部件且可达')
    assert.ok(headerTexts.some((h) => h.includes('HDR-FROM-B')), '合并包里有 B 的页眉部件且被搬入分节引用（非悬空）')

    // 图片 r:embed 指向的部件在 zip 里且字节与源图一致
    const embeds = [...xml.matchAll(/r:embed="([^"]+)"/g)].map((x) => x[1])
    assert.ok(embeds.length >= 2, 'A 与 B 的图片引用都在')
    for (const eid of embeds) {
      const rel = rels.find((r) => r.id === eid)
      assert.ok(rel && rel.type.endsWith('/image'))
      const bytes = await zip.file(resolvePartPath('word/document.xml', rel.target)).async('nodebuffer')
      assert.equal(sha256(bytes), sha256(PNG_BYTES), '复制到目标包的图片字节与源图一致')
    }

    // 外部超链接 URL 含 & 正确转义，TargetMode=External
    const relsRawXml = await readXml(zip, 'word/_rels/document.xml.rels')
    assert.ok(relsRawXml.includes('https://example.com/?x=1&amp;y=2'), '外部 URL 的 & 在 rels XML 中转义为 &amp;')
    assert.ok(!relsRawXml.includes('&amp;amp;'), '不得出现双重转义 &amp;amp;')
    const hl = rels.find((r) => r.external)
    assert.ok(hl && hl.target === 'https://example.com/?x=1&y=2')

    // 混格式与不足 2 个拒绝且不写输出
    const pPpt = path.join(workspaceDir, 'one.pptx')
    fs.writeFileSync(pPpt, await makePptx(J, {}))
    await assert.rejects(() => bridge.callTool('office_merge_docs', { paths: [pA, pPpt] }), /不能混合合并/)
    await assert.rejects(() => bridge.callTool('office_merge_docs', { paths: [pA] }), /至少需要 2 个/)
    assert.equal(fs.readdirSync(workspaceDir).filter((n) => n.includes('-merged')).length, 1, '失败合并没有多产输出文件')
  })

  test('5.6 pptx 合并：严格按 p:sldIdLst 页序（文件名乱序）、防环闭包、母版注册、Override/Default 与跳过备注', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-6')
    const J = await loadZip()
    const pA = path.join(workspaceDir, 'deckA.pptx'), pB = path.join(workspaceDir, 'deckB.pptx')
    fs.writeFileSync(pA, await makePptx(J, {
      slideParts: [
        { partName: 'slide1.xml', text: 'A-ONE', notesText: 'NOTE-A1', image: true },
        { partName: 'slide2.xml', text: 'A-TWO', layout: 2 },
      ],
    }))
    // B 的部件文件名与页序故意相反：slide1.xml 是第 2 页内容，slide2.xml 是第 1 页内容
    fs.writeFileSync(pB, await makePptx(J, {
      slideParts: [
        { partName: 'slide1.xml', text: 'B-SECOND', layout: 2, notesText: 'NOTE-B2' },
        { partName: 'slide2.xml', text: 'B-FIRST', layout: 1, notesText: 'NOTE-B1' },
      ],
      order: [1, 0],
    }))
    const hA = sha256(fs.readFileSync(pA)), hB = sha256(fs.readFileSync(pB))

    const m = await bridge.callTool('office_merge_docs', { paths: [pA, pB] })
    assert.equal(m.ok, true)
    assert.equal(m.type, 'pptx')
    assert.equal(m.appendedSlides, 2)
    assert.equal(m.sources, 2)
    assert.ok(m.notes.some((n) => n.includes('演讲者备注')) && m.notes.some((n) => n.includes('分节')))
    assert.equal(sha256(fs.readFileSync(pA)), hA)
    assert.equal(sha256(fs.readFileSync(pB)), hB)

    const { zip } = await assertPackageConsistent(J, fs.readFileSync(m.output), 'merged-pptx')
    const presXml = await readXml(zip, 'ppt/presentation.xml')
    const presRels = parseRels(await readXml(zip, 'ppt/_rels/presentation.xml.rels'))
    const sldIds = sldIdTags(presXml)
    assert.equal(sldIds.length, 4)
    const sldIdNums = sldIds.map((tag) => Number(/id="(\d+)"/.exec(tag)[1]))
    assert.equal(new Set(sldIdNums).size, 4, 'sldId id 全唯一')

    // 按 sldIdLst 顺序解析每页 slide 部件并读文本
    const slidePartsOrdered = sldIds.map((tag) => {
      const rid = /r:id="([^"]+)"/.exec(tag)[1]
      const rel = presRels.find((r) => r.id === rid)
      assert.ok(rel && rel.type.endsWith('/slide'), `sldId 的 ${rid} 在 pres rels 解析到 slide 关系`)
      const sp = resolvePartPath('ppt/presentation.xml', rel.target)
      assert.ok(zip.file(sp), `slide 部件存在：${sp}`)
      return sp
    })
    const texts = []
    for (const sp of slidePartsOrdered) texts.push(extractTexts(await readXml(zip, sp)))
    assert.deepEqual(texts, ['A-ONE', 'A-TWO', 'B-FIRST', 'B-SECOND'], '页序严格等于源 sldIdLst 顺序而非文件名排序')

    // 总 slide 部件数恰为 4（备注回流不会复制出孤儿 slide）
    assert.equal(slidePartsInZip(zip).length, 4, '没有因 notesSlide 反指而多复制孤儿 slide')

    // 每页 layout → master → theme 链可解析；复制页 speaker notes 未搬运
    const masterPartsUsed = new Set()
    for (let i = 0; i < slidePartsOrdered.length; i += 1) {
      const sp = slidePartsOrdered[i]
      const sRels = parseRels(await readXml(zip, relsPathFor(sp)))
      const lRel = sRels.find((r) => r.type.endsWith('/slideLayout'))
      assert.ok(lRel, `${sp} 有 layout 关系`)
      const lp = resolvePartPath(sp, lRel.target)
      assert.ok(zip.file(lp), `layout 部件存在 ${lp}`)
      const lRels = parseRels(await readXml(zip, relsPathFor(lp)))
      const mRel = lRels.find((r) => r.type.endsWith('/slideMaster'))
      const mp = resolvePartPath(lp, mRel.target)
      assert.ok(zip.file(mp), `master 部件存在 ${mp}`)
      masterPartsUsed.add(mp)
      if (i >= 2) assert.ok(!sRels.some((r) => r.type.endsWith('/notesSlide')), '来自 B 的复制页不挂 notesSlide 关系')
    }
    // zip 中不含源 B 的备注文字部件
    const notesParts = notesPartsInZip(zip)
    const allNotesXml = (await Promise.all(notesParts.map((n) => readXml(zip, n)))).join('\n')
    assert.ok(!allNotesXml.includes('NOTE-B1') && !allNotesXml.includes('NOTE-B2'), '演讲者备注未随合并搬运')

    // 所有被 slide 使用的 master 都注册在 p:sldMasterIdLst 中，且 sldMasterId 的 id 唯一、≥ 2^31
    const masterRelsInPres = presRels.filter((r) => r.type.endsWith('/slideMaster'))
    const sldMasterIdTags = [...presXml.matchAll(/<p:sldMasterId\b[^>]*>/g)].map((m) => m[0])
    const sldMasterIdIds = sldMasterIdTags.map((t) => Number(/id="(\d+)"/.exec(t)[1]))
    assert.equal(new Set(sldMasterIdIds).size, sldMasterIdIds.length, 'sldMasterId id 唯一')
    for (const id of sldMasterIdIds) assert.ok(id >= 2147483648, `sldMasterId id ${id} 合法`)
    const registeredMasterParts = new Set(sldMasterIdTags.map((tag) => {
      const rid = /r:id="([^"]+)"/.exec(tag)[1]
      const rel = presRels.find((r) => r.id === rid)
      assert.ok(rel && rel.type.endsWith('/slideMaster'))
      return resolvePartPath('ppt/presentation.xml', rel.target)
    }))
    for (const mp of masterPartsUsed) assert.ok(registeredMasterParts.has(mp), `母版 ${mp} 必须注册在 sldMasterIdLst 中`)
    assert.ok(masterPartsUsed.size >= 2, '至少包含基底母版与新复制母版')
  })

  test('5.7 docx 拆分：多节内容/表格归属与每份恰 1 个 sectPr、单节 fallback、单段报错与 mode 不匹配', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-7')
    const J = await loadZip()
    const tbl = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>TABLE-IN-SEC1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const p = path.join(workspaceDir, 'three-secs.docx')
    fs.writeFileSync(p, await makeDocx(J, {
      sections: [
        { paras: ['SEC1-A'], marginLeft: 1111 },
        { paras: ['SEC2-A'], marginLeft: 2222 },
        { paras: ['SEC3-A'], marginLeft: 3333 },
      ],
      lastSectSelfClosing: false,
    }))
    // 往第一节插入表格（用 zip 重写 body）
    const z = await J.loadAsync(fs.readFileSync(p))
    const origDocXml = await readXml(z, 'word/document.xml')
    // 表格必须放在分节结束段落之前，才属于第 1 节（放在分节段落之后属于下一节）
    const sectPos = origDocXml.indexOf('<w:sectPr')
    const breakParaStart = origDocXml.lastIndexOf('<w:p>', sectPos)
    assert.ok(breakParaStart > 0)
    const withTblXml = origDocXml.slice(0, breakParaStart) + tbl + origDocXml.slice(breakParaStart)
    z.file('word/document.xml', withTblXml)
    fs.writeFileSync(p, await z.generateAsync({ type: 'nodebuffer' }))

    const sp = await bridge.callTool('office_split_doc', { path: p })
    assert.equal(sp.ok, true)
    assert.equal(sp.mode, 'section')
    assert.equal(sp.files.length, 3)
    assert.equal(sp.count, 3)
    assert.ok(path.basename(sp.files[0]).endsWith('-part-01.docx') && path.basename(sp.files[2]).endsWith('-part-03.docx'))
    for (const f of sp.files) assert.ok(path.isAbsolute(f))
    const expectedMarks = [['SEC1-A', 'TABLE-IN-SEC1'], ['SEC2-A'], ['SEC3-A']]
    for (let i = 0; i < 3; i += 1) {
      const { zip } = await assertPackageConsistent(J, fs.readFileSync(sp.files[i]), `split-docx-${i}`)
      const xml = await readXml(zip, 'word/document.xml')
      assert.equal(sectPrCount(xml), 1, `第 ${i + 1} 份恰含 1 个 sectPr`)
      for (const mark of expectedMarks[i]) assert.ok(xml.includes(mark), `第 ${i + 1} 份含 ${mark}`)
      for (let j = 0; j < 3; j += 1) {
        if (j !== i) for (const mark of expectedMarks[j]) assert.ok(!xml.includes(mark), `第 ${i + 1} 份不应混进 ${mark}`)
      }
    }

    // 单节 4 段 → section-fallback 均分 2 份，内容无遗漏
    const pSingle = path.join(workspaceDir, 'single-sec.docx')
    fs.writeFileSync(pSingle, await makeDocx(J, { sections: [{ paras: ['P-1', 'P-2', 'P-3', 'P-4'] }] }))
    const fb = await bridge.callTool('office_split_doc', { path: pSingle, mode: 'section' })
    assert.equal(fb.mode, 'section-fallback')
    assert.equal(fb.files.length, 2)
    assert.ok(fb.notes.some((n) => n.includes('一个分节') || n.includes('均分')))
    const textsFb = []
    for (const f of fb.files) {
      const xml = await readXml(await J.loadAsync(fs.readFileSync(f)), 'word/document.xml')
      assert.equal(sectPrCount(xml), 1)
      textsFb.push(xml)
    }
    for (const t of ['P-1', 'P-2', 'P-3', 'P-4']) {
      assert.ok(textsFb[0].includes(t) || textsFb[1].includes(t), `fallback 两份合起来包含 ${t}`)
      assert.ok(!(textsFb[0].includes(t) && textsFb[1].includes(t)), `不重复包含 ${t}`)
    }

    // 单节只有 1 段 → 报错且不建 outputDir
    const pOne = path.join(workspaceDir, 'only-one.docx')
    fs.writeFileSync(pOne, await makeDocx(J, { sections: [{ paras: ['ONLY'] }] }))
    const oneOutDir = path.join(workspaceDir, 'one-out-parts')
    await assert.rejects(() => bridge.callTool('office_split_doc', { path: pOne, outputDir: oneOutDir }), /不足 2 个|无法拆分/)
    assert.equal(fs.existsSync(oneOutDir), false, '拆不出时不应创建输出目录')

    // mode 与类型冲突
    await assert.rejects(() => bridge.callTool('office_split_doc', { path: pSingle, mode: 'slide' }), /mode=slide 只适用于 pptx/)
    const pPpt = path.join(workspaceDir, 's.pptx')
    fs.writeFileSync(pPpt, await makePptx(J, {}))
    await assert.rejects(() => bridge.callTool('office_split_doc', { path: pPpt, mode: 'section' }), /mode=section/)
    await assert.rejects(() => bridge.callTool('office_split_doc', { path: pPpt, mode: 'weird' }), /mode/)
  })

  test('5.8 pptx 按页拆分：按 sldIdLst 顺序、只留本页与本页备注、精确清理被删页与 Override、保留母版版式主题', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-8')
    const J = await loadZip()
    const p = path.join(workspaceDir, 'shuffle.pptx')
    fs.writeFileSync(p, await makePptx(J, {
      slideParts: [
        { partName: 'slide1.xml', text: 'PAGE-ONE', notesText: 'NOTE-ONE' },
        { partName: 'slide2.xml', text: 'PAGE-TWO', notesText: 'NOTE-TWO', image: true },
        { partName: 'slide3.xml', text: 'PAGE-THREE', notesText: 'NOTE-THREE' },
      ],
      order: [1, 2, 0], // sldIdLst 顺序：PAGE-TWO, PAGE-THREE, PAGE-ONE
      withSectionsAndCustomShow: true,
    }))
    const srcHash = sha256(fs.readFileSync(p))

    const r = await bridge.callTool('office_split_doc', { path: p, mode: 'slide' })
    assert.equal(r.ok, true)
    assert.equal(r.mode, 'slide')
    assert.equal(r.files.length, 3)
    assert.equal(sha256(fs.readFileSync(p)), srcHash, '拆分不修改源 pptx')

    const expected = [
      { text: 'PAGE-TWO', note: 'NOTE-TWO', keepSlidePart: 'slide2.xml' },
      { text: 'PAGE-THREE', note: 'NOTE-THREE', keepSlidePart: 'slide3.xml' },
      { text: 'PAGE-ONE', note: 'NOTE-ONE', keepSlidePart: 'slide1.xml' },
    ]
    for (let i = 0; i < 3; i += 1) {
      assert.ok(path.basename(r.files[i]).endsWith(`-slide-0${i + 1}.pptx`))
      const { zip, names } = await assertPackageConsistent(J, fs.readFileSync(r.files[i]), `split-slide-${i}`)
      const presXml = await readXml(zip, 'ppt/presentation.xml')
      const sids = sldIdTags(presXml)
      assert.equal(sids.length, 1, 'sldIdLst 只保留 1 项')
      assert.match(sids[0], /id="256"/)
      const rid = /r:id="([^"]+)"/.exec(sids[0])[1]
      const presRels = parseRels(await readXml(zip, 'ppt/_rels/presentation.xml.rels'))
      const sRel = presRels.find((x) => x.id === rid)
      assert.ok(sRel && sRel.type.endsWith('/slide'))
      assert.equal(presRels.filter((x) => x.type.endsWith('/slide')).length, 1, 'pres rels 里只剩这一条 slide 关系')

      const slidePart = resolvePartPath('ppt/presentation.xml', sRel.target)
      assert.equal(extractTexts(await readXml(zip, slidePart)), expected[i].text)
      assert.deepEqual(slidePartsInZip(zip).map((x) => path.basename(x)), [expected[i].keepSlidePart], `第 ${i + 1} 份 zip 里只保留对应的那一页 slide 部件`)
      assert.equal(names.filter((n) => /^ppt\/slides\/_rels\/.*\.rels$/.test(n)).length, 1, '被删页的 slide rels 文件也一并清除')

      // 备注页：只剩 1 个且是这一页自己的备注
      const nParts = notesPartsInZip(zip)
      assert.equal(nParts.length, 1, '只保留一个备注页部件')
      assert.ok((await readXml(zip, nParts[0])).includes(expected[i].note), `保留页备注包含 ${expected[i].note}`)

      // Content_Types 检查：保留页 slide & notesSlide Override 在，其它页的不残留，母版/版式 Override 还在
      const ct = await readXml(zip, '[Content_Types].xml')
      assert.ok(ct.includes(`PartName="/ppt/slides/${expected[i].keepSlidePart}"`), '保留页 slide Override 在')
      for (const otherSlide of ['slide1.xml', 'slide2.xml', 'slide3.xml'].filter((s) => s !== expected[i].keepSlidePart)) {
        assert.ok(!ct.includes(`PartName="/ppt/slides/${otherSlide}"`), `已删页 ${otherSlide} 的 Override 必须清掉`)
      }
      assert.ok(ct.includes('/ppt/slideMasters/slideMaster1.xml') && ct.includes('/ppt/slideLayouts/slideLayout1.xml'), '母版/版式 Override 保留')
      assert.ok(!presXml.includes('sectionLst'), '分节列表已移除（避免引用已删页 id）')

      // 保留页 slide rels 里引用的 layout 与该页 notesSlide 都在 zip 里（已由 assertPackageConsistent 覆盖）
      assert.ok(zip.file('ppt/theme/theme1.xml'), '主题部件保留')
    }
  })

  test('5.9 不覆盖规则：默认名冲突顺延 -1 与 -parts-1，显式 output 已存在拒绝、显式 outputDir 不覆盖同名文件', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-9')
    const J = await loadZip()
    const pA = path.join(workspaceDir, 'a.docx'), pB = path.join(workspaceDir, 'b.docx')
    fs.writeFileSync(pA, await makeDocx(J, { sections: [{ paras: ['A1', 'A2', 'A3', 'A4'] }] }))
    fs.writeFileSync(pB, await makeDocx(J, { sections: [{ paras: ['B1'] }] }))

    const sentinelMerged = path.join(workspaceDir, 'a-merged.docx')
    fs.writeFileSync(sentinelMerged, 'SENTINEL-DO-NOT-TOUCH')
    const m1 = await bridge.callTool('office_merge_docs', { paths: [pA, pB] })
    assert.equal(path.basename(m1.output), 'a-merged-1.docx')
    assert.equal(fs.readFileSync(sentinelMerged, 'utf8'), 'SENTINEL-DO-NOT-TOUCH')
    const m2 = await bridge.callTool('office_merge_docs', { paths: [pA, pB] })
    assert.equal(path.basename(m2.output), 'a-merged-2.docx')

    // 显式 output 已存在 → 报错不改文件
    await assert.rejects(() => bridge.callTool('office_merge_docs', { paths: [pA, pB], output: sentinelMerged }), /已存在|拒绝覆盖/)
    assert.equal(fs.readFileSync(sentinelMerged, 'utf8'), 'SENTINEL-DO-NOT-TOUCH')
    await assert.rejects(() => bridge.callTool('office_merge_docs', { paths: [pA, pB], output: path.join(workspaceDir, 'wrong.pptx') }), /扩展名/)
    await assert.rejects(() => bridge.callTool('office_merge_docs', { paths: [pA, pB], output: path.join(workspaceDir, 'a.docx') }), /已存在/)

    // 页眉页脚 output 指向已存在文件 → 拒绝且原文件未动
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: pA, header: 'H', output: pB }), /已存在|拒绝覆盖/)
    await assert.rejects(() => bridge.callTool('office_set_header_footer', { path: pA, header: 'H', output: pA }), /output 与原文件/)

    // 默认 outputDir 已存在 → 顺延 -parts-1
    const defaultDir = path.join(workspaceDir, 'a-parts')
    fs.mkdirSync(defaultDir)
    fs.writeFileSync(path.join(defaultDir, 'keep.txt'), 'KEEP')
    const sp1 = await bridge.callTool('office_split_doc', { path: pA })
    assert.equal(path.basename(sp1.outputDir), 'a-parts-1')
    assert.equal(fs.readFileSync(path.join(defaultDir, 'keep.txt'), 'utf8'), 'KEEP')

    // outputDir 是文件 → 报错
    await assert.rejects(() => bridge.callTool('office_split_doc', { path: pA, outputDir: sentinelMerged }), /不是目录/)

    // 显式已存在 outputDir 里有同名 part-01 文件 → 不覆盖哨兵
    const exDir = path.join(workspaceDir, 'explicit-parts')
    fs.mkdirSync(exDir)
    fs.writeFileSync(path.join(exDir, 'a-part-01.docx'), 'PART-SENTINEL')
    const sp2 = await bridge.callTool('office_split_doc', { path: pA, outputDir: exDir })
    assert.equal(sp2.files.length, 2)
    assert.equal(fs.readFileSync(path.join(exDir, 'a-part-01.docx'), 'utf8'), 'PART-SENTINEL', '显式目录内已有同名文件不被覆盖')
  })

  test('5.10 路径/输入/损坏/截断 zip/内容扩展名互换/超 128MB 错误矩阵：中文可读错 + 零输出文件 + 源文件不变 + 无新快照', { timeout: 60000 }, async (t) => {
    const { bridge, root, settingsDir, workspaceDir } = await withOfflineBridge(t, 's5-5-10')
    const J = await loadZip()
    const goodDocx = path.join(workspaceDir, 'good.docx')
    fs.writeFileSync(goodDocx, await makeDocx(J, { sections: [{ paras: ['G'] }] }))
    const goodPptx = path.join(workspaceDir, 'good.pptx')
    fs.writeFileSync(goodPptx, await makePptx(J, {}))

    const xlsxPath = path.join(workspaceDir, 'book.xlsx')
    fs.writeFileSync(xlsxPath, 'not-an-office')
    const txtDocx = path.join(workspaceDir, 'text.docx')
    fs.writeFileSync(txtDocx, 'this is plain text, not a zip')
    const validDocxBuf = fs.readFileSync(goodDocx)
    const truncDocx = path.join(workspaceDir, 'trunc.docx')
    fs.writeFileSync(truncDocx, validDocxBuf.subarray(0, Math.floor(validDocxBuf.length * 0.6)))
    // 合法 zip 但无 word/document.xml
    const emptyZipBuf = await (async () => { const z = new J(); z.file('hello.txt', 'hi'); return z.generateAsync({ type: 'nodebuffer' }) })()
    const noMainDocx = path.join(workspaceDir, 'no-main.docx')
    fs.writeFileSync(noMainDocx, emptyZipBuf)
    // 内容互换：pptx 字节存成 .docx
    const swappedDocx = path.join(workspaceDir, 'swapped.docx')
    fs.writeFileSync(swappedDocx, fs.readFileSync(goodPptx))
    // 超过 128MB 稀疏文件（NTFS 秒建，不占磁盘块）
    const bigFile = path.join(workspaceDir, 'huge.docx')
    const fd = fs.openSync(bigFile, 'w')
    fs.ftruncateSync(fd, 128 * 1024 * 1024 + 8192)
    fs.closeSync(fd)
    assert.equal(fs.statSync(bigFile).size, 128 * 1024 * 1024 + 8192)

    const snapCountOf = (abs) => listSnapshots(settingsDir, docIdOf(abs)).length
    const goodBeforeHash = sha256(fs.readFileSync(goodDocx))

    /** 运行期望失败的调用：断言中文 reject、工作目录文件树不变、指定源文件无新快照。 */
    async function expectRejectedClean(label, fn, re, watchFile = goodDocx) {
      const treeBefore = listTree(workspaceDir)
      const snapsBefore = snapCountOf(watchFile)
      let caught = null
      try { await fn() } catch (e) { caught = e }
      assert.ok(caught, `${label}: 应当抛错但成功了`)
      assert.ok(re.test(String(caught.message)), `${label}: 错误信息 "${caught.message}" 不匹配 ${re}`)
      assert.deepEqual(listTree(workspaceDir), treeBefore, `${label}: 失败后工作目录多了/少了文件！`)
      assert.equal(snapCountOf(watchFile), snapsBefore, `${label}: 失败后不应新增快照`)
    }

    // 页眉页脚错误矩阵
    await expectRejectedClean('hf 不存在', () => bridge.callTool('office_set_header_footer', { path: path.join(workspaceDir, 'nope.docx'), header: 'h' }), /文件不存在/)
    await expectRejectedClean('hf 目录', () => bridge.callTool('office_set_header_footer', { path: workspaceDir, header: 'h' }), /不是普通文件/)
    await expectRejectedClean('hf xlsx', () => bridge.callTool('office_set_header_footer', { path: xlsxPath, header: 'h' }), /仅支持/)
    await expectRejectedClean('hf 非zip', () => bridge.callTool('office_set_header_footer', { path: txtDocx, header: 'h' }), /不是有效的 Office 文档|zip/)
    await expectRejectedClean('hf 截断zip', () => bridge.callTool('office_set_header_footer', { path: truncDocx, header: 'h' }), /不是有效的 Office 文档|zip/)
    await expectRejectedClean('hf 缺主部件', () => bridge.callTool('office_set_header_footer', { path: noMainDocx, header: 'h' }), /不是有效的 docx/)
    await expectRejectedClean('hf 内容互换', () => bridge.callTool('office_set_header_footer', { path: swappedDocx, header: 'h' }), /不是有效的 docx/)
    await expectRejectedClean('hf 超128MB', () => bridge.callTool('office_set_header_footer', { path: bigFile, header: 'h' }), /超过大小上限.*128/)
    await expectRejectedClean('hf output 目录前缀非法格式', () => bridge.callTool('office_set_header_footer', { path: goodDocx, header: 'h', output: path.join(workspaceDir, 'ok-out.txt') }), /output 扩展名必须是 \.docx/)

    // 合并错误矩阵
    const watchA = goodDocx, watchB = goodPptx
    const snapsBBefore = listSnapshots(settingsDir, docIdOf(watchB)).length
    await expectRejectedClean('merge 不存在', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, path.join(workspaceDir, 'missing.docx')] }), /文件不存在/)
    await expectRejectedClean('merge xlsx', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, xlsxPath] }), /仅支持/)
    await expectRejectedClean('merge 非zip', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, txtDocx] }), /不是有效的 Office 文档|zip/)
    await expectRejectedClean('merge 截断zip', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, truncDocx] }), /不是有效的 Office 文档|zip/)
    await expectRejectedClean('merge 超128MB', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, bigFile] }), /超过大小上限/)
    await expectRejectedClean('merge 内容互换扩展名伪装', () => bridge.callTool('office_merge_docs', { paths: [goodDocx, swappedDocx] }), /不能混合合并|实际/)
    assert.equal(listSnapshots(settingsDir, docIdOf(watchB)).length, snapsBBefore)

    // 拆分错误矩阵
    await expectRejectedClean('split 目录', () => bridge.callTool('office_split_doc', { path: workspaceDir }), /不是普通文件/)
    await expectRejectedClean('split xlsx', () => bridge.callTool('office_split_doc', { path: xlsxPath }), /仅支持/)
    await expectRejectedClean('split 非zip', () => bridge.callTool('office_split_doc', { path: txtDocx }), /不是有效的 Office 文档/)
    await expectRejectedClean('split 截断zip', () => bridge.callTool('office_split_doc', { path: truncDocx }), /不是有效的 Office 文档/)
    await expectRejectedClean('split 缺主部件', () => bridge.callTool('office_split_doc', { path: noMainDocx }), /缺少|不是有效的/)
    await expectRejectedClean('split 内容互换', () => bridge.callTool('office_split_doc', { path: swappedDocx }), /扩展名|实际/)
    await expectRejectedClean('split 超128MB', () => bridge.callTool('office_split_doc', { path: bigFile }), /超过大小上限/)

    // 源文件全部字节未变
    assert.equal(sha256(fs.readFileSync(goodDocx)), goodBeforeHash)
    assert.ok(fs.statSync(bigFile).size > 128 * 1024 * 1024)
  })

  test('5.11 非数字/非连续 rId、绝对与 ../ 形式 Target、嵌套 output 路径与 vendor 解析作用域', { timeout: 60000 }, async (t) => {
    const { bridge, workspaceDir } = await withOfflineBridge(t, 's5-5-11')
    const J = await loadZip()

    // 构造带非数字 rId（如 'imgKeyA'）与 '../media' / '/word/media' 形式 Target 的 docx
    const pA = path.join(workspaceDir, 'weird-rids.docx')
    const z = new J()
    z.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    z.file('word/media/pic.png', PNG_BYTES)
    z.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="imgKeyA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="./media/pic.png"/></Relationships>')
    z.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="imgKeyA"/></w:drawing></w:r><w:r><w:t>WEIRD</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>')
    fs.writeFileSync(pA, await z.generateAsync({ type: 'nodebuffer' }))

    // pA（非数字 rId）放第二个源文档：它进来必须 remap 成目标新 rId（基底 rId 保留）
    const pBase = path.join(workspaceDir, 'base.docx')
    fs.writeFileSync(pBase, await makeDocx(J, { sections: [{ paras: ['BASE'] }] }))
    const m = await bridge.callTool('office_merge_docs', {
      paths: [pBase, pA],
      output: path.join(workspaceDir, 'nested', 'deep', 'merged-out.docx'),
    })
    assert.equal(m.ok, true)
    assert.ok(m.output.endsWith(path.join('nested', 'deep', 'merged-out.docx')) && fs.existsSync(m.output))
    const { zip } = await assertPackageConsistent(J, fs.readFileSync(m.output), 'weird-rids-merged')
    const xml = await readXml(zip, 'word/document.xml')
    assert.ok(!xml.includes('imgKeyA'), '源侧非数字 rId 应已 remap 成目标 rels 里的新 Id')

    // vendor 裸名回退钩子只作用于 lib/vendor 内部：外部模块解析不存在的包仍照常抛 MODULE_NOT_FOUND
    const { createRequire } = await import('node:module')
    const outsideRequire = createRequire(path.join(workspaceDir, 'outside.js'))
    assert.throws(() => outsideRequire('this-package-definitely-does-not-exist-step5'), (e) => e && e.code === 'MODULE_NOT_FOUND')
  })
})
