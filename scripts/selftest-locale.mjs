// dsh-OnlyOffice 双语一致性测试（照 dsh-python-office-tools 的 selftest-locale.mjs 改写）
//
// 钉住：
//   ① client.js 内联字典 DICT 的 zh / en 键集完全相同、占位符一致；
//   ② client.js 里每个 t('…') 用到的键都在字典里；
//   ③ DICT 里没有无人使用的孤儿键（nav.label 除外——它由设置页 label 使用）；
//   ④ locale/zh.json 与 locale/en.json 的 meta.title / meta.description 齐备。
import assert from 'node:assert'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const clientSrc = readFileSync(path.join(here, 'client.js'), 'utf8')

const dictStart = clientSrc.indexOf('const DICT = {')
assert.ok(dictStart > -1, 'client.js 里应能找到内联字典 DICT')
const braceStart = clientSrc.indexOf('{', dictStart)
let depth = 0
let braceEnd = -1
for (let i = braceStart; i < clientSrc.length; i += 1) {
  const c = clientSrc[i]
  if (c === '{') depth += 1
  else if (c === '}') { depth -= 1; if (depth === 0) { braceEnd = i; break } }
}
const dictSrc = clientSrc.slice(braceStart, braceEnd + 1)
const DICT = eval(`(${dictSrc})`)

const zhKeys = Object.keys(DICT.zh).sort()
const enKeys = Object.keys(DICT.en).sort()
assert.deepEqual(zhKeys, enKeys, 'zh 与 en 的键集必须完全一致')
for (const k of zhKeys) {
  assert.equal(typeof DICT.zh[k], 'string', `zh.${k}`)
  assert.ok(DICT.zh[k].trim().length > 0, `zh.${k} 不应为空`)
  assert.equal(typeof DICT.en[k], 'string', `en.${k}`)
  assert.ok(DICT.en[k].trim().length > 0, `en.${k} 不应为空`)
  const ph = (s) => (String(s).match(/\{(\w+)\}/g) || []).sort()
  assert.deepEqual(ph(DICT.zh[k]), ph(DICT.en[k]), `占位符不一致：${k}`)
}

// every t('...') / tr('...') used in client.js must exist
const used = new Set()
for (const m of clientSrc.matchAll(/\btr?\('([^']+)'/g)) used.add(m[1])
for (const k of used) {
  assert.ok(DICT.zh[k] !== undefined, `client.js 用到的键 ${k} 不在字典里`)
  assert.ok(DICT.en[k] !== undefined, `client.js 用到的键 ${k} 不在英文字典里`)
}

// orphan check: all page.* must be used; nav.label allowed
const orphan = zhKeys.filter((k) => k.startsWith('page.') && !used.has(k))
assert.deepEqual(orphan, [], `字典里有未被使用的键：${orphan.join(', ')}`)

// page.browserFail was reserved for the browse error path; client uses it in EditWithOfficeAction via tr() already.


// locale JSON meta fields
for (const lang of ['zh', 'en']) {
  const j = JSON.parse(readFileSync(path.join(here, 'locale', `${lang}.json`), 'utf8'))
  assert.ok(j.meta && j.meta.title && j.meta.title.trim(), `locale/${lang}.json meta.title`)
  assert.ok(j.meta && j.meta.description && j.meta.description.trim(), `locale/${lang}.json meta.description`)
  assert.ok(j.nav && j.nav.label, `locale/${lang}.json nav.label`)
  assert.equal(j.nav.label, DICT[lang]['nav.label'], `locale/${lang}.json nav.label 与内联字典不一致`)
}

console.log(`OK   dsh-OnlyOffice locale selftest（${zhKeys.length} 个键 · zh/en 一致 · 无裸 key）`)
