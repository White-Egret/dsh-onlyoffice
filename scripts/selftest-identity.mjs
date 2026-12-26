// dsh-onlyoffice 包名一致性自检
//
// 包名从 dsh-OnlyOffice 改成 dsh-onlyoffice 时，下面这些「身份」必须一起走：
//   · package.json name（npm / profile dependencies 的键）
//   · cordis.patch.yml 行的 id 与 name（name = 模块说明符，必须等于包名）
//   · client.js 的 window.__ModuleLoader__.load({ id })（必须等于包名，否则浏览器半身不挂载）
//   · client.js 的 PKG_ID（右侧栏 tab 类型 / slot key）与 plugins.bundle.config 的 id/key（按包名索引）
//   · index.js 的 PKG_NAME（卸载时复核 dependencies 里还有没有本包）
// 而界面可见文案（nav.label / displayName / locale meta.title）不随包名改。
import assert from 'node:assert'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const root = path.join(here, '..')
const read = (f) => readFileSync(path.join(root, f), 'utf8')

const pkg = JSON.parse(read('package.json'))
assert.equal(pkg.name, 'dsh-onlyoffice', 'package.json name 必须是全小写 dsh-onlyoffice')
assert.ok(/^(?:@[a-z0-9][a-z0-9._~-]*\/)?[a-z0-9][a-z0-9._~-]*$/.test(pkg.name), 'name 必须是合法的 npm 包名（全小写）')

const patch = read('cordis.patch.yml')
assert.ok(/^\s*- id: dsh-onlyoffice\s*$/m.test(patch), 'cordis.patch.yml 行的 id 应为 dsh-onlyoffice')
assert.ok(/^\s+name: 'dsh-onlyoffice'\s*$/m.test(patch), 'cordis.patch.yml 行的 name 应等于包名 dsh-onlyoffice')
assert.ok(patch.includes('displayName: OnlyOffice 文档服务（dsh-OnlyOffice）'), 'cordis displayName（UI 文案）保持不变')

const client = read('client.js')
assert.ok(client.includes("id: 'dsh-onlyoffice',"), 'Client 模块注册 id 应等于包名')
assert.ok(!client.includes("id: 'dsh-OnlyOffice'"), 'Client 模块注册里不应残留旧包名')
assert.ok(client.includes("const PKG_ID = 'dsh-onlyoffice'"), 'PKG_ID 应改为 dsh-onlyoffice')
assert.ok(client.includes("name: 'plugins.bundle.config', id: PKG_ID, key: PKG_ID"), 'plugins.bundle.config 的 id/key 必须等于包名（走 PKG_ID）')
assert.ok(!client.includes("'plugins.bundle.config', id: 'dsh-OnlyOffice'"), 'bundle.config 不应残留旧包名')
assert.ok(client.includes("'nav.label': 'OnlyOffice 文档服务'"), '中文左栏标题不变')
assert.ok(client.includes("'nav.label': 'OnlyOffice Document Service'"), '英文左栏标题不变')

const index = read('index.js')
assert.ok(index.includes("const PKG_NAME = 'dsh-onlyoffice'"), 'index.js PKG_NAME 应等于包名（卸载复核 dependencies 用）')
assert.ok(index.includes('manifestsStillInstall(manifests, PKG_NAME)'), '卸载复核仍用 PKG_NAME')

for (const [file, expected] of [
  ['locale/zh.json', 'OnlyOffice 文档服务（dsh-OnlyOffice）'],
  ['locale/en.json', 'OnlyOffice Document Service (dsh-OnlyOffice)'],
]) {
  const j = JSON.parse(read(file))
  assert.equal(j.meta.title, expected, `${file} meta.title（UI 文案）保持不变`)
}

console.log('OK   dsh-onlyoffice package identity selftest passed')
