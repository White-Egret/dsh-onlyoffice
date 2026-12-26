// dsh-OnlyOffice 1.0.2 回归自检（本轮 2 项改动各钉一条）
//
// ① 任务卡在安装板块下面（不在页面顶部）；
// ② 插件被移出 profile 时自动卸载 OnlyOffice + 清扫残余：
//    · dispose 里调 scheduleUninstallCleanup；
//    · 判定用 profile manifests 的 dependencies（停用不误删）；
//    · 提权跑在 detached 的后台自进程（--cleanup-on-remove）。
import assert from 'node:assert'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const clientSrc = readFileSync(path.join(here, '..', 'client.js'), 'utf8')
const indexSrc = readFileSync(path.join(here, '..', 'index.js'), 'utf8')
const readme = readFileSync(path.join(here, '..', 'README.md'), 'utf8')
const readmeEn = readFileSync(path.join(here, '..', 'README.en.md'), 'utf8')

// ① 任务卡位置：安装卡（page.office 标题）在前，任务卡（page.task 标题）在后
const officeTitleAt = clientSrc.indexOf("t('page.office')")
const taskCardAt = clientSrc.indexOf("// ---- 任务卡")
assert.ok(officeTitleAt > 0, '应能找到安装板块标题')
assert.ok(taskCardAt > 0, '应能找到任务卡')
assert.ok(taskCardAt > officeTitleAt, '任务卡必须排在安装板块之后')
// 顶部不再有任务卡
const topRegion = clientSrc.slice(clientSrc.indexOf('return h(\'div\', { style: styles.root },'), officeTitleAt)
assert.ok(!topRegion.includes('page.task'), '任务卡不应再出现在安装板块之前')

// ② 自动卸载
assert.ok(indexSrc.includes('scheduleUninstallCleanup()'), 'dispose 里应调用 scheduleUninstallCleanup')
assert.ok(indexSrc.includes("readProfileManifests(homeDir())"), '应用真实 profile 清单判定')
assert.ok(indexSrc.includes('manifestsStillInstall(manifests, PKG_NAME)'), '应复核 dependencies 里是否还有本包')
assert.ok(indexSrc.includes('detached: true'), '提权清理应起脱离进程')
assert.ok(indexSrc.includes('--cleanup-on-remove'), '应有独立清理进程入口')
assert.ok(indexSrc.includes("process.argv.includes('--cleanup-on-remove')"), '入口应真的挂上')
// 只卸载本插件装的（用户自装的 OnlyOffice 不能被误删）
assert.ok(indexSrc.includes('installedByPlugin: true'), '安装流水线应记录 installedByPlugin')
assert.ok(indexSrc.includes('if (!s.installedByPlugin)'), '卸载前必须核对是不是本插件装的')

// 文档口径
assert.ok(readme.includes('连带卸载 OnlyOffice'), '中文 README 应写明移除插件会连带卸载')
assert.ok(readmeEn.includes('takes OnlyOffice with it'), '英文 README 应写明连带卸载')

// ---- 纯函数行为 ----
const mod = await import(pathToFileURL(path.join(here, '..', 'index.js')).href)
assert.equal(mod.manifestsStillInstall([{ dependencies: { 'dsh-onlyoffice': '1.0.3' } }], 'dsh-onlyoffice'), true, '依赖在 = 停用，必须留着')
assert.equal(mod.manifestsStillInstall([{ dependencies: { other: '1' } }], 'dsh-onlyoffice'), false, '依赖没了 = 真卸载')
assert.equal(mod.manifestsStillInstall([], 'dsh-onlyoffice'), false, '没有清单 = 不归我们')
assert.equal(mod.manifestsStillInstall([null, 'x', {}], 'dsh-onlyoffice'), false, '脏清单不应崩')

console.log('OK   dsh-OnlyOffice 1.0.2 regression selftest passed')
