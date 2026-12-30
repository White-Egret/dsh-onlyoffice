// 回归自检：dispose 时 stageCleanupRunner 必须把 lib/ 下所有 .js 一起复制进 .cleanup-runner。
//
// 背景（2026-12-27）：Step 2 给 index.js 顶层加了 `import { … } from './lib/session-store.js'`，
// 但 stageCleanupRunner 原来只拷 lib/office-install.js 一个文件。插件被移除后脱离进程运行的
// `index.js --cleanup-on-remove` 会在模块加载期 ERR_MODULE_NOT_FOUND，自动卸载 OnlyOffice
// 整个失效（该失败只写进 plugin.log，用户看不见）。现在改为复制 lib/*.js 全目录，本自检钉住它。
//
// 做法：mock ctx 调 apply()（有 jwtSecret），拿到 effect disposer；调用 disposer（只触发同步
// staging，不真起清理进程），检查 <settingsDir>/.cleanup-runner/lib 里每个 index.js 顶层 import
// 的 `./lib/*.js` 都存在、且副本可以被 node 独立 import。
import assert from 'node:assert'
import { existsSync, mkdirSync, readdirSync, readFileSync, rmSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const root = path.join(here, '..')
const tmp = path.join(here, '.tmp-runner-stage')
rmSync(tmp, { recursive: true, force: true })
mkdirSync(tmp, { recursive: true })
process.env.DSH_HOME = path.join(tmp, 'home')

const indexSrc = readFileSync(path.join(root, 'index.js'), 'utf8')
// index.js 顶层（静态）相对 import 的 ./lib/*.js 必须全在副本里
const libImports = [...indexSrc.matchAll(/^import\s+[\s\S]*?from\s+'\.\/lib\/([\w.-]+\.js)'\s*$/gm)].map((m) => m[1])
assert.ok(libImports.length >= 2, `应能从 index.js 顶层读出至少 2 个 ./lib/*.js import，实际 ${JSON.stringify(libImports)}`)
assert.ok(libImports.includes('session-store.js'), 'index.js 顶层应 import ./lib/session-store.js（Step 2）')
assert.ok(libImports.includes('office-install.js'), 'index.js 顶层应 import ./lib/office-install.js')

let disposer = null
const ctx = {
  logger: { info: () => {}, warn: () => {}, error: () => {} },
  tools: { register: () => () => {} },
  webServer: { register: () => () => {} },
  reflect: { get: () => undefined },
  effect: (fn) => { disposer = fn(); return () => {} },
}
const mod = await import(pathToFileURL(path.join(root, 'index.js')).href)
mod.apply(ctx, { jwtSecret: 'test-secret', settingsDir: path.join(tmp, 'settings'), docPort: 39777, docserverUrl: 'http://127.0.0.1:1' })
const disposeFn = await disposer
assert.equal(typeof disposeFn, 'function', 'effect 应返回 disposer')

// disposer 内会同步 stage 运行器（之后才起 2s 轮询 timer，未落盘就判停用）；调用后立刻检查。
try { disposeFn() } catch { /* 忽略非本检查关心的清理错误 */ }

const runner = path.join(tmp, 'settings', '.cleanup-runner')
assert.ok(existsSync(path.join(runner, 'index.js')), '应已 stage .cleanup-runner/index.js')
assert.ok(existsSync(path.join(runner, 'package.json')), '应已写 .cleanup-runner/package.json（type:module）')
assert.equal(JSON.parse(readFileSync(path.join(runner, 'package.json'), 'utf8')).type, 'module')
const libFiles = readdirSync(path.join(runner, 'lib'))
for (const f of libImports) {
  assert.ok(libFiles.includes(f), `.cleanup-runner/lib 必须含 index.js 顶层 import 的 ${f}（实际：${libFiles.join(', ')}）`)
}
// 目录里的源码 .js 应全部被复制（不只 import 名单里的）
const srcLib = readdirSync(path.join(root, 'lib')).filter((f) => f.endsWith('.js'))
for (const f of srcLib) assert.ok(libFiles.includes(f), `.cleanup-runner/lib 应含 lib/${f}`)

// 副本能被 node 独立加载（import 解析全通）——等价于脱离进程能跑起来的第一步
const staged = await import(pathToFileURL(path.join(runner, 'index.js')).href)
assert.equal(typeof staged.apply, 'function', '副本 index.js 应可独立 import 并导出 apply')

rmSync(tmp, { recursive: true, force: true })
assert.ok(!existsSync(tmp), '临时目录应已删除')
console.log('OK   dsh-OnlyOffice runner-stage regression selftest passed (lib copied: ' + libFiles.join(', ') + ')')
