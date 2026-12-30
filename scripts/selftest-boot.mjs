// dsh-OnlyOffice 启动冒烟测试（mock ctx，无网络/无副作用）
//
// 验证 apply() 在「没配 jwtSecret」的冷启动路径下：不抛异常、注册 7 条设置页路由、
// 不注册任何工具（安静降级）、返回清理函数。
import assert from 'node:assert'
import { mkdirSync, rmSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

// 用工作区内的临时目录（沙箱下 os.tmpdir() 可能不可写）
const here = path.dirname(fileURLToPath(import.meta.url))
const dir = path.join(here, '..', '.selftest-tmp')
rmSync(dir, { recursive: true, force: true })
mkdirSync(dir, { recursive: true })
process.env.DSH_HOME = dir

const mod = await import('../index.js')
const { apply, inject } = mod

/** 模拟 Cordis 的 ctx.effect：立刻调用回调 → 回调返回 cleanup（或 Promise[cleanup]）→ 返回可调用的 disposer。 */
function makeCtx(rec) {
  const disposers = []
  const ctx = {
    ...rec,
    effect: (fn) => {
      let r = fn()
      disposers.push(r)
      return async () => {
        const c = await r
        if (typeof c === 'function') await c()
      }
    },
  }
  ctx._effects = disposers
  ctx._dispose = async () => {
    for (const d of disposers) {
      try {
        const c = await d
        if (typeof c === 'function') await c()
      } catch { /* ignore */ }
    }
  }
  return ctx
}

const calls = { tools: [], routes: [], logs: [] }
const ctx = makeCtx({
  logger: { info: (s) => calls.logs.push(s), warn: (s) => calls.logs.push(s), error: (s) => calls.logs.push(s) },
  tools: { register: (t) => { calls.tools.push(t.name); return () => {} } },
  webServer: { register: (d) => { calls.routes.push(d.path); return () => {} } },
  reflect: { get: () => undefined },
})

const dispose = apply(ctx, { settingsDir: path.join(dir, 'dsh-onlyoffice') })
assert.equal(typeof dispose, 'function')
assert.deepEqual(inject, ['tools', 'webServer'])
assert.equal(calls.routes.length, 7, '应注册 7 条设置页路由，实际 ' + JSON.stringify(calls.routes))
assert.ok(calls.routes.includes('/dsh-onlyoffice/status'))
assert.ok(calls.routes.includes('/dsh-onlyoffice/install'))
assert.equal(calls.tools.length, 0, '没有 jwtSecret 时应该安静降级、不注册工具')
await ctx._dispose()

// ---- 有 jwtSecret 时应注册 15 个工具（旧 6 个 + Step 3 的快照/软锁 6 个 + Step 5 结构工具 3 个） ----
const calls2 = { tools: [], routes: [] }
const ctx2 = makeCtx({
  logger: { info: () => {}, warn: () => {}, error: () => {} },
  tools: { register: (t) => { calls2.tools.push(t.name); return () => {} } },
  webServer: { register: (d) => { calls2.routes.push(d.path); return () => {} } },
  reflect: { get: () => undefined },
})
apply(ctx2, { jwtSecret: 'test-secret', settingsDir: path.join(dir, 'dsh-onlyoffice2'), docPort: 3517 })
await ctx2._effects[0]
assert.deepEqual([...calls2.tools].sort(), ['office_convert', 'office_forcesave', 'office_generate', 'office_lock', 'office_lock_status', 'office_merge_docs', 'office_open', 'office_read_text', 'office_restore_snapshot', 'office_set_header_footer', 'office_snapshot', 'office_snapshot_list', 'office_split_doc', 'office_status', 'office_unlock'])
await ctx2._dispose()

rmSync(dir, { recursive: true, force: true })
console.log('OK   dsh-OnlyOffice boot smoke test passed')
