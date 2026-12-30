// tests/run.mjs —— dsh-onlyoffice Step 4 单进程 node:test 总入口
//
// 运行：node tests/run.mjs   或   npm test
//   直接 import 各 *.test.mjs 用例文件，由进程内的 node:test 执行（不 spawn 子进程、不用 node --test 自动发现）。
//   失败时 Node 自身以非零退出码结束并指出失败的子测试；本文件不手动 process.exit。
//   旧的 tests/selftest-*.mjs 与 scripts/selftest-*.mjs 保持原样，仍由 npm run selftest:all 运行，这里不 import 它们。

import { after } from 'node:test'
import { finalizeTestEnvironment } from './helpers/fake-ctx.mjs'

// Step 1 → Step 2 → Step 3（静态 import 会先执行各用例文件里的 test()/describe() 注册）
import './callback.test.mjs'
import './sessions.test.mjs'
import './snapshots-locks.test.mjs'
import './ooxml.test.mjs'
import './settings-routes.test.mjs'

// 全部用例结束后：等插件的 2s 卸载复核轮询收尾（DSH_HOME 此时仍是隔离空目录），再恢复环境并清理隔离目录。
after(async () => {
  await finalizeTestEnvironment()
})
