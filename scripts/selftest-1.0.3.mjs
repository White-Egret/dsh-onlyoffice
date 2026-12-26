// dsh-OnlyOffice 1.0.3 回归自检（用户反馈：插件页「已卸载」只是注销插件，用户误读成
// OnlyOffice 已卸载；而真正的卸载在 20 秒死等之后才开始，第一次 UAC 来得太晚）
//
// ① 复核从固定 20 秒改为 2 秒轮询（pnpm remove 一落盘立刻开卸）；
// ② 独立清理进程用系统通知播报「开始卸载（将弹两次 UAC）/ 卸载完成」，
//    「完成」信号只在两次提权都跑完后出现；
// ③ 通知用 NotifyIcon 气球（Win11 对无包标识进程的 WinRT toast 抛 0x80073D54，真机实测）。
import assert from 'node:assert'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const indexSrc = readFileSync(path.join(here, '..', 'index.js'), 'utf8')

// ① 轮询复核
assert.ok(indexSrc.includes('setInterval'), '卸载复核应改为 setInterval 轮询')
assert.ok(/POLL_MS = 2_000/.test(indexSrc), '轮询间隔 2 秒')
assert.ok(/MAX_MS = 120_000/.test(indexSrc), '轮询上限 120 秒（超时仍见依赖 = 停用）')
assert.ok(!/DELAY_MS = 20_000/.test(indexSrc), '固定 20 秒死等不应残留')
// 停用路径安全不变：超时清运行器、不动环境
assert.ok(indexSrc.includes('判定为停用/重载，OnlyOffice 保持原样'), '停用判定日志')

// ② 系统通知：开始 / 完成 / 失败 三个信号
assert.ok(indexSrc.includes('正在卸载 OnlyOffice：将弹两次 UAC 提权确认'), '开始通知（讲明两次 UAC）')
assert.ok(indexSrc.includes('卸载完成：OnlyOffice 已移除，残余已清扫'), '完成通知')
assert.ok(indexSrc.includes('卸载未全部完成'), '失败通知')
// 完成通知必须在设置目录删除之前（删了就没日志可查了）—— 顺序检查
const doneToastAt = indexSrc.indexOf("showToast('OnlyOffice 文档服务', '卸载完成")
const rmSettingsAt = indexSrc.indexOf('rmSync(dir, { recursive: true, force: true })', doneToastAt)
assert.ok(rmSettingsAt > 0 && rmSettingsAt > doneToastAt, '先发完成通知、再删设置目录')

// ③ 通知实现：气球，不是 WinRT toast
assert.ok(indexSrc.includes('ShowBalloonTip'), '应用 NotifyIcon 气球通知')
assert.ok(!/CreateToastNotifier/.test(indexSrc.replace(/\/\/[^\n]*/g, '').replace(/\/\*[\s\S]*?\*\//g, '')), '代码里不应再调用 WinRT toast（注释里的记录除外）')
assert.ok(indexSrc.includes('Start-Sleep -Seconds 6'), '气球显示期间进程要保持存活')

// 既有保护不回退
assert.ok(indexSrc.includes('stageCleanupRunner'), 'dispose 时同步复制运行器（1.0.2 的修复）')
assert.ok(indexSrc.includes('installedByPlugin'), '只卸载本插件装的 OnlyOffice')
assert.ok(indexSrc.includes('detached: true'), '提权清理仍是脱离进程')

console.log('OK   dsh-OnlyOffice 1.0.3 regression selftest passed')
