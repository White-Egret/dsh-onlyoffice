// dsh-OnlyOffice 1.0.1 回归自检（测试机反馈的 5 个问题各钉一条）
//
// ① 设置页左栏标题 =「OnlyOffice 文档服务」；
// ② 「浏览…」选目录后输入框立即回填（browseDir 用响应里的 r.dir，不等 /status）；
// ③ 安装说明写「两次 UAC」；
// ④ 右侧栏 edito iframe 的容器有 height:100%（styles.docRoot），否则 iframe 高度=0 不显示；
// ⑤ 卸载后「清扫残余」仍可见（cleanupOffered 状态）。
import assert from 'node:assert'
import { readFileSync } from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))
const clientSrc = readFileSync(path.join(here, '..', 'client.js'), 'utf8')
const indexSrc = readFileSync(path.join(here, '..', 'index.js'), 'utf8')

// ① 左栏标题
assert.ok(clientSrc.includes("'nav.label': 'OnlyOffice 文档服务'"), '中文 nav.label 应为 OnlyOffice 文档服务')
assert.ok(clientSrc.includes("'nav.label': 'OnlyOffice Document Service'"), '英文 nav.label')
assert.ok(!clientSrc.includes("'nav.label': 'OnlyOffice 文档'"), '旧 nav.label 不应残留')

// ② browseDir 立刻回填
const browseBlock = clientSrc.slice(clientSrc.indexOf('const browseDir'), clientSrc.indexOf('if (!status) return'))
assert.ok(/setDirDraft\(r\.dir\)/.test(browseBlock), 'browseDir 应把响应 r.dir 写回 dirDraft')
// 代码行（非注释）里 setDirDraft(r.dir) 要出现在 refresh() 之前
const codeLines = browseBlock.split('\n').filter((l) => !l.trim().startsWith('//')).join('\n')
assert.ok(codeLines.indexOf('setDirDraft(r.dir)') < codeLines.indexOf('refresh()'), '先回填再刷新')

// ③ 两次 UAC 文案
assert.ok(clientSrc.includes('两次 UAC 提权确认'), '中文 packagesHtml 应写两次 UAC')
assert.ok(clientSrc.includes('two UAC prompts'), '英文 packagesHtml 应写 two UAC prompts')
assert.ok(!clientSrc.includes('会弹一次 UAC 提权确认。卸载不会'), '旧「一次 UAC」中文文案不应残留')

// ④ iframe 容器撑满高度
assert.ok(/docRoot:\s*\{[^}]*height:\s*'100%'/.test(clientSrc), 'styles.docRoot 必须 height:100%')
assert.ok(clientSrc.includes("style: styles.docRoot"), 'OfficeDocsBody 根容器要用 styles.docRoot')
assert.ok(/iframe:\s*\{[^}]*width:\s*'100%'/.test(clientSrc), 'iframe 样式')

// ⑤ cleanupOffered
assert.ok(indexSrc.includes('cleanupOffered'), 'index.js status 应带 cleanupOffered')
assert.ok(clientSrc.includes('s.cleanupOffered'), 'client 应在 s.installed 之外渲染清扫按钮')

console.log('OK   dsh-OnlyOffice 1.0.1 fix regression selftest passed')
