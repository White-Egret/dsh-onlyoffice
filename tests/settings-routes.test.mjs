// tests/settings-routes.test.mjs —— 设置页 HTTP 路由的 POST 来源校验（node:test）
//
// 通过真实 apply() 注册的路由 + 真实 127.0.0.1 HTTP server 验证 guardPost：
//   · DSH Desktop 页面位于 dsh-app://app，protocol.handle 的 forwardWebRequest 会删掉
//     host / origin / cookie / sec-fetch-site 并写入宿主私有 Cookie，只保留 Referer: dsh-app://app/。
//     这类请求（已过宿主 webServer 鉴权与 isTrustedApiRequest）必须放行，不能误判为跨站。
//   · 浏览器直连 http://127.0.0.1:<port> 的正常同源 POST 放行。
//   · 跨站 sec-fetch-site、外部 Origin / Referer、Origin: null 等仍返回 403。

import { after, describe, test } from 'node:test'
import assert from 'node:assert/strict'
import http from 'node:http'
import { loadSettings } from '../index.js'
import { finalizeTestEnvironment, makeTempRoot, removeTempRoot, request, startOfficeBridge } from './helpers/fake-ctx.mjs'

after(async () => {
  await finalizeTestEnvironment()
})

async function setup(t) {
  const root = makeTempRoot('settings-routes')
  const bridge = await startOfficeBridge({
    jwtSecret: 'settings-routes-test-secret',
    docserverUrl: 'http://127.0.0.1:1',
    settingsDir: `${root}\\settings`,
    workspaceDir: `${root}\\docs`,
  })
  t.after(async () => {
    await bridge.dispose()
    removeTempRoot(root)
  })

  // 只挂设置页路由（绝不自动触发 /install 等真实任务，测试全部打 /install-dir）。
  const server = http.createServer((req, res) => {
    const pathname = new URL(req.url || '/', 'http://127.0.0.1').pathname
    const route = bridge.routes.find((r) => r.kind === 'exact' && r.path === pathname)
    if (!route) { res.statusCode = 404; res.end(); return }
    Promise.resolve(route.handler(req, res)).catch((e) => {
      if (!res.writableEnded) { res.statusCode = 500; res.end(String(e?.message || e)) }
    })
  })
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
  t.after(() => new Promise((resolve) => {
    server.closeAllConnections?.()
    server.close(() => resolve())
  }))

  const port = server.address().port
  const targetDir = `D:\\Programs\\OnlyOffice-Guard-Test-${port}`
  const postDir = (headers = {}, dir = targetDir) => request(port, 'POST', '/dsh-onlyoffice/install-dir', {
    headers: { 'Content-Type': 'application/json', ...headers },
    body: JSON.stringify({ dir }),
  })
  return { port, targetDir, settingsDir: `${root}\\settings`, postDir }
}

describe('设置页 POST 来源校验（guardPost）', () => {
  test('DSH Desktop dsh-app://app 转发形态放行（无 Origin/sec-fetch-site，Referer=dsh-app://app/）', async (t) => {
    const { targetDir, postDir } = await setup(t)
    // 请求头形状来自对 app.asar/lib/main.js forwardWebRequest 的原样模拟结果
    const r = await postDir({
      referer: 'dsh-app://app/',
      'sec-fetch-mode': 'cors',
      'sec-fetch-dest': 'empty',
    })
    assert.equal(r.status, 200, `桌面端转发不应 403：${r.text}`)
    assert.deepEqual(r.json, { ok: true, dir: targetDir })
  })

  test('缺少 Origin/Referer/sec-fetch-site 的本机已认证调用放行', async (t) => {
    const { targetDir, postDir } = await setup(t)
    const r = await postDir({ 'sec-fetch-mode': 'cors' })
    assert.equal(r.status, 200, `无来源头的本机调用应放行：${r.text}`)
    assert.equal(r.json.dir, targetDir)
  })

  test('浏览器直连同源（sec-fetch-site=same-origin、匹配 Origin/Referer）放行', async (t) => {
    const { port, targetDir, postDir } = await setup(t)
    const origin = `http://127.0.0.1:${port}`
    const r1 = await postDir({ 'sec-fetch-site': 'same-origin', origin, referer: `${origin}/` })
    assert.equal(r1.status, 200)
    const r2 = await postDir({ origin })
    assert.equal(r2.status, 200)
    assert.equal(r2.json.dir, targetDir)
  })

  test('跨站与来源不符的请求仍然 403，且不修改设置', async (t) => {
    const { port, targetDir, settingsDir, postDir } = await setup(t)
    const before = `D:\\Programs\\OnlyOffice-Before-Guard`
    assert.equal((await postDir({ origin: `http://127.0.0.1:${port}` }, before)).status, 200)
    const cases = [
      { 'sec-fetch-site': 'cross-site', origin: 'https://evil.example', referer: 'https://evil.example/' },
      { 'sec-fetch-site': 'same-site' },
      { origin: 'https://evil.example' },
      { origin: 'http://localhost:1' },
      { origin: 'null' },
      { referer: 'https://evil.example/page' },
      { referer: 'dsh-app://evil/' },
      { origin: 'https://evil.example', referer: 'dsh-app://app/' },
    ]
    for (const headers of cases) {
      const r = await postDir(headers)
      assert.equal(r.status, 403, `应拒绝 ${JSON.stringify(headers)}，实际 ${r.status} ${r.text}`)
    }
    assert.equal(loadSettings(settingsDir).installDir, before, '被拒绝的请求不得改写已保存的安装位置')
    assert.ok(targetDir)
  })

  test('非 POST 方法返回 405', async (t) => {
    const { port } = await setup(t)
    const r = await request(port, 'GET', '/dsh-onlyoffice/install-dir')
    assert.equal(r.status, 405)
  })
})
