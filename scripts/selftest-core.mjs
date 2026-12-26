// dsh-OnlyOffice 纯函数自检（无网络、无副作用）
//
// 钉住从 DSH-Desktop office.rs 移植过来的那批纯函数：解析、校验、合并、脚本拼装。
// 跑：node scripts/selftest-core.mjs
import assert from 'node:assert'
import {
  cleanupScriptBody,
  configScriptBody,
  encodePowershellCommand,
  existingSecretOf,
  installScriptBody,
  mergeLocalJson,
  needsFullRestart,
  newOfficeSecret,
  parseResultCode,
  parseUninstallReg,
  patchOfficeBundleConfig,
  psQuote,
  pickPathLine,
  uninstallScriptBody,
  validateOfficeInstallDir,
} from '../lib/office-install.js'

let n = 0
const ok = (name) => { n += 1; console.log(`ok ${n} - ${name}`) }

// ---- parseUninstallReg（照 office.rs 单测的 REG_SAMPLE） ----
const REG_SAMPLE = [
  'HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\ONLYOFFICE DocumentServer_is1',
  '    DisplayName    REG_SZ    ONLYOFFICE Document Server 10.0.0',
  '    DisplayVersion    REG_SZ    10.0.0.169',
  '    InstallLocation    REG_SZ    D:\\Programs\\ONLYOFFICE\\DocumentServer\\',
  '    UninstallString    REG_SZ    "D:\\Programs\\ONLYOFFICE\\DocumentServer\\unins001.exe"',
].join('\r\n')
{
  const p = parseUninstallReg(REG_SAMPLE)
  assert.equal(p.version, '10.0.0.169')
  assert.equal(p.installDir, 'D:\\Programs\\ONLYOFFICE\\DocumentServer')
  assert.equal(p.uninstaller, 'D:\\Programs\\ONLYOFFICE\\DocumentServer\\unins001.exe')
  ok('parseUninstallReg 提取三个值')
}
{
  const p = parseUninstallReg('ERROR: The system was unable to find')
  assert.equal(p.version, ''); assert.equal(p.installDir, ''); assert.equal(p.uninstaller, '')
  ok('parseUninstallReg 对垃圾输出返回空')
}

// ---- validateOfficeInstallDir ----
assert.equal(validateOfficeInstallDir(''), '')
assert.equal(validateOfficeInstallDir('   '), '')
assert.equal(validateOfficeInstallDir('C:\\Program Files\\ONLYOFFICE\\DocumentServer'), 'C:\\Program Files\\ONLYOFFICE\\DocumentServer')
for (const bad of ['C:\\Windows\\OnlyOffice', 'C:\\ProgramData\\OnlyOffice', 'C:\\Program Files', 'D:\\', 'relative\\path', '\\\\server\\share\\onlyoffice']) {
  assert.throws(() => validateOfficeInstallDir(bad), undefined, `应当拒绝 ${bad}`)
}
assert.throws(() => validateOfficeInstallDir('D:\\' + 'a'.repeat(260)), /太长/)
ok('validateOfficeInstallDir 规则（空/合法/系统目录/盘根/相对/UNC/超长）')

// ---- mergeLocalJson ----
{
  const v = JSON.parse(mergeLocalJson('', 'abc123'))
  assert.equal(v['request-filtering-agent'].allowPrivateIPAddress, true)
  assert.equal(v['request-filtering-agent'].allowMetaIPAddress, true)
  assert.equal(v.services.CoAuthoring.token.enable.browser, true)
  assert.equal(v.services.CoAuthoring.token.enable.request.inbox, true)
  assert.equal(v.services.CoAuthoring.token.enable.request.outbox, true)
  assert.equal(v.services.CoAuthoring.secret.inbox.string, 'abc123')
  assert.equal(v.services.CoAuthoring.secret.outbox.string, 'abc123')
  assert.equal(v.services.CoAuthoring.secret.session.string, 'abc123')
  ok('mergeLocalJson 空输入建出全部必需键')
}
{
  const existing = JSON.stringify({ services: { CoAuthoring: { server: { port: '8000' } } }, license: { license_file: 'C:/ProgramData/ONLYOFFICE/Data/license.lic' }, wopi: { enable: false } })
  const v = JSON.parse(mergeLocalJson(existing, 's3cret'))
  assert.equal(v.services.CoAuthoring.server.port, '8000')
  assert.equal(v.license.license_file, 'C:/ProgramData/ONLYOFFICE/Data/license.lic')
  assert.equal(v.wopi.enable, false)
  assert.equal(v.services.CoAuthoring.secret.outbox.string, 's3cret')
  ok('mergeLocalJson 保留安装器写的键')
}
{
  const v = JSON.parse(mergeLocalJson('{"services":"oops"}', 'k'))
  assert.equal(v.services.CoAuthoring.secret.inbox.string, 'k')
  assert.throws(() => mergeLocalJson('{not json', 'k'))
  ok('mergeLocalJson 容忍非对象节点、拒绝坏 JSON')
}

// ---- existingSecretOf / newOfficeSecret ----
assert.equal(existingSecretOf('{"services":{"CoAuthoring":{"secret":{"inbox":{"string":"old-key"}}}}}'), 'old-key')
assert.equal(existingSecretOf('{"services":{}}'), null)
assert.equal(existingSecretOf('garbage'), null)
{
  const s = newOfficeSecret()
  assert.equal(s.length, 32)
  assert.match(s, /^[0-9a-f]{32}$/)
  ok('existingSecretOf + newOfficeSecret')
}

// ---- patchOfficeBundleConfig ----
const PATCH = "# comment kept\n- id: dsh-OnlyOffice\n  config:\n    docserverUrl: ''\n    jwtSecret: ''\n    docPort: 0\n    workspaceDir: ''\n"
{
  const out = patchOfficeBundleConfig(PATCH, 'http://127.0.0.1:8080', 'sec', 3310, 'D:\\docs')
  assert.ok(out.includes("docserverUrl: 'http://127.0.0.1:8080'"))
  assert.ok(out.includes("jwtSecret: 'sec'"))
  assert.ok(out.includes('docPort: 3310'))
  assert.ok(out.includes("workspaceDir: 'D:\\docs'"))
  assert.ok(out.includes('# comment kept'))
  assert.equal(out, patchOfficeBundleConfig(out, 'http://127.0.0.1:8080', 'sec', 3310, 'D:\\docs'))
  const esc = patchOfficeBundleConfig(PATCH, 'http://127.0.0.1:8080', "it's", 3310, "D:\\o'brien")
  assert.ok(esc.includes("jwtSecret: 'it''s'"))
  assert.ok(esc.includes("workspaceDir: 'D:\\o''brien'"))
  ok('patchOfficeBundleConfig 四键替换 / 幂等 / 单引号转义')
}

// ---- parseResultCode ----
assert.equal(parseResultCode('CODE\t0\n'), 0)
assert.equal(parseResultCode('CODE\t1622\n'), 1622)
assert.equal(parseResultCode('ERR\tboom\n'), null)
assert.equal(parseResultCode(''), null)
ok('parseResultCode')

// ---- needsFullRestart ----
assert.ok(needsFullRestart("curl: (33) HTTP server doesn't seem to support byte ranges. Cannot resume."))
assert.ok(needsFullRestart('curl: (22) The requested URL returned error: 416'))
assert.ok(!needsFullRestart('curl: (28) Operation too slow. Less than 10240 bytes/sec transferred the last 60 seconds'))
assert.ok(!needsFullRestart('curl: (35) schannel: next InitializeSecurityContext failed: CRYPT_E_REVOCATION_OFFLINE (0x80092013)'))
assert.ok(!needsFullRestart(''))
ok('needsFullRestart 只在 33/416 时为真')

// ---- 脚本拼装（照 office.rs 单测） ----
{
  const body = installScriptBody('D:\\temp\\onlyoffice.exe', 'D:\\Programs\\ONLYOFFICE\\DocumentServer', 8080, 'D:\\temp\\install.log')
  assert.ok(body.includes("Start-Process -FilePath 'D:\\temp\\onlyoffice.exe'"))
  assert.ok(body.includes('/DIR="D:\\Programs\\ONLYOFFICE\\DocumentServer"'))
  assert.ok(body.includes('/DS_PORT=8080'))
  assert.ok(body.includes('/SILENT'))
  assert.ok(body.includes('/LOG='))
  assert.ok(body.startsWith("$ErrorActionPreference"))
  ok('installScriptBody 嵌目录/端口/SILENT/LOG')
}
{
  const body = configScriptBody('C:\\temp\\local.json.merged', 'D:\\DS\\config\\local.json')
  assert.ok(body.includes("Copy-Item -LiteralPath 'D:\\DS\\config\\local.json'"))
  assert.ok(body.includes('Restart-Service -Force'))
  assert.ok(body.includes('*ONLYOFFICE*'))
  ok('configScriptBody 拷贝 + 重启 ONLYOFFICE 服务')
}
{
  const body = uninstallScriptBody('D:\\x\\unins001.exe')
  assert.ok(body.includes("Start-Process -FilePath 'D:\\x\\unins001.exe'"))
  assert.ok(body.includes('/VERYSILENT'))
  assert.ok(body.includes('/NORESTART'))
  const c = cleanupScriptBody(['D:\\a', "C:\\o'b"])
  assert.ok(c.includes("$p = 'C:\\o''b'"))
  assert.ok(c.includes('Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT'))
  ok('uninstallScriptBody / cleanupScriptBody')
}
{
  assert.equal(psQuote("a'b"), "'a''b'")
  const enc = encodePowershellCommand('abc')
  assert.equal(Buffer.from(enc, 'base64').toString('utf16le'), 'abc')
  ok('psQuote + encodePowershellCommand（UTF-16LE Base64）')
}

// ---- pickPathLine（npm config get cache 输出） ----
assert.equal(pickPathLine('npm warn something\nC:\\Users\\a\\AppData\\Local\\npm-cache\n'), 'C:\\Users\\a\\AppData\\Local\\npm-cache')
assert.equal(pickPathLine('npm config get cache\n'), null)
assert.equal(pickPathLine('undefined'), null)
ok('pickPathLine 取最后一条绝对路径行')

console.log(`\nOK   dsh-OnlyOffice core selftest: ${n} assertions passed`)
