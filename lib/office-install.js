// dsh-OnlyOffice —— OnlyOffice Document Server 安装器（Node 移植自 DSH-Desktop office.rs）
//
// 溯源：本文件是 DSH-Desktop（https://github.com/White-Egret/DSH-Desktop）
// src-tauri/src/office.rs 中「安装/卸载/探测」职责的 Node 改写 —— 原桌面端「安装/卸载」
// 弹窗的 OnlyOffice 块做的全部事情，现在归插件自己：注册表探测 / 服务探测 / 磁盘与
// 端口预检 / 874 MB 安装包下载（断点续传）/ 大小+SHA-256+Authenticode 三道校验 /
// 提权静默安装 / local.json 合并 / 服务重启 / 健康等待 / 卸载 / 残余清扫 / 安装包缓存。
//
// 只依赖 node: 内置模块（零 npm 依赖 —— 与宿主同一纪律：profile 的 node_modules 里
// 没有 @deepseek-ai/*，顶层 import 裸包名会让整包在模块加载期 ERR_MODULE_NOT_FOUND）。
//
// 钉死的认证值来自桌面版 P0 认证（2026-11-04）：官方下载地址、文件大小
// 916,210,008 字节、SHA-256、Authenticode 签发者、四个 Windows 服务名、卸载键。

import { execFile } from 'node:child_process'
import crypto from 'node:crypto'
import {
  copyFileSync, createReadStream, createWriteStream, existsSync, linkSync, mkdirSync,
  readFileSync, readdirSync, rmSync, statSync, writeFileSync,
} from 'node:fs'
import http from 'node:http'
import https from 'node:https'
import net from 'node:net'
import os from 'node:os'
import path from 'node:path'

// ---------- 钉死的认证值（照 office.rs） ----------

export const OFFICE_DOWNLOAD_URL =
  'https://download.onlyoffice.com/install/documentserver/windows/onlyoffice-documentserver.exe'
/** 认证过的 SHA-256（小写）。上游换包必须重走人工认证，绝不静默信任新字节。 */
export const OFFICE_INSTALLER_SHA256 =
  '5106656fe128828f17d636bd784c2a24ae1be5d95563635df7fcce1e531d1cc5'
/** 认证过的文件大小（字节）；先于哈希生效。 */
export const OFFICE_INSTALLER_BYTES = 916_210_008
/** Authenticode 签发者主体前缀。 */
export const OFFICE_SIGNER_CN = 'CN=Ascensio System SIA'
export const OFFICE_MANUAL_PAGE =
  'https://helpcenter.onlyoffice.com/docs/installation/docs-community-install-windows.aspx'

/** 四个 Windows 服务的实际名字（官方文档写的 ds-docservice 系并不存在 —— P0 实测）。 */
export const OFFICE_SERVICES = ['DsDocServiceSvc', 'DsConverterSvc', 'DsProxySvc', 'DsExampleSvc']

export const DEFAULT_DOCSERVER_PORT = 8080
export const DEFAULT_DOC_PORT = 3310
export const HEALTH_WAIT_SECS = 180

/** Inno Setup 卸载键（必须带 HKLM\ 蜂巢前缀：reg.exe query 要完整路径）。 */
export const OFFICE_UNINSTALL_KEY =
  'HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\ONLYOFFICE DocumentServer_is1'

// ---------- 纯函数（selftest 直接钉） ----------

const str = (v) => (typeof v === 'string' ? v.trim() : '')
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))

/** PowerShell 单引号字面量转义（单引号成对加倍）。 */
export function psQuote(s) {
  return `'${String(s).replace(/'/g, "''")}'`
}

/** 从 `reg query <key>` 输出解析三个值（照 office.rs::parse_uninstall_reg）。 */
export function parseUninstallReg(out) {
  let version = ''
  let location = ''
  let uninstaller = ''
  for (const line of String(out || '').split(/\r?\n/)) {
    const idx = line.indexOf('REG_SZ')
    if (idx < 0) continue
    const name = (line.slice(0, idx).trim().split(/\s+/).pop() || '').trim()
    let value = line.slice(idx + 'REG_SZ'.length).trim()
    if (value.startsWith('"') && value.endsWith('"')) value = value.slice(1, -1)
    if (name === 'DisplayVersion') version = value
    else if (name === 'InstallLocation') location = value.replace(/\\+$/, '')
    else if (name === 'UninstallString') uninstaller = value
  }
  return { version, installDir: location, uninstaller }
}

/**
 * 校验 OnlyOffice 自定义安装目录（照 config.rs::validate_office_install_dir）。
 * 空串 = 用官方默认，返回 ''。非法值 throw（带原因）。
 * 与 Python 的规则刻意不同：不禁止 Program Files 子树（官方默认就在那下面），
 * 只禁 Program Files 根目录本身、Windows/ProgramData、盘符根、UNC、非法字符。
 */
export function validateOfficeInstallDir(raw) {
  const v = str(raw)
  if (!v) return ''
  if (v.length > 200) throw new Error(`安装位置太长（${v.length} 字符，上限 200）：${v}`)
  if (!/^[A-Za-z]:[\\/]/.test(v)) throw new Error(`安装位置必须是绝对路径（形如 D:\\Programs\\ONLYOFFICE\\DocumentServer）：${v}`)
  if (v.includes('..')) throw new Error(`安装位置不能包含 ..：${v}`)
  if (/[<>"|?*\x00-\x1f]/.test(v)) throw new Error(`安装位置包含非法字符：${v}`)
  for (let i = 0; i < v.length; i += 1) {
    if (v[i] === ':' && i !== 1) throw new Error(`安装位置包含非法字符：${v}`)
  }
  const norm = v.replace(/[\\/]+$/, '')
  if (norm.length <= 2 || !norm.includes('\\')) throw new Error(`安装位置不能是盘符根目录：${v}`)
  const lower = norm.toLowerCase()
  if (lower === 'c:\\windows' || lower.startsWith('c:\\windows\\') ||
      lower === 'c:\\programdata' || lower.startsWith('c:\\programdata\\')) {
    throw new Error(`安装位置不能是系统目录（Windows / ProgramData）：${v}`)
  }
  for (const root of ['c:\\program files', 'c:\\program files (x86)']) {
    if (lower === root) throw new Error(`安装位置不能是 Program Files 根目录本身：${v}`)
  }
  if (!existsSync(`${v[0]}:\\`)) throw new Error(`安装位置所在盘符不存在：${v}`)
  if (existsSync(norm) && !statSync(norm).isDirectory()) throw new Error(`安装位置已存在但不是文件夹：${v}`)
  return norm
}

/** 从 local.json 文本读出现有 JWT 密钥（services.CoAuthoring.secret.inbox.string）。 */
export function existingSecretOf(text) {
  try {
    const v = JSON.parse(String(text || ''))
    const s = v?.services?.CoAuthoring?.secret?.inbox?.string
    return typeof s === 'string' && s ? s : null
  } catch { return null }
}

/** 生成新的 JWT 密钥：32 位小写十六进制（与 P0 演练的密钥形态一致）。 */
export function newOfficeSecret() {
  return crypto.randomBytes(16).toString('hex')
}

/** 把 §3.3 ⑤ 的键合并进 local.json，保留安装器写的其它键（照 merge_local_json）。 */
export function mergeLocalJson(existing, secret) {
  let root
  if (!String(existing || '').trim()) root = {}
  else {
    try { root = JSON.parse(existing) } catch (e) { throw new Error(`local.json 不是合法 JSON：${e.message}`) }
    if (!root || typeof root !== 'object' || Array.isArray(root)) root = {}
  }
  const obj = (v, key) => {
    if (!v[key] || typeof v[key] !== 'object' || Array.isArray(v[key])) v[key] = {}
    return v[key]
  }
  const rfa = obj(root, 'request-filtering-agent')
  rfa.allowPrivateIPAddress = true
  rfa.allowMetaIPAddress = true
  const co = obj(obj(root, 'services'), 'CoAuthoring')
  const token = obj(co, 'token')
  const enable = obj(token, 'enable')
  const request = obj(enable, 'request')
  request.inbox = true
  request.outbox = true
  enable.browser = true
  const secretV = obj(co, 'secret')
  for (const k of ['inbox', 'outbox', 'session']) obj(secretV, k).string = secret
  return JSON.stringify(root, null, 2)
}

/** 把实际值写进 cordis.patch.yml 的四键（照 patch_office_bundle_config，逐行按键替换）。 */
export function patchOfficeBundleConfig(text, docserverUrl, jwtSecret, docPort, workspaceDir) {
  const quote = (s) => String(s).replace(/'/g, "''")
  const out = []
  for (const line of String(text || '').split('\n')) {
    const trimmed = line.trimStart()
    const indent = line.slice(0, line.length - trimmed.length)
    if (trimmed.startsWith('docserverUrl:')) out.push(`${indent}docserverUrl: '${quote(docserverUrl)}'`)
    else if (trimmed.startsWith('jwtSecret:')) out.push(`${indent}jwtSecret: '${quote(jwtSecret)}'`)
    else if (trimmed.startsWith('docPort:')) out.push(`${indent}docPort: ${docPort}`)
    else if (trimmed.startsWith('workspaceDir:')) out.push(`${indent}workspaceDir: '${quote(workspaceDir)}'`)
    else out.push(line)
  }
  return out.join('\n')
}

/** 结果文件第一行：`CODE\t<退出码>`；其它形状 null。 */
export function parseResultCode(text) {
  const line = String(text || '').split(/\r?\n/)[0].trim()
  if (!line.startsWith('CODE\t')) return null
  const n = Number(line.slice(5).trim())
  return Number.isInteger(n) ? n : null
}

/** 只有服务端不认 Range 才值得删掉半截文件整段重来（curl 33 / 416）。 */
export function needsFullRestart(errText) {
  const low = String(errText || '').toLowerCase()
  return low.includes('(33)') || low.includes('(416)') || low.includes('returned error: 416') || low.includes('byte ranges')
}

export function formatGb(bytes) {
  return `${(bytes / 1073741824).toFixed(1)} GB`
}

// ---------- 子进程 / PowerShell ----------

/** PowerShell -EncodedCommand：Base64(UTF-16LE)（M-4 纪律）。 */
export function encodePowershellCommand(script) {
  return Buffer.from(String(script), 'utf16le').toString('base64')
}

/** 跑一段 PowerShell（-EncodedCommand），返回 {ok, out}（stdout+stderr 合并）。 */
export function runPowerShell(script, timeoutMs = 30_000) {
  const full = `$ProgressPreference = 'SilentlyContinue'\n$OutputEncoding = [System.Text.Encoding]::UTF8\n[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n${script}`
  return new Promise((resolve) => {
    let child
    try {
      child = execFile(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', encodePowershellCommand(full)],
        { windowsHide: true, timeout: timeoutMs, maxBuffer: 8 * 1024 * 1024 },
        (err, stdout, stderr) => {
          const out = String(stdout || '') + String(stderr || '')
          resolve({ ok: !err, out, error: err ? err.message : '' })
        },
      )
    } catch (e) {
      // 沙箱/策略下 spawn 可能同步抛 EPERM：报「探测失败」而不是炸整个状态页
      resolve({ ok: false, out: '', error: String(e?.message ?? e) })
      return
    }
    child?.on?.('error', () => {})
  })
}

/** 跑一个可执行文件 → {ok, code, out}。 */
export function runCapture(program, args = [], timeoutMs = 30_000) {
  return new Promise((resolve) => {
    try {
      execFile(program, args, { windowsHide: true, timeout: timeoutMs, maxBuffer: 4 * 1024 * 1024 }, (err, stdout, stderr) => {
        resolve({
          ok: !err,
          code: err ? (typeof err.code === 'number' ? err.code : -1) : 0,
          out: String(stdout || '') + String(stderr || ''),
        })
      })
    } catch (e) {
      resolve({ ok: false, code: -1, out: String(e?.message ?? e) })
    }
  })
}

// ---------- 状态探测 ----------

/** 探 Document Server 是否已安装：注册表卸载键是唯一权威判据（照 office.rs）。 */
export async function probeInstall() {
  const r = await runPowerShell(`& reg.exe query ${psQuote(OFFICE_UNINSTALL_KEY)} /reg:64`, 15_000)
  if (!r.ok) return { installed: false, version: '', installDir: '', uninstaller: '' }
  const p = parseUninstallReg(r.out)
  let isDir = false
  try { isDir = !!p.installDir && statSync(p.installDir).isDirectory() } catch { isDir = false }
  return { installed: isDir, version: p.version, installDir: p.installDir, uninstaller: p.uninstaller }
}

/** 四个服务里几个在跑（PowerShell 的枚举名比较，不受系统显示语言影响）。 */
export async function probeServices() {
  const names = OFFICE_SERVICES.map((s) => `'${s}'`).join(',')
  const r = await runPowerShell(
    `(Get-Service -Name ${names} -ErrorAction SilentlyContinue | ForEach-Object { if ($_.Status -eq 'Running') {'1'} else {'0'} }) -join ''`,
    20_000,
  )
  if (!r.ok) return 0
  return (r.out.match(/1/g) || []).length
}

/** GET http://127.0.0.1:<port>/healthcheck → 响应体 true。 */
export function healthcheckOk(port, timeoutMs = 5_000) {
  return new Promise((resolve) => {
    const req = http.get({ host: '127.0.0.1', port, path: '/healthcheck', timeout: timeoutMs }, (res) => {
      const chunks = []
      res.on('data', (c) => chunks.push(c))
      res.on('end', () => {
        try { resolve(res.statusCode === 200 && /true/i.test(Buffer.concat(chunks).toString('utf8'))) } catch { resolve(false) }
      })
    })
    req.on('error', () => resolve(false))
    req.on('timeout', () => { req.destroy(); resolve(false) })
  })
}

/** 实际试绑 127.0.0.1:port（Windows 保留段 10013 只有真绑才知道）。 */
export function portBindable(port) {
  return new Promise((resolve) => {
    const s = net.createServer()
    s.once('error', () => resolve(false))
    s.listen(port, '127.0.0.1', () => { s.close(() => resolve(true)) })
  })
}

/** 磁盘剩余 ≥3 GB（874 MB 下载 + 解包 ~2 GB）。 */
export async function checkDiskSpace(target) {
  const letter = /^[A-Za-z]:/.test(String(target || '')) ? String(target)[0] : 'C'
  const r = await runPowerShell(
    `[System.IO.DriveInfo]::new('${letter}').AvailableFreeSpace.ToString([System.Globalization.CultureInfo]::InvariantCulture)`,
    20_000,
  )
  if (!r.ok) throw new Error(`磁盘空间探测失败：${r.error || r.out}`)
  const free = Number((r.out || '').trim())
  if (!Number.isFinite(free)) throw new Error(`磁盘空间探测失败：${(r.out || '').trim()}`)
  if (free < 3 * 1024 * 1024 * 1024) throw new Error(`磁盘剩余 ${formatGb(free)}，不足 3 GB —— OnlyOffice 安装需要至少 3 GB`)
  return free
}

// ---------- 提权脚本 ----------

export function installScriptBody(exe, dir, port, logPath) {
  const args = ['/SILENT']
  if (dir) args.push(`/DIR="${String(dir).replace(/'/g, "''")}"`)
  args.push(`/DS_PORT=${port}`)
  args.push(`/LOG="${logPath}"`)
  const argList = args.map(psQuote).join(',')
  return [
    "$ErrorActionPreference = 'Stop'",
    'try {',
    `  $p = Start-Process -FilePath ${psQuote(exe)} -ArgumentList ${argList} -Wait -PassThru`,
    '  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value ("CODE`t" + $p.ExitCode) -Encoding UTF8',
    '} catch {',
    '  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value ("ERR`t" + $_.Exception.Message) -Encoding UTF8',
    '}',
    '',
  ].join('\n')
}

export function configScriptBody(mergedPath, localJsonPath) {
  const stamp = Math.floor(Date.now() / 1000)
  const backup = `${localJsonPath}.bak-dsh-${stamp}`
  return [
    "$ErrorActionPreference = 'Stop'",
    'try {',
    `  if (Test-Path -LiteralPath ${psQuote(localJsonPath)}) { Copy-Item -LiteralPath ${psQuote(localJsonPath)} -Destination ${psQuote(backup)} -Force }`,
    `  Copy-Item -LiteralPath ${psQuote(mergedPath)} -Destination ${psQuote(localJsonPath)} -Force`,
    "  Get-Service | Where-Object { $_.DisplayName -like '*ONLYOFFICE*' } | Restart-Service -Force",
    "  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value 'OK' -Encoding UTF8",
    '} catch {',
    "  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value ('ERR|' + $_.Exception.Message) -Encoding UTF8",
    '}',
    '',
  ].join('\n')
}

export function uninstallScriptBody(uninstaller) {
  return [
    "$ErrorActionPreference = 'Stop'",
    'try {',
    `  $p = Start-Process -FilePath ${psQuote(uninstaller)} -ArgumentList '/VERYSILENT','/NORESTART' -Wait -PassThru`,
    '  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value ("CODE`t" + $p.ExitCode) -Encoding UTF8',
    '} catch {',
    '  Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Value ("ERR`t" + $_.Exception.Message) -Encoding UTF8',
    '}',
    '',
  ].join('\n')
}

export function cleanupScriptBody(paths) {
  const lines = ["$ErrorActionPreference = 'SilentlyContinue'", '$out = New-Object System.Collections.ArrayList']
  for (const p of paths) {
    lines.push(`$p = ${psQuote(p)}`)
    lines.push('if (Test-Path -LiteralPath $p) {')
    lines.push('  try { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction Stop')
    lines.push('    if (Test-Path -LiteralPath $p) { [void]$out.Add("ERR`t" + $p + "`tstill exists") }')
    lines.push('    else { [void]$out.Add("OK`t" + $p) }')
    lines.push('  } catch { [void]$out.Add("ERR`t" + $p + "`t" + $_.Exception.Message) }')
    lines.push('} else { [void]$out.Add("OK`t" + $p) }')
  }
  lines.push('$out -join "`n" | Set-Content -LiteralPath $env:DSH_ELEVATE_RESULT -Encoding UTF8')
  return lines.join('\n') + '\n'
}

/**
 * 提权执行器（照 elevate.rs::run_elevated）：私有临时目录放脚本与结果文件 →
 * ShellExecuteExW + runas（Node 里用 PowerShell Start-Process -Verb RunAs）→ 轮询结果文件。
 *
 * 返回：null = 没能提权（用户点了 UAC 的「否」）；string = 提权了（可能空串 = 脚本没写回）。
 * 结果路径以字面量替换 $env:DSH_ELEVATE_RESULT（UAC 提权进程不继承调用方环境变量）。
 */
export async function runElevated(scriptBody, timeoutMs = 45 * 60_000) {
  const dir = path.join(os.tmpdir(), `dsh-onlyoffice-elevate-${Date.now()}-${crypto.randomBytes(4).toString('hex')}`)
  try { mkdirSync(dir, { recursive: true }) } catch { return null }
  const script = path.join(dir, 'run.ps1')
  const result = path.join(dir, 'result.txt')
  try {
    writeFileSync(result, '')
    const body = String(scriptBody).split('$env:DSH_ELEVATE_RESULT').join(psQuote(result))
    // UTF-8 带 BOM：PS 5.1 把无 BOM UTF-8 按 GBK 读（P0 实测教训）
    writeFileSync(script, Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(body, 'utf8')]))
    const launcher = [
      `$p = Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList @('-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File', ${psQuote(script)}) -PassThru`,
      'try { $p.WaitForExit() } catch {}',
    ].join('\n')
    const launched = await new Promise((resolve) => {
      try {
        execFile('powershell.exe',
          ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', encodePowershellCommand(launcher)],
          { windowsHide: true, timeout: timeoutMs + 30_000 },
          (err) => resolve(!err))
      } catch { resolve(false) }
    })
    if (!launched) {
      try { if (statSync(result).size === 0) return null } catch { return null }
    }
    const deadline = Date.now() + timeoutMs
    while (Date.now() < deadline) {
      try { if (statSync(result).size > 0) return readFileSync(result, 'utf8').replace(/^\uFEFF/, '') } catch { /* wait */ }
      await sleep(200)
    }
    return ''
  } finally {
    try { rmSync(dir, { recursive: true, force: true }) } catch { /* ignore */ }
  }
}

// ---------- 哈希 / Authenticode ----------

export function sha256OfFile(file) {
  return new Promise((resolve, reject) => {
    const h = crypto.createHash('sha256')
    const rs = createReadStream(file)
    rs.on('data', (chunk) => h.update(chunk))
    rs.on('error', reject)
    rs.on('end', () => resolve(h.digest('hex')))
  })
}

export async function verifyAuthenticode(file) {
  const script = `$s = Get-AuthenticodeSignature -LiteralPath ${psQuote(file)}; if ($null -eq $s.SignerCertificate) { 'None|' } else { "$($s.Status)|$($s.SignerCertificate.Subject)" }`
  const r = await runPowerShell(script, 60_000)
  const line = (r.out || '').split(/\r?\n/).reverse().find((l) => l.includes('|')) || ''
  const [status, subject = ''] = line.trim().split('|')
  if (status !== 'Valid') throw new Error(`Authenticode 校验未通过：status=${status}`)
  if (!subject.startsWith(OFFICE_SIGNER_CN)) throw new Error(`Authenticode 签发者不是官方：${subject}`)
}

// ---------- 安装包下载（断点续传，照 office.rs::download_installer） ----------

function httpsGet(url, headers = {}) {
  return new Promise((resolve, reject) => {
    const req = https.get(url, { headers, timeout: 60_000 }, (res) => resolve(res))
    req.on('timeout', () => req.destroy(new Error('下载超时')))
    req.on('error', reject)
  })
}

async function downloadOnce(dest, resume) {
  const size0 = existsSync(dest) ? statSync(dest).size : 0
  const headers = resume && size0 > 0 ? { Range: `bytes=${size0}-` } : {}
  let res = await httpsGet(OFFICE_DOWNLOAD_URL, headers)
  if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
    res.resume()
    res = await httpsGet(res.headers.location, headers)
  }
  const code = res.statusCode || 0
  if (code === 416) { res.resume(); throw new Error('HTTP 416 (byte ranges)') }
  if (code !== 200 && code !== 206) { res.resume(); throw new Error(`HTTP ${code}`) }
  await new Promise((resolve, reject) => {
    const out = createWriteStream(dest, { flags: code === 206 ? 'a' : 'w' })
    res.on('error', reject)
    res.pipe(out)
    out.on('finish', resolve)
    out.on('error', reject)
  })
  return statSync(dest).size
}

/** 下载安装包（最多 10 次尝试，支持 Range 续传）。 */
export async function downloadInstaller(dest, log = () => {}) {
  let resumeFailed = false
  for (let i = 1; i <= 10; i += 1) {
    try {
      if (existsSync(dest) && statSync(dest).size === OFFICE_INSTALLER_BYTES) return
      const size = await downloadOnce(dest, !resumeFailed)
      log(`第 ${i} 次下载：${size} bytes`)
      if (size === OFFICE_INSTALLER_BYTES) return
      throw new Error('下载不完整')
    } catch (e) {
      log(`第 ${i} 次下载失败：${e.message}`)
      if (resumeFailed === false && needsFullRestart(e.message)) {
        resumeFailed = true
        try { rmSync(dest, { force: true }) } catch { /* ignore */ }
      }
      if (i === 10) throw new Error(`OnlyOffice 安装包下载失败（10 次尝试）。可到 ${OFFICE_MANUAL_PAGE} 手动下载后重试。`)
      await sleep(1000)
    }
  }
}

// ---------- 安装包跨运行缓存（<npm cache 根>\dsh-office\，照 office.rs） ----------

/**
 * `npm config get cache` 输出的取值规则（照 dsh-python-office-tools pickPathLine）：
 * 从最后一行往前找第一条「非空、不以 `npm ` 开头、是绝对路径」的行；认不出返回 null。
 */
export function pickPathLine(out) {
  const lines = String(out || '').split(/\r?\n/).map((s) => s.trim()).filter(Boolean)
  for (let i = lines.length - 1; i >= 0; i -= 1) {
    const l = lines[i]
    if (l.startsWith('npm ')) continue
    if (process.platform === 'win32' && !l.includes(':')) continue
    if (path.isAbsolute(l)) return l
  }
  return null
}

/** PATH 上的 npm 命令（Windows 优先 npm.cmd）。 */
function findNpmCmd() {
  const names = process.platform === 'win32' ? ['npm.cmd', 'npm.exe'] : ['npm']
  for (const dir of (process.env.PATH || '').split(path.delimiter)) {
    if (!dir) continue
    for (const name of names) {
      const p = path.join(dir, name)
      try { if (statSync(p).isFile()) return p } catch { /* next */ }
    }
  }
  return null
}

let npmCacheDirMemo = null
export function resetNpmCacheDirMemo() { npmCacheDirMemo = null }

/** 问 npm 拿实际生效的缓存根（Windows 上 .cmd 要经 shell 才能 spawn —— Node 的 CVE-2024-27980 拒绝直接 spawn .cmd）。 */
export async function npmCacheDir() {
  if (npmCacheDirMemo) return npmCacheDirMemo
  const npm = findNpmCmd()
  if (npm) {
    const got = await new Promise((resolve) => {
      // npm 路径来自 PATH 扫描，其余都是常量 → 拼成整条命令字符串走 shell 没有注入面
      try {
        execFile(`"${npm}" config get cache`, [], { shell: true, windowsHide: true, timeout: 15_000, maxBuffer: 1024 * 1024 }, (err, stdout) => {
          resolve(err ? null : pickPathLine(stdout))
        })
      } catch { resolve(null) }
    })
    if (got) { npmCacheDirMemo = got; return got }
  }
  const la = process.env.LOCALAPPDATA
  npmCacheDirMemo = la ? path.join(la, 'npm-cache') : path.join(os.homedir(), '.npm-cache')
  return npmCacheDirMemo
}

export async function installerCachePaths(cacheRoot) {
  const root = str(cacheRoot) ? str(cacheRoot) : path.join(await npmCacheDir(), 'dsh-office')
  return { dir: root, file: path.join(root, 'onlyoffice-documentserver.exe') }
}

export async function installerCacheHit(file) {
  try { if (statSync(file).size !== OFFICE_INSTALLER_BYTES) return false } catch { return false }
  try { return (await sha256OfFile(file)) === OFFICE_INSTALLER_SHA256 } catch { return false }
}

export function seedInstallerFromCache(src, dest) {
  try { linkSync(src, dest); return } catch { /* 跨卷等：退回 copy */ }
  try { copyFileSync(src, dest) } catch { /* ignore */ }
}

export function cacheInstaller(installer, cacheFile) {
  try {
    if (existsSync(cacheFile) && statSync(cacheFile).size === OFFICE_INSTALLER_BYTES) return
    mkdirSync(path.dirname(cacheFile), { recursive: true })
    const tmp = `${cacheFile}.partial`
    try { rmSync(tmp, { force: true }) } catch { /* ignore */ }
    copyFileSync(installer, tmp)
    // rename 覆盖（先删旧的）
    try { rmSync(cacheFile, { force: true }) } catch { /* ignore */ }
    try { linkSync(tmp, cacheFile); rmSync(tmp, { force: true }) } catch {
      try { copyFileSync(tmp, cacheFile); rmSync(tmp, { force: true }) } catch { /* ignore */ }
    }
  } catch { /* 缓存失败不影响安装 */ }
}

export async function describeInstallerCache(cacheRoot) {
  const { dir, file } = await installerCachePaths(cacheRoot)
  const files = []
  try {
    for (const name of readdirSync(dir)) {
      if (name.endsWith('.partial')) continue
      try {
        const st = statSync(path.join(dir, name))
        if (st.isFile()) files.push({ name, bytes: st.size })
      } catch { /* skip */ }
    }
  } catch { /* 目录不存在 */ }
  files.sort((a, b) => b.bytes - a.bytes)
  return { dir, file, files, totalBytes: files.reduce((n, f) => n + f.bytes, 0) }
}

// ---------- 编排：安装 / 卸载 / 清扫 ----------

function privateTemp(prefix) {
  const dir = path.join(os.tmpdir(), `dsh-onlyoffice-${prefix}-${Date.now()}-${crypto.randomBytes(3).toString('hex')}`)
  mkdirSync(dir, { recursive: true })
  return dir
}

/**
 * 完整安装流水线（照 office.rs::office_install_inner ①-⑤；⑥ 的 settings 由调用方持久化）：
 * 返回 { version, installDir, docserverPort, docPort, secret, docserverUrl }。
 */
export async function installOnlyOffice(opts = {}) {
  const log = opts.log ?? (() => {})
  const docserverPort = Number(opts.docserverPort) > 0 ? Number(opts.docserverPort) : DEFAULT_DOCSERVER_PORT
  const docPort = Number(opts.docPort) > 0 ? Number(opts.docPort) : DEFAULT_DOC_PORT
  const target = str(opts.targetDir)
  const tmp = privateTemp('install')
  try {
    const probe = await probeInstall()
    if (probe.installed) {
      throw new Error(`检测到已安装 OnlyOffice ${probe.version || '?'}（${probe.installDir}）。请先卸载再重装，或直接使用。`)
    }
    log('检查磁盘空间…')
    await checkDiskSpace(target)
    if (!(await portBindable(docserverPort))) throw new Error(`端口 ${docserverPort} 已被占用，无法安装 OnlyOffice Document Server`)

    const installer = path.join(tmp, 'onlyoffice-documentserver.exe')
    const cache = await installerCachePaths(opts.cacheRoot)
    if (await installerCacheHit(cache.file)) {
      log(`安装包缓存命中：${cache.file}`)
      seedInstallerFromCache(cache.file, installer)
    } else {
      log('开始下载 OnlyOffice 安装包（约 874 MB）…')
      await downloadInstaller(installer, log)
    }

    log('校验安装包（大小 → SHA-256 → Authenticode）…')
    const size = statSync(installer).size
    if (size !== OFFICE_INSTALLER_BYTES) throw new Error(`安装包大小不符：期望 ${OFFICE_INSTALLER_BYTES}，实际 ${size}`)
    const hash = await sha256OfFile(installer)
    if (hash !== OFFICE_INSTALLER_SHA256) throw new Error(`安装包 SHA-256 不符：期望 ${OFFICE_INSTALLER_SHA256.slice(0, 8)}…，实际 ${hash.slice(0, 8)}…`)
    await verifyAuthenticode(installer)
    cacheInstaller(installer, cache.file)

    log('静默安装 OnlyOffice（会弹一次 UAC 提权确认；稍后合并配置时还要再弹一次）…')
    const installLog = path.join(tmp, 'install.log')
    const r1 = await runElevated(installScriptBody(installer, target || undefined, docserverPort, installLog), 45 * 60_000)
    if (r1 === null) throw new Error('提权被取消或失败：OnlyOffice 安装需要管理员权限')
    const code = parseResultCode(r1)
    if (code === null) {
      if (!String(r1).trim()) throw new Error('提权脚本没有写回结果（可能被中断）')
      throw new Error(`OnlyOffice 安装器失败：${String(r1).trim()}`)
    }
    if (code !== 0) throw new Error(`OnlyOffice 安装器退出码 ${code}`)
    const probe2 = await probeInstall()
    if (!probe2.installed) throw new Error('安装器已退出，但没有检测到 OnlyOffice 安装')
    const dsDir = probe2.installDir || target

    log('合并 local.json 配置并重启服务（会再弹一次 UAC 提权确认）…')
    const localJson = path.join(dsDir, 'config', 'local.json')
    const existing = existsSync(localJson) ? readFileSync(localJson, 'utf8') : ''
    const secret = existingSecretOf(existing) || newOfficeSecret()
    const merged = mergeLocalJson(existing, secret)
    const mergedPath = path.join(tmp, 'local.json.merged')
    writeFileSync(mergedPath, merged, 'utf8')
    const r2 = await runElevated(configScriptBody(mergedPath, localJson), 10 * 60_000)
    if (r2 === null) throw new Error('配置合并提权被取消或失败')
    if (!String(r2).trim().startsWith('OK')) throw new Error(`配置合并失败：${String(r2).trim()}`)

    log(`等待 Document Server 健康检查（最长 ${HEALTH_WAIT_SECS} 秒）…`)
    const deadline = Date.now() + HEALTH_WAIT_SECS * 1000
    let healthy = false
    while (Date.now() < deadline) {
      if (await healthcheckOk(docserverPort)) { healthy = true; break }
      await sleep(2000)
    }
    if (!healthy) throw new Error(`等待 ${HEALTH_WAIT_SECS} 秒后 Document Server 仍未通过健康检查`)

    return { version: probe2.version, installDir: dsDir, docserverPort, docPort, secret, docserverUrl: `http://127.0.0.1:${docserverPort}` }
  } finally {
    try { rmSync(tmp, { recursive: true, force: true }) } catch { /* ignore */ }
  }
}

/** 卸载（照 office.rs::office_uninstall_blocking）：返回 notes 字符串数组。 */
export async function uninstallOnlyOffice(opts = {}) {
  const log = opts.log ?? (() => {})
  const notes = []
  const probe = await probeInstall()
  if (probe.installed) {
    const dir = probe.installDir
    const uninstaller = probe.uninstaller || (dir ? path.join(dir, 'unins000.exe') : '')
    if (!uninstaller || !existsSync(uninstaller)) {
      notes.push('找不到 OnlyOffice 卸载器（unins000.exe）。')
    } else {
      log('运行 OnlyOffice 官方卸载器（静默，会弹一次 UAC）…')
      const r = await runElevated(uninstallScriptBody(uninstaller), 30 * 60_000)
      if (r === null) notes.push('卸载提权被取消或失败。')
      else {
        const code = parseResultCode(r)
        if (code === 0) notes.push('OnlyOffice Document Server 已卸载。')
        else if (code === null) notes.push(`OnlyOffice 卸载器失败：${String(r).trim()}`)
        else notes.push(`OnlyOffice 卸载器退出码 ${code}。`)
      }
    }
  } else {
    notes.push('未安装 OnlyOffice，跳过卸载器步骤。')
  }
  notes.push('官方卸载器会留下约 33 MB 静态资源与 %ProgramData%\\ONLYOFFICE 运行数据；需要一并清掉时点「清扫残余」。')
  return { notes, hadInstall: probe.installed, installDir: probe.installDir || '' }
}

/** 清扫残余（照 office.rs::office_cleanup_blocking）：只接受记录过的安装目录 + %ProgramData%\ONLYOFFICE。 */
export async function cleanupOnlyOffice(opts = {}) {
  const log = opts.log ?? (() => {})
  const paths = []
  const installDir = str(opts.installDir)
  if (installDir) paths.push(installDir)
  const programData = process.env.ProgramData || 'C:\\ProgramData'
  paths.push(path.join(programData, 'ONLYOFFICE'))
  for (const p of paths) {
    if (!p || p.includes('..') || p.includes('*') || p.includes('?')) throw new Error(`清扫路径不安全：${p}`)
  }
  log(`清扫：${paths.join(' , ')}`)
  const r = await runElevated(cleanupScriptBody(paths), 15 * 60_000)
  if (r === null) throw new Error('清扫提权被取消或失败')
  const failed = String(r).split(/\r?\n/).filter((l) => l.startsWith('ERR\t'))
  if (failed.length) throw new Error(`清扫残余失败：${failed.join(' / ')}`)
  return { paths }
}
