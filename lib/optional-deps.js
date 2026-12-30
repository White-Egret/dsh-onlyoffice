// @ts-check
// 懒加载随包内置的 jszip（lib/vendor/jszip）。
// 解析思路参考 dsh-onlyoffice-bridge（MIT License, Copyright (c) 2026 lianghui-cmd）的
// lib/optional-deps.js，收窄为只加载 jszip，并只从内置 lib/vendor 加载（缺 vendor 给可读中文错误）。
//
// 顶层不 import 任何第三方包或 vendor 文件，不在模块加载时装钩子 ——
// 因此 .cleanup-runner 副本目录（没有 lib/vendor）也能独立 import 本模块。

import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { installVendorResolver } from './vendor-resolver.js'

const VENDOR_DIR = path.join(path.dirname(fileURLToPath(import.meta.url)), 'vendor')

let zipPromise = null

function interop(mod) {
  let value = mod || {}
  for (let depth = 0; depth < 3; depth += 1) {
    const inner = value && value.default
    if (inner && (typeof inner === 'object' || typeof inner === 'function')) {
      value = inner
      continue
    }
    break
  }
  return value
}

function jszipEntry() {
  const dir = path.join(VENDOR_DIR, 'jszip')
  const manifestPath = path.join(dir, 'package.json')
  if (!fs.existsSync(manifestPath)) return null
  let manifest = {}
  try {
    manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'))
  } catch {
    return null
  }
  const main = typeof manifest.main === 'string' && manifest.main ? manifest.main : './lib/index.js'
  const absolute = path.resolve(dir, main)
  if (fs.existsSync(absolute) && fs.statSync(absolute).isFile()) return absolute
  if (fs.existsSync(`${absolute}.js`)) return `${absolute}.js`
  return null
}

/** 懒加载内置 jszip 构造器（带 loadAsync 等静态方法，也可 new）。并发/重复调用共享同一个 Promise。 */
export function loadZip() {
  if (zipPromise) return zipPromise
  zipPromise = (async () => {
    const entry = jszipEntry()
    if (!entry) throw new Error('内置 jszip 依赖缺失（lib/vendor/jszip 不完整），请重新安装完整插件包')
    try {
      installVendorResolver()
      const api = interop(await import(pathToFileURL(entry).href))
      if (typeof api !== 'function' && typeof api !== 'object' || typeof api.loadAsync !== 'function') {
        throw new Error('模块缺少 loadAsync 导出')
      }
      return api
    } catch (e) {
      zipPromise = null // 允许瞬时失败后重试
      throw new Error(`内置 jszip 加载失败：${e?.message || String(e)}`)
    }
  })()
  return zipPromise
}
