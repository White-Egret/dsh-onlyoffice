// @ts-check
// lib/vendor 内包之间裸名依赖解析回退。
//
// 思路移植自 dsh-onlyoffice-bridge（https://github.com/lianghui-cmd/dsh-onlyoffice-bridge）
// lib/vendor-resolver.js（MIT License, Copyright (c) 2026 lianghui-cmd），经本项目修改：
//   - vendor 目录改到 lib/vendor（本文件就在 lib/ 下）；
//   - 目录归属用 path.relative 判定，只在发起模块位于 lib/vendor 内时兜底，不影响插件其他模块。
//
// 仅在 loadZip() 首次加载内置 jszip 时懒调用 installVendorResolver()；顶层 import 不装任何钩子。

import fs from 'node:fs'
import Module from 'node:module'
import path from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const VENDOR_DIR = path.join(path.dirname(fileURLToPath(import.meta.url)), 'vendor')

let installed = false

function isInVendor(from) {
  if (typeof from !== 'string' || !from) return false
  try {
    const rel = path.relative(VENDOR_DIR, path.resolve(from))
    return !!rel && !rel.startsWith('..') && !path.isAbsolute(rel)
  } catch {
    return false
  }
}

/** 在 lib/vendor 内解析一个裸名（exports / main 语义，够用且只针对这 13 个包）。 */
function resolveInVendor(specifier) {
  if (!specifier || specifier.startsWith('.') || specifier.startsWith('/') || /^[a-z]+:/.test(specifier)) return undefined
  const parts = specifier.split('/')
  const pkgName = specifier.startsWith('@') ? parts.slice(0, 2).join('/') : parts[0]
  const subpath = (specifier.startsWith('@') ? parts.slice(2) : parts.slice(1)).join('/')
  const pkgDir = path.join(VENDOR_DIR, pkgName)
  if (!isInVendor(pkgDir) || !fs.existsSync(path.join(pkgDir, 'package.json'))) return undefined

  const complete = (relative) => {
    if (!relative) return undefined
    const absolute = path.resolve(pkgDir, relative)
    if (path.relative(pkgDir, absolute).startsWith('..')) return undefined
    for (const candidate of [absolute, `${absolute}.js`, `${absolute}.cjs`, `${absolute}.mjs`, path.join(absolute, 'index.js')]) {
      try {
        if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) return candidate
      } catch { /* ignore */ }
    }
    return undefined
  }

  const firstString = (value) => {
    if (typeof value === 'string') return value
    if (value && typeof value === 'object' && !Array.isArray(value)) {
      for (const key of ['require', 'import', 'node', 'default']) {
        const nested = firstString(value[key])
        if (nested) return nested
      }
    }
    return undefined
  }

  let manifest
  try {
    manifest = JSON.parse(fs.readFileSync(path.join(pkgDir, 'package.json'), 'utf8'))
  } catch {
    return undefined
  }

  if (subpath) {
    const exportsMap = manifest?.exports
    if (exportsMap && typeof exportsMap === 'object' && !Array.isArray(exportsMap)) {
      const mapped = firstString(exportsMap[`./${subpath}`])
      if (mapped) {
        const done = complete(mapped)
        if (done) return done
      }
    }
    return complete(subpath)
  }
  const root = firstString(manifest?.exports?.['.'])
  if (root) {
    const done = complete(root)
    if (done) return done
  }
  return complete(manifest?.main || 'index.js')
}

function patchCommonJs() {
  const proto = Module.prototype
  if (!proto || proto.__dshOnlyOfficeVendorRequirePatched) return
  const originalRequire = proto.require
  if (typeof originalRequire !== 'function') return
  proto.require = function patchedRequire(specifier) {
    try {
      return originalRequire.apply(this, arguments)
    } catch (error) {
      const from = this && typeof this.filename === 'string' ? this.filename : ''
      if (!isInVendor(from)) throw error
      const target = typeof specifier === 'string' ? resolveInVendor(specifier) : undefined
      if (!target) throw error
      return originalRequire.call(this, target)
    }
  }
  Object.defineProperty(proto, '__dshOnlyOfficeVendorRequirePatched', { value: true, configurable: false, enumerable: false })
}

function registerEsmFallback() {
  if (typeof Module.registerHooks !== 'function') return
  Module.registerHooks({
    resolve(specifier, context, nextResolve) {
      try {
        return nextResolve(specifier, context)
      } catch (error) {
        const parent = context && context.parentURL
        if (typeof parent !== 'string' || !parent.startsWith('file:')) throw error
        if (!isInVendor(fileURLToPath(parent))) throw error
        const target = resolveInVendor(specifier)
        if (!target) throw error
        return { url: pathToFileURL(target).href, shortCircuit: true }
      }
    },
  })
}

/** 幂等安装：lib/vendor 不存在或无包时什么也不做、不抛错。 */
export function installVendorResolver() {
  if (installed) return
  try {
    if (!fs.existsSync(path.join(VENDOR_DIR, 'jszip', 'package.json'))) return
  } catch {
    return
  }
  patchCommonJs()
  registerEsmFallback()
  installed = true
}
