'use strict'
/**
 * Startup entry (package.json "main"), copied as-is to out/main/boot.js.
 * Turns on Node's on-disk compile cache before the main bundle is loaded:
 * out/main/index.js is a ~13 MB single bundle and compiling it is the largest
 * single cost before the first window (~200 ms on a cold V8). With the cache,
 * later launches reuse the compiled code instead of compiling it again. The
 * cache is keyed by file content, so an update simply writes a fresh entry.
 *
 * Plain CommonJS with only Node builtins on purpose: it is not bundled and is
 * itself compiled without the cache. DTOFFICE_NO_COMPILE_CACHE=1 turns it off.
 */
const { enableCompileCache } = require('node:module')
const { homedir } = require('node:os')
const { join } = require('node:path')

function compileCacheDir() {
  if (process.platform === 'darwin') {
    return join(homedir(), 'Library', 'Caches', 'DTOffice', 'compile-cache')
  }
  if (process.platform === 'win32') {
    const base = process.env.LOCALAPPDATA || join(homedir(), 'AppData', 'Local')
    return join(base, 'DTOffice', 'compile-cache')
  }
  const base = process.env.XDG_CACHE_HOME || join(homedir(), '.cache')
  return join(base, 'dtoffice', 'compile-cache')
}

if (!process.env.DTOFFICE_NO_COMPILE_CACHE && typeof enableCompileCache === 'function') {
  try {
    enableCompileCache(compileCacheDir())
  } catch {
    // a read-only or missing cache folder only costs the speed-up, never the launch
  }
}

require('./index.js')
