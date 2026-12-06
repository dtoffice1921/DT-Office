#!/usr/bin/env node
/**
 * Cross-platform native Rust xlsx-sidecar build helper (works on Windows cmd/PowerShell
 * as well as macOS/Linux without relying on POSIX `command -v cargo`).
 */
import { spawnSync } from 'node:child_process'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const sheetsDir = join(dirname(fileURLToPath(import.meta.url)), '..')
const probe = spawnSync('cargo', ['--version'], { stdio: 'ignore' })
if (probe.error || probe.status !== 0) {
  if ((process.env.DTOFFICE_REQUIRE_NATIVE ?? process.env.GENOFFICE_REQUIRE_NATIVE) === '1') {
    console.error('[sheets] ERROR: cargo not found and DTOFFICE_REQUIRE_NATIVE=1 is set')
    process.exit(1)
  }
  console.log('[sheets] cargo not found, skipping native:build')
  process.exit(0)
}

const res = spawnSync(
  'cargo',
  [
    'build',
    '--release',
    '--manifest-path',
    'native/xlsx-engine/Cargo.toml',
    '--config',
    'native/xlsx-engine/.cargo/config.toml',
  ],
  { cwd: sheetsDir, stdio: 'inherit' },
)
process.exit(res.status ?? 1)
