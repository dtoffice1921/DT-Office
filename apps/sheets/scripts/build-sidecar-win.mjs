#!/usr/bin/env node
// Build xlsx-sidecar.exe for Windows packaging (`npm run dist:win`).
// On Windows hosts, compiles natively (or for aarch64-pc-windows-msvc when
// DTOFFICE_WIN_ARM64=1). On macOS/Linux hosts, cross-compiles for
// x86_64-pc-windows-gnu (matching apps/shell/electron-builder.cjs WIN_SIDECAR).

import { execFileSync, spawnSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

function fatal(msg) {
  console.error(`[sidecar-win] ERROR: ${msg}`)
  process.exit(1)
}

const winArm64 = (process.env.DTOFFICE_WIN_ARM64 ?? process.env.GENOFFICE_WIN_ARM64) === '1'
const sheetsDir = join(dirname(fileURLToPath(import.meta.url)), '..')
const cargoArgs = [
  'build',
  '--release',
  '--manifest-path',
  'native/xlsx-engine/Cargo.toml',
  '--config',
  'native/xlsx-engine/.cargo/config.toml',
]

const hasCmd = (cmd) => spawnSync(cmd, ['--version'], { stdio: 'ignore' }).status === 0

if (!hasCmd('cargo')) {
  fatal('cargo not found in PATH')
}

if (process.platform === 'win32') {
  const needsCross = (process.arch === 'arm64') !== winArm64
  if (needsCross) {
    const target = winArm64 ? 'aarch64-pc-windows-msvc' : 'x86_64-pc-windows-msvc'
    cargoArgs.push('--target', target)
  }
  console.log(`[sidecar-win] cargo ${cargoArgs.join(' ')}`)
  execFileSync('cargo', cargoArgs, { cwd: sheetsDir, stdio: 'inherit' })
  process.exit(0)
}

const target = winArm64 ? 'aarch64-pc-windows-msvc' : 'x86_64-pc-windows-gnu'
const prebuilt = join(sheetsDir, 'native/xlsx-engine/target', target, 'release/xlsx-sidecar.exe')

if (winArm64) {
  if (existsSync(prebuilt)) {
    console.log(`[sidecar-win] using existing ${prebuilt}`)
    process.exit(0)
  }
  fatal(`cross-compiling ${target} is only supported on Windows or with cargo-xwin`)
}

const env = { ...process.env }
if (hasCmd('x86_64-w64-mingw32-gcc')) {
  env.CARGO_TARGET_X86_64_PC_WINDOWS_GNU_LINKER = 'x86_64-w64-mingw32-gcc'
  // Link mingw/pthread statically so xlsx-sidecar.exe has no external MinGW DLL deps on Windows.
  const extraFlags =
    '-C link-arg=-static-libgcc -C link-arg=-Wl,-Bstatic -C link-arg=-lwinpthread -C link-arg=-Wl,-Bdynamic'
  env.CARGO_TARGET_X86_64_PC_WINDOWS_GNU_RUSTFLAGS =
    env.CARGO_TARGET_X86_64_PC_WINDOWS_GNU_RUSTFLAGS
      ? `${env.CARGO_TARGET_X86_64_PC_WINDOWS_GNU_RUSTFLAGS} ${extraFlags}`
      : extraFlags
  console.log(`[sidecar-win] cargo build --release --target ${target}`)
  execFileSync('cargo', [...cargoArgs, '--target', target], {
    cwd: sheetsDir,
    env,
    stdio: 'inherit',
  })
  process.exit(0)
}

if (
  hasCmd('zig') &&
  spawnSync('cargo', ['zigbuild', '--version'], { stdio: 'ignore' }).status === 0
) {
  console.log(`[sidecar-win] cargo zigbuild --release --target ${target}`)
  execFileSync('cargo', ['zigbuild', ...cargoArgs.slice(1), '--target', target], {
    cwd: sheetsDir,
    env,
    stdio: 'inherit',
  })
  process.exit(0)
}

if (existsSync(prebuilt)) {
  console.log(`[sidecar-win] using existing ${prebuilt}`)
  process.exit(0)
}

fatal(
  `cannot cross-compile ${target}: install mingw-w64 (x86_64-w64-mingw32-gcc) and run "rustup target add ${target}"`,
)
