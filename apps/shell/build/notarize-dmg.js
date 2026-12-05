// electron-builder afterAllArtifactBuild: notarize + staple the dmg itself
// (the .app inside was already notarized before the dmg was built).
//
// Credentials, in priority order:
//   1. APPLE_KEYCHAIN_PROFILE                    — local builds (dist:mac)
//   2. APPLE_ID + APPLE_APP_SPECIFIC_PASSWORD +
//      APPLE_TEAM_ID                             — release CI secrets
// With neither present the step is skipped, which is the normal path for
// contributor builds: `npm run dist:mac` then yields an unsigned dmg.
const { execFileSync } = require('child_process')
const { existsSync, readFileSync } = require('fs')
const { resolve } = require('path')

function resolveReleaseVersion(result) {
  const fromResult = result?.packager?.appInfo?.version
  if (typeof fromResult === 'string' && fromResult.trim()) return fromResult.trim()
  const pkgPath = resolve(__dirname, '../package.json')
  return JSON.parse(readFileSync(pkgPath, 'utf8')).version
}

exports.default = function (result) {
  const extraArtifacts = []

  // Sign final macOS (.zip) and Windows (.exe) installer artifacts with detached Ed25519
  // v1 JSON manifests (.sig) after all packaging/Authenticode steps complete.
  const hasSigningKey = Boolean(
    process.env.UPDATE_SIGNING_KEY_PATH?.trim() || process.env.UPDATE_SIGNING_KEY?.trim(),
  )
  const requireUpdateSig = process.env.GENOFFICE_REQUIRE_UPDATE_SIG === '1'
  const signScript = resolve(__dirname, '../../../scripts/sign-update.mjs')
  const guardScript = resolve(__dirname, '../../../scripts/release-signing-guard.mjs')
  const signableArtifacts = result.artifactPaths.filter((p) => {
    const lower = p.toLowerCase()
    return lower.endsWith('.zip') || lower.endsWith('.exe')
  })
  if (signableArtifacts.length > 0 && hasSigningKey && existsSync(signScript)) {
    if (!existsSync(guardScript)) {
      throw new Error(`Release signing guard missing: ${guardScript}`)
    }
    const releaseVersion = resolveReleaseVersion(result)
    execFileSync(process.execPath, [guardScript, '--check-key'], { stdio: 'inherit' })
    for (const artifactPath of signableArtifacts) {
      const targetPlatform = artifactPath.toLowerCase().endsWith('.exe') ? 'win32' : 'darwin'
      execFileSync(
        process.execPath,
        [
          signScript,
          '--file',
          artifactPath,
          '--version',
          releaseVersion,
          '--platform',
          targetPlatform,
        ],
        { stdio: 'inherit' },
      )
      const sigPath = `${artifactPath}.sig`
      execFileSync(
        process.execPath,
        [
          guardScript,
          '--verify',
          artifactPath,
          '--sig',
          sigPath,
          '--version',
          releaseVersion,
          '--platform',
          targetPlatform,
        ],
        {
          stdio: 'inherit',
        },
      )
      extraArtifacts.push(sigPath)
    }
  } else if (signableArtifacts.length > 0 && requireUpdateSig) {
    throw new Error(
      '[sign-update] Release signing required (GENOFFICE_REQUIRE_UPDATE_SIG=1) but signing key or script is unavailable.',
    )
  } else if (signableArtifacts.length > 0) {
    console.warn(
      '[sign-update] UPDATE_SIGNING_KEY_PATH / UPDATE_SIGNING_KEY not set — update artifacts left without .sig',
    )
  }

  const verifyScript = resolve(__dirname, '../../../scripts/release-verify.mjs')
  const releaseOutDir = result?.outDir || resolve(__dirname, '../release')
  const releaseVersion = resolveReleaseVersion(result)

  // Verify Windows unpacked resources + installer whenever Windows artifacts are built
  // (works on both Windows hosts and cross-builds on macOS).
  const winExeArtifacts = result.artifactPaths.filter((p) => p.toLowerCase().endsWith('.exe'))
  const winUnpackedCandidates = ['win-unpacked', 'win-arm64-unpacked']
    .map((dirName) => resolve(releaseOutDir, dirName))
    .filter((dir) => existsSync(dir))
  if ((winExeArtifacts.length > 0 || winUnpackedCandidates.length > 0) && existsSync(verifyScript)) {
    if (winUnpackedCandidates.length === 0) {
      throw new Error(`[release-verify] Expected win-unpacked directory under ${releaseOutDir}`)
    }
    if (winExeArtifacts.length === 0) {
      throw new Error(`[release-verify] Expected Windows installer .exe under ${releaseOutDir}`)
    }
    for (let i = 0; i < winExeArtifacts.length; i++) {
      const exePath = winExeArtifacts[i]
      const winUnpackedDir = winUnpackedCandidates[Math.min(i, winUnpackedCandidates.length - 1)]
      const sigPath = `${exePath}.sig`
      const args = [
        verifyScript,
        '--win-unpacked',
        winUnpackedDir,
        '--exe',
        exePath,
        '--version',
        releaseVersion,
      ]
      if (requireUpdateSig || hasSigningKey) {
        args.push('--sig', sigPath)
      } else {
        args.push('--allow-unsigned')
      }
      execFileSync(process.execPath, args, { stdio: 'inherit' })
    }
  }

  if (process.platform !== 'darwin') return extraArtifacts

  const {
    APPLE_KEYCHAIN_PROFILE,
    APPLE_ID,
    APPLE_APP_SPECIFIC_PASSWORD,
    APPLE_TEAM_ID,
    CSC_LINK,
    GENOFFICE_REQUIRE_APP_CODESIGN,
  } = process.env
  const productName =
    result?.packager?.appInfo?.productFilename ||
    result?.configuration?.productName ||
    'DT Office'
  const appPaths = []
  for (const dirName of ['mac-arm64', 'mac-universal', 'mac-x64', 'mac']) {
    const candidate = resolve(releaseOutDir, dirName, `${productName}.app`)
    if (existsSync(candidate)) appPaths.push(candidate)
  }
  const macDistBuilt = result.artifactPaths.some(
    (p) => p.endsWith('.dmg') || p.endsWith('.zip') || p.endsWith('.app'),
  )
  if ((macDistBuilt || appPaths.length > 0) && existsSync(verifyScript)) {
    const hasMacSigning =
      process.env.CSC_IDENTITY_AUTO_DISCOVERY !== 'false' &&
      Boolean(
        APPLE_KEYCHAIN_PROFILE ||
          (APPLE_ID && APPLE_APP_SPECIFIC_PASSWORD && APPLE_TEAM_ID) ||
          CSC_LINK ||
          GENOFFICE_REQUIRE_APP_CODESIGN === '1',
      )
    if (appPaths.length === 0) {
      throw new Error(`[release-verify] Expected .app bundle under ${releaseOutDir}`)
    }
    for (const appPath of appPaths) {
      const args = [verifyScript, '--app', appPath]
      if (!hasMacSigning) args.push('--allow-unsigned')
      execFileSync(process.execPath, args, { stdio: 'inherit' })
    }
  }

  let credArgs
  if (APPLE_KEYCHAIN_PROFILE) {
    credArgs = ['--keychain-profile', APPLE_KEYCHAIN_PROFILE]
  } else if (APPLE_ID && APPLE_APP_SPECIFIC_PASSWORD && APPLE_TEAM_ID) {
    credArgs = [
      '--apple-id', APPLE_ID,
      '--password', APPLE_APP_SPECIFIC_PASSWORD,
      '--team-id', APPLE_TEAM_ID
    ]
  } else {
    console.warn('[notarize] no Apple credentials in the environment — dmg left un-notarized')
    return extraArtifacts
  }
  for (const file of result.artifactPaths.filter((p) => p.endsWith('.dmg'))) {
    execFileSync('xcrun', ['notarytool', 'submit', file, ...credArgs, '--wait'], {
      stdio: 'inherit'
    })
    execFileSync('xcrun', ['stapler', 'staple', file], { stdio: 'inherit' })
  }
  return extraArtifacts
}
