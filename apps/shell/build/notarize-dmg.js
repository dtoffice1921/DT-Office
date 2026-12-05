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

  if (process.platform !== 'darwin') return extraArtifacts

  const { APPLE_KEYCHAIN_PROFILE, APPLE_ID, APPLE_APP_SPECIFIC_PASSWORD, APPLE_TEAM_ID } =
    process.env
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
