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
const { existsSync } = require('fs')
const { resolve } = require('path')

exports.default = function (result) {
  if (process.platform !== 'darwin') return []
  const extraArtifacts = []

  // Sign macOS update .zip archives with detached Ed25519 .sig before upload when key is configured.
  const hasSigningKey = Boolean(
    process.env.UPDATE_SIGNING_KEY_PATH?.trim() || process.env.UPDATE_SIGNING_KEY?.trim(),
  )
  const signScript = resolve(__dirname, '../../../scripts/sign-update.mjs')
  const zipFiles = result.artifactPaths.filter((p) => p.endsWith('.zip'))
  if (hasSigningKey && existsSync(signScript)) {
    for (const zipPath of zipFiles) {
      execFileSync(process.execPath, [signScript, '--zip', zipPath], { stdio: 'inherit' })
      const sigPath = `${zipPath}.sig`
      if (existsSync(sigPath)) extraArtifacts.push(sigPath)
    }
  } else if (zipFiles.length > 0) {
    console.warn(
      '[sign-update] UPDATE_SIGNING_KEY_PATH / UPDATE_SIGNING_KEY not set — macOS .zip left without .sig',
    )
  }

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
