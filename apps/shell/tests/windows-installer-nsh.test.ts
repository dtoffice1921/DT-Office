import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'

const shellRoot = resolve(import.meta.dirname, '..')
const nsh = readFileSync(resolve(shellRoot, 'build/installer.nsh'), 'utf8')
const mainEntry = readFileSync(resolve(shellRoot, 'src/main/index.ts'), 'utf8')

function loadBuilderConfig() {
  const mod = { exports: {} as Record<string, unknown> }
  runInNewContext(readFileSync(resolve(shellRoot, 'electron-builder.cjs'), 'utf8'), {
    module: mod,
    exports: mod.exports,
    require,
    process,
    __dirname: shellRoot,
  })
  return mod.exports as {
    appId: string
    productName: string
    mac: { icon: string }
    win: { icon: string }
    nsis: { oneClick: boolean; allowToChangeInstallationDirectory: boolean }
  }
}

describe('Windows NSIS installer and shortcut refresh config', () => {
  it('preserves appId, productName, icons, and assisted in-place NSIS configuration', () => {
    const cfg = loadBuilderConfig()
    expect(cfg.appId).toBe('com.genoffice.app')
    expect(cfg.productName).toBe('DT Office')
    expect(cfg.mac.icon).toBe('build/dt-office.icns')
    expect(cfg.win.icon).toBe('build/dt-office.ico')
    expect(cfg.nsis.oneClick).toBe(false)
    expect(cfg.nsis.allowToChangeInstallationDirectory).toBe(true)
  })

  it('sets Windows AppUserModelId matching electron-builder appId', () => {
    expect(mainEntry).toContain("app.setAppUserModelId('com.genoffice.app')")
  })

  it('strips quotes from /D=... in customInit and keeps non-DT-Office install folders in-place', () => {
    expect(nsh).toContain('!macro customInit')
    expect(nsh).toContain('StrCpy $INSTDIR $INSTDIR -1')
    expect(nsh).toContain('"$INSTDIR" == "$R0\\${APP_FILENAME}"')
    expect(nsh).toContain('GenOffice.exe')
  })

  it('rewrites Desktop and Start Menu shortcuts to $appExe and refreshes Explorer icon cache', () => {
    expect(nsh).toContain('!macro GenOfficeRefreshShortcuts')
    expect(nsh).toContain('CreateShortCut "$newStartMenuLink" "$appExe" "" "$appExe" 0')
    expect(nsh).toContain('CreateShortCut "$newDesktopLink" "$appExe" "" "$appExe" 0')
    expect(nsh).toContain('WinShell::SetLnkAUMI "$newDesktopLink" "${APP_ID}"')
    expect(nsh).toContain('"$DESKTOP\\GenOffice.lnk"')
    expect(nsh).toContain('"$SMPROGRAMS\\GenOffice.lnk"')
    expect(nsh).toContain('SetShellVarContext current')
    expect(nsh).toContain('SHChangeNotify(i 0x00002000, i 0x0005, w "$newDesktopLink", p 0)')
    expect(nsh).toContain('ie4uinit.exe')
  })
})
