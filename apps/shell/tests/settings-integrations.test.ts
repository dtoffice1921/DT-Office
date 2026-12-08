/**
 * @vitest-environment jsdom
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { HomeApi } from '../src/shared/home-api'
import type { IntegrationsApi, IntegrationsStatus } from '../src/shared/integrations-api'
import {
  IntegrationsPane,
  mcpClaudeCommand,
  mcpConfigJson,
  mcpLaunch,
  skillUpdateDue,
} from '../src/renderer/src/IntegrationsPane'
import { LocaleProvider, useI18n } from '../src/renderer/src/locale'
import { SettingsModal, type SettingsModalProps } from '../src/renderer/src/SettingsModal'

function PaneHost({ onSkillUpdateDue }: { onSkillUpdateDue?: (due: boolean) => void }) {
  const { t } = useI18n()
  return createElement(IntegrationsPane, {
    t,
    onStatus: (st) => onSkillUpdateDue?.(skillUpdateDue(st)),
  })
}

const actEnvironment = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root

beforeEach(() => {
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  window.aiOffice = {
    getTheme: async () => 'system',
    getDefaultSaveDir: async () => '',
    getAnalyticsEnabled: async () => true,
    getAutoSaveDefault: async () => ({ on: false, updatedAt: 0 }),
    getAiPanelPrefs: async () => ({ fontSize: 'default', spellcheck: true }),
    getUpdateChannel: async () => 'stable',
    getAppVersion: async () => '1.0.0',
    githubStars: async () => null,
  } as unknown as HomeApi
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

async function flush(): Promise<void> {
  await act(async () => {
    await Promise.resolve()
    await Promise.resolve()
  })
}

async function click(el: Element | null | undefined): Promise<void> {
  expect(el).toBeTruthy()
  await act(async () => {
    ;(el as HTMLButtonElement).click()
    await Promise.resolve()
  })
  await flush()
}

function buttonWithText(text: string, scope: ParentNode = host): HTMLButtonElement | undefined {
  return [...scope.querySelectorAll('button')].find((b) => b.textContent?.trim() === text)
}

function baseStatus(): IntegrationsStatus {
  return {
    cli: {
      status: 'missing',
      location: '/usr/local/bin/dtoffice',
      manual:
        'sudo ln -sf /Applications/DTOffice.app/Contents/Resources/cli/dtoffice /usr/local/bin/dtoffice',
      launcherDir: '/Applications/DTOffice.app/Contents/Resources/cli',
      ephemeral: false,
      version: '0.4.0',
    },
    skillVersion: '2.1.0',
    skillNeedsCli: '0.4.0',
    legacy: [],
    agents: [
      {
        id: 'claude-code',
        label: 'Claude Code',
        skillsDir: '/home/u/.claude/skills',
        state: { status: 'missing', path: '/home/u/.claude/skills/dtoffice/SKILL.md' },
      },
      {
        id: 'codex',
        label: 'Codex',
        skillsDir: '/home/u/.codex/skills',
        state: {
          status: 'outdated',
          path: '/home/u/.codex/skills/dtoffice/SKILL.md',
          installedVersion: '2.0.0',
          older: true,
        },
      },
      {
        id: 'cursor',
        label: 'Cursor',
        skillsDir: '/home/u/.cursor/skills',
        state: {
          status: 'foreign',
          path: '/home/u/.cursor/skills/dtoffice/SKILL.md',
          installedVersion: '2.1.0',
        },
      },
    ],
  }
}

async function openIntegrations(
  api: Partial<IntegrationsApi>,
  extra: Partial<SettingsModalProps> = {},
): Promise<void> {
  window.aiOfficeIntegrations = api as IntegrationsApi
  await act(async () => {
    root.render(
      createElement(
        LocaleProvider,
        { initial: 'en' },
        createElement(PaneHost, { onSkillUpdateDue: extra.onSkillUpdateDue }),
      ),
    )
    await Promise.resolve()
  })
  await flush()
}

describe('Settings → Integrations', () => {
  it('lists detected agents with their state and offers the matching actions', async () => {
    await openIntegrations({ status: async () => baseStatus(), copyText: async () => {} })
    const rows = [...host.querySelectorAll('.set-intg-row')]
    expect(rows.map((r) => r.getAttribute('data-agent'))).toEqual([
      'claude-code',
      'codex',
      'cursor',
    ])
    expect(rows[0]!.textContent).toContain('Skill not installed')
    expect(buttonWithText('Install', rows[0]!)).toBeTruthy()
    expect(rows[1]!.textContent).toContain('Installed 2.0.0, update to 2.1.0 available')
    expect(buttonWithText('Update', rows[1]!)).toBeTruthy()
    expect(buttonWithText('Uninstall', rows[1]!)).toBeTruthy()
    // foreign and current: shown, no button
    expect(rows[2]!.textContent).toContain('Installed 2.1.0 (not by this app)')
    expect(rows[2]!.querySelectorAll('button')).toHaveLength(0)
    // CLI block: launcher path, PATH state in plain words, the manual command as copyable code
    expect(host.textContent).toContain('/Applications/DTOffice.app/Contents/Resources/cli')
    expect(host.textContent).toContain("not on your terminal's PATH")
    expect(host.querySelector('.set-intg-cli code')?.textContent).toContain('sudo ln -sf')
    expect(host.textContent).toContain('skill 2.1.0')
    // guidance: hero steps, one-of-three note, npx command shown inline
    expect(host.querySelectorAll('.set-intg-hero-steps li')).toHaveLength(3)
    expect(host.textContent).toContain('Pick any one of these three ways')
    // one "try it" block after both routes: its heading, the three prompt rows
    // (each copyable) and the closing note that names both routes
    expect(host.textContent).toContain('Try it')
    const examples = [...host.querySelectorAll('.set-intg-example')]
    expect(examples).toHaveLength(3)
    expect(examples.every((row) => row.querySelector('button'))).toBe(true)
    expect(host.textContent).toContain('through the command line or MCP')
    expect(host.textContent).toContain('npx skills add dtoffice1921/DT-Office --skill dtoffice')
    // MCP block: the launcher itself while dtoffice is not on the PATH, as a command and as JSON
    const mcp = [...host.querySelectorAll('.set-intg-mcp code')].map((c) => c.textContent)
    expect(mcp[0]).toBe(
      'claude mcp add --transport stdio dtoffice -- /Applications/DTOffice.app/Contents/Resources/cli/dtoffice mcp',
    )
    expect(JSON.parse(mcp[1]!)).toEqual({
      mcpServers: {
        dtoffice: {
          command: '/Applications/DTOffice.app/Contents/Resources/cli/dtoffice',
          args: ['mcp'],
        },
      },
    })
    expect(host.textContent).toContain('assistant picks one')
  })

  it('shows the copies the shared row replaced and removes them on request', async () => {
    const status = baseStatus()
    status.legacy = [
      {
        agent: 'codex',
        label: 'Codex',
        skillsDir: '/home/u/.codex/skills',
        path: '/home/u/.codex/skills/dtoffice/SKILL.md',
        ours: true,
      },
    ]
    let swept = 0
    await openIntegrations({
      status: async () => status,
      copyText: async () => {},
      sweepLegacySkillCopies: async () => {
        swept += 1
        return { removed: status.legacy, kept: [] }
      },
    })
    const legacyRow = host.querySelector('.set-intg-row[data-agent="legacy"]')
    expect(legacyRow).toBeTruthy()
    expect(legacyRow!.textContent).toContain('/home/u/.codex/skills/dtoffice/SKILL.md')
    await click(buttonWithText('Remove old copies', legacyRow!))
    expect(swept).toBe(1)
  })

  it('names the bare command once dtoffice is on the PATH and runs the app as Node on Windows', () => {
    expect(
      mcpLaunch({
        status: 'present',
        launcherDir: '/Applications/DTOffice.app/Contents/Resources/cli',
      }),
    ).toEqual({ command: 'dtoffice', args: ['mcp'] })
    const winDir = 'C:\\Users\\Jane Doe\\AppData\\Local\\Programs\\DTOffice\\resources\\cli'
    const win = {
      command: `${winDir}\\..\\..\\DTOffice.exe`,
      args: [`${winDir}\\dtoffice.cjs`, 'mcp'],
      env: { ELECTRON_RUN_AS_NODE: '1' },
    }
    expect(mcpLaunch({ status: 'missing', launcherDir: winDir })).toEqual(win)
    expect(mcpLaunch({ status: 'present', launcherDir: winDir })).toEqual(win)
    expect(mcpClaudeCommand(win)).toBe(
      `claude mcp add -e ELECTRON_RUN_AS_NODE=1 --transport stdio dtoffice -- "${win.command}" "${win.args[0]}" mcp`,
    )
    expect(JSON.parse(mcpConfigJson(win))).toEqual({ mcpServers: { dtoffice: win } })
    expect(
      mcpClaudeCommand({ command: '/Applications/Gen Office.app/cli/dtoffice', args: ['mcp'] }),
    ).toBe(
      'claude mcp add --transport stdio dtoffice -- "/Applications/Gen Office.app/cli/dtoffice" mcp',
    )
  })

  it('writes only after the path was shown and confirmed, then refreshes the row', async () => {
    const status = baseStatus()
    const install = vi.fn(async (target: { agentId?: string; dir?: string }) => {
      const row = status.agents.find((a) => a.id === target.agentId)!
      row.state = { status: 'installed', path: row.state.path, installedVersion: '2.1.0' }
      return row.state
    })
    await openIntegrations({
      status: async () => status,
      installSkill: install as IntegrationsApi['installSkill'],
    })
    const row = host.querySelector('[data-agent="claude-code"]')!
    await click(buttonWithText('Install', row))
    expect(install).not.toHaveBeenCalled()
    expect(row.textContent).toContain('Will write: /home/u/.claude/skills/dtoffice/SKILL.md')

    await click(buttonWithText('Cancel', row))
    expect(row.querySelector('.set-intg-confirm')).toBeNull()
    expect(install).not.toHaveBeenCalled()

    await click(buttonWithText('Install', row))
    await click(buttonWithText('Confirm', row))
    expect(install).toHaveBeenCalledWith({ agentId: 'claude-code' })
    const after = host.querySelector('[data-agent="claude-code"]')!
    expect(after.getAttribute('data-state')).toBe('installed')
    expect(after.textContent).toContain('Skill 2.1.0 installed · ready in your next chat')
    expect(buttonWithText('Uninstall', after)).toBeTruthy()
  })

  it('installs into a picked folder and saves the zip through the main process', async () => {
    const install = vi.fn(async () => ({
      status: 'installed' as const,
      path: '/x/dtoffice/SKILL.md',
      installedVersion: '2.1.0',
    }))
    const saveZip = vi.fn(async () => '/Users/u/Downloads/genoffice-skill-2.1.0.zip')
    await openIntegrations({
      status: async () => baseStatus(),
      pickSkillDir: async () => '/x',
      installSkill: install,
      saveSkillZip: saveZip,
    })
    await click(buttonWithText('Install into another folder…'))
    expect(host.textContent).toContain('Will write: /x/dtoffice/SKILL.md')
    await click(buttonWithText('Confirm'))
    expect(install).toHaveBeenCalledWith({ dir: '/x' })

    await click(buttonWithText('Download skill (zip)'))
    expect(saveZip).toHaveBeenCalledWith('Save skill')
    expect(host.textContent).toContain('Saved to /Users/u/Downloads/genoffice-skill-2.1.0.zip')
  })

  it('reports skillUpdateDue while a detected assistant holds an older skill, and SettingsModal hides Integrations/Skills and customizes About', async () => {
    const onDue = vi.fn()
    await openIntegrations(
      { status: async () => baseStatus() },
      { skillUpdateDue: true, onSkillUpdateDue: onDue },
    )
    // codex is outdated in baseStatus → the pane reports "update due" once it has probed
    expect(onDue).toHaveBeenLastCalledWith(true)

    const fresh = baseStatus()
    for (const a of fresh.agents) a.state = { status: 'missing', path: a.state.path }
    await openIntegrations(
      { status: async () => fresh },
      { skillUpdateDue: false, onSkillUpdateDue: onDue },
    )
    expect(onDue).toHaveBeenLastCalledWith(false)

    await act(async () => {
      root.render(
        createElement(
          LocaleProvider,
          { initial: 'en' },
          createElement(SettingsModal, {
            status: null,
            loggingOut: false,
            loginWaiting: false,
            loginUrl: null,
            urlCopied: false,
            onOpenLoginUrl: vi.fn(),
            onCopyLoginUrl: vi.fn(),
            onClose: vi.fn(),
            onLogin: vi.fn(),
            onLogout: vi.fn(),
          }),
        ),
      )
      await Promise.resolve()
    })
    await flush()
    expect(buttonWithText('Integrations')).toBeUndefined()
    expect(buttonWithText('Skills')).toBeUndefined()
    await click(buttonWithText('About'))
    expect(host.textContent).not.toContain('github.com/genspark-ai/genoffice')
    expect(host.textContent).toContain('v1.0.0')
    expect(host.textContent).toContain('DTOffice is developed by Van Loi Nguyen')
    expect(host.textContent).not.toContain('v1.0.0 · Van Loi Nguyen')
    expect(host.querySelector('.set-about-badge')).toBeNull()
  })
})
