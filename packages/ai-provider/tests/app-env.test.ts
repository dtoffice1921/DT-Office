import { join, resolve } from 'node:path'
import { describe, expect, it, vi } from 'vitest'

const disk = vi.hoisted(() => ({
  files: new Map<string, string>(),
  reads: [] as string[],
  kind: 'regular',
}))
vi.mock('node:fs', async (importOriginal) => ({
  ...(await importOriginal<typeof import('node:fs')>()),
  lstatSync: () => ({
    isDirectory: () => disk.kind !== 'linked profile',
    isFile: () => disk.kind !== 'symlink',
    nlink: disk.kind === 'hardlink' ? 2 : 1,
  }),
  realpathSync: (path: string) => path,
  existsSync: (path: string) => disk.files.has(path),
  readFileSync: (path: string) => {
    disk.reads.push(path)
    return disk.files.get(path)
  },
  mkdirSync: () => {},
  chmodSync: () => {},
  writeFileSync: (path: string, content: string) => disk.files.set(path, content),
  renameSync: (from: string, to: string) => {
    disk.files.set(to, disk.files.get(from)!)
    disk.files.delete(from)
  },
  unlinkSync: (path: string) => disk.files.delete(path),
}))

describe('profile-only .env migration', () => {
  it.each([
    'external',
    'symlink',
    'linked profile',
    'hardlink',
    'regular',
    'conflict',
    'duplicate',
  ])('%s', async (kind) => {
    const { migrateLegacyPlaintextSecrets, encryptSecret, decryptSecret } =
      await import('../src/secret-store')
    disk.files.clear()
    disk.reads.length = 0
    disk.kind = kind
    const root = resolve('profile')
    const primaryAiSettingsPath = join(root, 'ai-settings.json')
    const path = join(kind === 'external' ? root + '-other' : root, '.env')
    const storage = {
      isEncryptionAvailable: () => true,
      encryptString: (s: string) => Buffer.from('sealed:' + s),
      decryptString: (b: Buffer) => b.toString().slice(7),
    }
    const other = '  # keep\r\nSETTING=x  \r\n'
    const original =
      'GEMINI_API_KEY=sample\r\n' + other + (kind === 'duplicate' ? 'GEMINI_API_KEY=second' : '')
    disk.files.set(path, original)
    if (kind === 'conflict') {
      disk.files.set(
        primaryAiSettingsPath,
        JSON.stringify({ providers: { gemini: { apiKey: encryptSecret('prior', storage) } } }),
      )
    }
    const result = migrateLegacyPlaintextSecrets({
      aiSettingsPaths: [],
      primaryAiSettingsPath,
      storage,
      envPaths: [path],
    })
    expect(result.migratedEnvFiles).toBe(kind === 'regular' ? 1 : 0)
    expect(disk.files.get(path)).toBe(kind === 'regular' ? other : original)
    if (kind === 'regular' || kind === 'conflict') {
      const saved = JSON.parse(disk.files.get(primaryAiSettingsPath)!)
      expect(decryptSecret(saved.providers.gemini.apiKey, storage)).toBe(
        kind === 'regular' ? 'sample' : 'prior',
      )
    } else if (kind !== 'duplicate') {
      expect(disk.reads).toEqual([])
      expect(disk.files.has(primaryAiSettingsPath)).toBe(false)
    }
  })
})
