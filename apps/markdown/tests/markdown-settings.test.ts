import { mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ENCRYPTED_SECRET_PREFIX, type SafeStorageLike } from '@dtoffice/ai-provider'
import { describe, expect, it } from 'vitest'
import {
  maskImageHostForIpc,
  readImageHostConfigFromFile,
  readMarkdownSettingsFile,
  saveImageHostConfigToFile,
  writeMarkdownSettingsFile,
} from '../src/main/markdown-settings'

function makeLongCipherStorage(): SafeStorageLike {
  // Produces ciphertexts well over 256 chars to verify decrypt runs BEFORE 256-char normalization
  const pad = 'A'.repeat(240)
  return {
    isEncryptionAvailable: () => true,
    encryptString: (plain) => Buffer.from(`${pad}:${plain}`, 'utf8'),
    decryptString: (buf) => {
      const s = buf.toString('utf8')
      const prefix = `${pad}:`
      if (!s.startsWith(prefix)) throw new Error('decrypt failed')
      return s.slice(prefix.length)
    },
  }
}

describe('markdown-settings', () => {
  it('encrypts secrets with 0o600 permissions, preserves long ciphertexts, masks IPC, and keeps encrypted host across theme writes', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'md-settings-test-'))
    const filePath = join(dir, 'markdown-settings.json')
    const storage = makeLongCipherStorage()

    try {
      const saveRes = await saveImageHostConfigToFile(
        filePath,
        {
          kind: 's3',
          endpoint: 'https://r2.example.com',
          bucket: 'assets',
          accessKeyId: 'AKIAEXAMPLE',
          secretAccessKey: 'super-secret-key-9876',
        },
        storage,
      )
      expect(saveRes.ok).toBe(true)
      expect(saveRes.saved?.secretAccessKey).toBe('super-secret-key-9876')

      if (process.platform !== 'win32') {
        expect(statSync(filePath).mode & 0o777).toBe(0o600)
      }

      const rawDisk = JSON.parse(readFileSync(filePath, 'utf8')) as {
        imageHost: { secretAccessKey: string }
      }
      expect(rawDisk.imageHost.secretAccessKey.startsWith(ENCRYPTED_SECRET_PREFIX)).toBe(true)
      expect(rawDisk.imageHost.secretAccessKey.length).toBeGreaterThan(300)
      expect(rawDisk.imageHost.secretAccessKey).not.toContain('super-secret-key-9876')

      // Decryption runs before 256-char normalization, so >300-char ciphertext survives intact
      const decrypted = await readImageHostConfigFromFile(filePath, storage)
      expect(decrypted?.secretAccessKey).toBe('super-secret-key-9876')

      // IPC masking hides real secret while keeping shape truthy
      const masked = maskImageHostForIpc(decrypted)
      expect(masked?.secretAccessKey).toBe('••••9876')

      // Saving unrelated endpoint change with masked secret preserves real encrypted key
      const updateRes = await saveImageHostConfigToFile(
        filePath,
        { ...masked, bucket: 'new-bucket' },
        storage,
      )
      expect(updateRes.ok).toBe(true)
      expect(updateRes.saved?.bucket).toBe('new-bucket')
      expect(updateRes.saved?.secretAccessKey).toBe('super-secret-key-9876')

      // Writing markdownTheme keeps encrypted imageHost untouched
      const cur = await readMarkdownSettingsFile(filePath)
      cur.markdownTheme = 'sepia'
      await writeMarkdownSettingsFile(filePath, cur)
      const afterTheme = await readImageHostConfigFromFile(filePath, storage)
      expect(afterTheme?.secretAccessKey).toBe('super-secret-key-9876')
      expect(afterTheme?.bucket).toBe('new-bucket')
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('lazily migrates legacy plaintext markdown-settings.json on read and fails closed on corrupt ciphertext', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'md-settings-migrate-'))
    const filePath = join(dir, 'markdown-settings.json')
    const storage = makeLongCipherStorage()

    try {
      writeFileSync(
        filePath,
        JSON.stringify({
          imageHost: {
            kind: 'smms',
            token: 'legacy-plain-smms-token-4321',
          },
        }),
        { mode: 0o644 },
      )

      const loaded = await readImageHostConfigFromFile(filePath, storage)
      expect(loaded?.kind).toBe('smms')
      expect(loaded?.token).toBe('legacy-plain-smms-token-4321')

      const migrated = JSON.parse(readFileSync(filePath, 'utf8')) as {
        imageHost: { token: string }
      }
      expect(migrated.imageHost.token.startsWith(ENCRYPTED_SECRET_PREFIX)).toBe(true)
      if (process.platform !== 'win32') {
        expect(statSync(filePath).mode & 0o777).toBe(0o600)
      }

      // Corrupt ciphertext fails closed to null
      expect(await readImageHostConfigFromFile(filePath, null)).toBeNull()
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
