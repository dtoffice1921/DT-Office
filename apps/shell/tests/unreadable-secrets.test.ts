import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import {
  ENCRYPTED_SECRET_PREFIX,
  prepareKeyRecordForSave,
  type SecretCipher,
} from '@dtoffice/ai-provider'
import { collectUnreadableSecrets } from '../src/main/unreadable-secrets'

const tempDirs: string[] = []

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'unreadable-secrets-'))
  tempDirs.push(dir)
  return dir
}

function makeCipher(tag: string): SecretCipher {
  return {
    isAvailable: () => true,
    encryptString: (plain) => Buffer.from(`${tag}:${plain}`, 'utf8'),
    decryptString: (buf) => {
      const decoded = buf.toString('utf8')
      if (!decoded.startsWith(`${tag}:`)) throw new Error('Keychain ACL mismatch')
      return decoded.slice(tag.length + 1)
    },
  }
}

function blob(tag: string, secret: string): string {
  return `${ENCRYPTED_SECRET_PREFIX}${Buffer.from(`${tag}:${secret}`, 'utf8').toString('base64')}`
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('collectUnreadableSecrets', () => {
  it('reports unreadable legacy fileSearch.jevKeys entries', () => {
    const dir = makeTempDir()
    const aiPath = join(dir, 'ai-settings.json')
    const appPath = join(dir, 'app-settings.json')
    const cipher = makeCipher('CUR')

    writeFileSync(
      appPath,
      JSON.stringify({
        fileSearch: {
          rerank: true,
          jevEndpoint: 'kev',
          jevKeys: {
            kev: blob('OLD', 'sk-old-kev'),
            rizzo: blob('CUR', 'sk-cur-rizzo'),
          },
        },
      }),
    )

    expect(collectUnreadableSecrets(aiPath, appPath, cipher)).toEqual({
      aiSlots: [],
      fileSearchKeys: ['kev'],
    })
  })

  it('deduplicates and reports unreadable keys across both fileSearch.keys and fileSearch.jevKeys', () => {
    const dir = makeTempDir()
    const aiPath = join(dir, 'ai-settings.json')
    const appPath = join(dir, 'app-settings.json')
    const cipher = makeCipher('CUR')

    writeFileSync(
      aiPath,
      JSON.stringify({
        providers: {
          openai: { apiKey: blob('OLD', 'sk-old-openai'), model: 'gpt-5' },
          gemini: { apiKey: blob('CUR', 'AIza-cur'), model: 'gemini-3.5-flash' },
        },
      }),
    )
    writeFileSync(
      appPath,
      JSON.stringify({
        fileSearch: {
          keys: {
            openrouter: blob('OLD', 'sk-old-or'),
            kev: blob('OLD', 'sk-old-kev-dup'),
          },
          jevKeys: {
            kev: blob('OLD', 'sk-old-kev-dup'),
            rizzo: blob('OLD', 'sk-old-rizzo'),
          },
        },
      }),
    )

    expect(collectUnreadableSecrets(aiPath, appPath, cipher)).toEqual({
      aiSlots: ['providers.openai'],
      fileSearchKeys: ['openrouter', 'kev', 'rizzo'],
    })

    // Confirm prepareKeyRecordForSave still preserves unreadable jevKeys untouched.
    const preserved = prepareKeyRecordForSave(
      { kev: '', rizzo: '' },
      { kev: blob('OLD', 'sk-old-kev-dup'), rizzo: blob('OLD', 'sk-old-rizzo') },
      cipher,
    )
    expect(preserved).toEqual({
      kev: blob('OLD', 'sk-old-kev-dup'),
      rizzo: blob('OLD', 'sk-old-rizzo'),
    })
  })
})
