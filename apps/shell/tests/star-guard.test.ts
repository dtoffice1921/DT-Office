import { mkdirSync, mkdtempSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve, sep } from 'node:path'
import { describe, expect, it } from 'vitest'
import { validateKnowledgeReadPath, validateStarrablePath } from '../src/main/star-guard'

describe('star-guard', () => {
  it('allows starring and reading regular files inside roots or tracked non-starred paths', () => {
    const base = realpathSync(mkdtempSync(join(tmpdir(), 'star-guard-ok-')))
    const root = join(base, 'Docs')
    const extra = join(base, 'Recents')
    mkdirSync(root, { recursive: true })
    mkdirSync(extra, { recursive: true })
    const doc = join(root, 'notes.docx')
    const recent = join(extra, 'recent.md')
    writeFileSync(doc, 'hello')
    writeFileSync(recent, 'hi')

    try {
      const rootPrefix = root.endsWith(sep) ? root : `${root}${sep}`
      const sources = {
        insideAnyRoot: (p: string) => resolve(p).startsWith(rootPrefix),
        trackedPaths: [recent],
      }

      const validDoc = validateStarrablePath(doc, sources)
      expect(validDoc).toBeTruthy()
      expect(validateKnowledgeReadPath(doc, [validDoc!], sources)).toBe(validDoc)

      const validRecent = validateStarrablePath(recent, sources)
      expect(validRecent).toBeTruthy()
      expect(validateKnowledgeReadPath(recent, [validRecent!], sources)).toBe(validRecent)
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('blocks starring outside allowlist, symlink escapes, directories, and sensitive configs', () => {
    const base = realpathSync(mkdtempSync(join(tmpdir(), 'star-guard-attack-')))
    const root = join(base, 'Docs')
    const outside = join(base, 'Outside')
    const userData = join(base, 'userData')
    mkdirSync(root, { recursive: true })
    mkdirSync(outside, { recursive: true })
    mkdirSync(userData, { recursive: true })

    const secret = join(outside, 'secret.txt')
    const escapeLink = join(root, 'leak.txt')
    const aiSettings = join(root, 'ai-settings.json')
    const subDir = join(root, 'subdir')
    mkdirSync(subDir, { recursive: true })
    writeFileSync(secret, 'top-secret')
    writeFileSync(aiSettings, '{"apiKey":"x"}')
    symlinkSync(secret, escapeLink)

    try {
      const rootPrefix = root.endsWith(sep) ? root : `${root}${sep}`
      const sources = {
        insideAnyRoot: (p: string) => resolve(p).startsWith(rootPrefix),
        trackedPaths: [],
      }

      expect(validateStarrablePath(secret, sources, userData)).toBeNull()
      expect(validateStarrablePath(escapeLink, sources, userData)).toBeNull()
      expect(validateStarrablePath(subDir, sources, userData)).toBeNull()
      expect(validateStarrablePath(aiSettings, sources, userData)).toBeNull()
      expect(validateStarrablePath('/etc/passwd', sources, userData)).toBeNull()

      // Even if someone tampered with starred.json to add secret/escapeLink, kb:read rejects it
      expect(validateKnowledgeReadPath(secret, [secret], sources, userData)).toBeNull()
      expect(validateKnowledgeReadPath(escapeLink, [escapeLink], sources, userData)).toBeNull()
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })
})
