import { describe, it, expect, beforeEach, afterEach } from 'vitest'
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  cloudStoreOwner,
  clearCloudProjectsStore,
  readCloudProjectsStore,
  syncCloudProjects,
} from '../src/main/cloud-projects'

const PROJECTS = [
  {
    projectId: 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee',
    title: 'Deck A',
    kind: 'slides',
    ctimeMs: 1_700_000_000_000,
    projectUrl: '/agents?id=aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee',
  },
]

describe('cloud projects store account binding', () => {
  let dir: string
  let storePath: string
  const envBefore = { key: process.env.GSK_API_KEY, disable: process.env.AI_SEARCH_DISABLE_GSK }

  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'cloud-store-'))
    storePath = join(dir, 'cloud-projects.json')
    delete process.env.AI_SEARCH_DISABLE_GSK
    process.env.GSK_API_KEY = 'test-key-account-a'
  })

  afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
    if (envBefore.key === undefined) delete process.env.GSK_API_KEY
    else process.env.GSK_API_KEY = envBefore.key
    if (envBefore.disable === undefined) delete process.env.AI_SEARCH_DISABLE_GSK
    else process.env.AI_SEARCH_DISABLE_GSK = envBefore.disable
  })

  const writeStore = (owner: string) => {
    writeFileSync(
      storePath,
      JSON.stringify({ available: true, projects: PROJECTS, syncedAt: 123, owner }),
    )
  }

  it('derives the owner tag from the key without containing it', () => {
    const tag = cloudStoreOwner()
    expect(tag).toMatch(/^[0-9a-f]{16}$/)
    expect(tag).not.toContain('test-key')
    process.env.GSK_API_KEY = 'test-key-account-b'
    expect(cloudStoreOwner()).not.toBe(tag)
  })

  it('serves the store back to the same account', () => {
    writeStore(cloudStoreOwner())
    const snap = readCloudProjectsStore(storePath)
    expect(snap?.projects.map((p) => p.title)).toEqual(['Deck A'])
    expect(snap?.syncedAt).toBe(123)
  })

  it("rejects and deletes another account's store", () => {
    writeStore(cloudStoreOwner())
    process.env.GSK_API_KEY = 'test-key-account-b'
    expect(readCloudProjectsStore(storePath)).toBeNull()
    expect(existsSync(storePath)).toBe(false)
  })

  it('rejects a legacy store without an owner tag', () => {
    writeFileSync(storePath, JSON.stringify({ available: true, projects: PROJECTS, syncedAt: 1 }))
    expect(readCloudProjectsStore(storePath)).toBeNull()
  })

  it('clearCloudProjectsStore removes the file and tolerates a missing one', () => {
    writeStore(cloudStoreOwner())
    clearCloudProjectsStore(storePath)
    expect(existsSync(storePath)).toBe(false)
    clearCloudProjectsStore(storePath)
  })
})

describe('cloud projects sync (disabled locally in DT Office)', () => {
  it('returns an unavailable empty snapshot without writing a store', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'cloud-sync-'))
    const storePath = join(dir, 'cloud-projects.json')
    try {
      const snap = await syncCloudProjects(storePath)
      expect(snap.available).toBe(false)
      expect(snap.projects).toEqual([])
      expect(existsSync(storePath)).toBe(false)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
