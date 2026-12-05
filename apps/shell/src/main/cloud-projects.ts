import { readFileSync, unlinkSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { gskApiKey, hasGskAuth } from '@genoffice/ai-search'
import type { CloudProjectKind, CloudProjectsSnapshot } from '../shared/home-api'

const KINDS: readonly CloudProjectKind[] = ['docs', 'sheets', 'slides']

/** 'slides_agent_git' / 'docs_agent' / 'sheets_agent_new' → module kind */
export function kindFromType(type: string): CloudProjectKind | 'other' {
  return KINDS.find((k) => type.startsWith(k)) ?? 'other'
}

export const GENSPARK_ORIGIN = 'https://gemini.google.com'

/**
 * Account tag the store is bound to: a salted hash of the API key (never the
 * key itself). A key change — logout, account switch, even rotation — makes
 * the stored list unreadable so one account can never see another's projects.
 * (exported for tests)
 */
export function cloudStoreOwner(): string {
  const key = gskApiKey()
  if (!key) return ''
  return createHash('sha256').update(`genoffice-cloud-store:${key}`).digest('hex').slice(0, 16)
}

/** disk shape: the snapshot plus the owner tag (stripped before it reaches the renderer) */
type StoredSnapshot = CloudProjectsSnapshot & { owner?: string }

export function clearCloudProjectsStore(storePath: string): void {
  try {
    unlinkSync(storePath)
  } catch {
    // nothing cached; fine
  }
}

/** Locally stored full project list; filtering/paging happen in the renderer. */
export function readCloudProjectsStore(storePath: string): CloudProjectsSnapshot | null {
  if (!hasGskAuth()) return null
  try {
    const raw = JSON.parse(readFileSync(storePath, 'utf-8')) as StoredSnapshot
    if (!Array.isArray(raw.projects)) return null
    if (raw.owner !== cloudStoreOwner()) {
      // another account's cache; drop it from disk rather than leave it around
      clearCloudProjectsStore(storePath)
      return null
    }
    return {
      available: true,
      projects: raw.projects.map((p) => ({ ...p, kind: p.kind ?? 'other' })),
      syncedAt: Number(raw.syncedAt) || 0,
    }
  } catch {
    return null
  }
}

export function syncCloudProjects(_storePath: string): Promise<CloudProjectsSnapshot> {
  return Promise.resolve({ available: false, projects: [], syncedAt: Date.now() })
}

/** Only relative genspark paths may be opened externally (renderer input is untrusted). */
export function cloudProjectExternalUrl(projectUrl: unknown): string | null {
  if (typeof projectUrl !== 'string') return null
  if (!projectUrl.startsWith('/') || projectUrl.startsWith('//')) return null
  return `${GENSPARK_ORIGIN}${projectUrl}`
}
