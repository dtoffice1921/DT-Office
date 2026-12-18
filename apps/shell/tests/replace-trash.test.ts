import { randomUUID } from 'node:crypto'
import { basename, dirname, join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'

const entries = vi.hoisted(() => new Map<string, number>())
const directories = vi.hoisted(() => new Set<string>())
vi.mock('node:crypto', async (importOriginal) => {
  const crypto = await importOriginal<typeof import('node:crypto')>()
  return { ...crypto, randomUUID: vi.fn(crypto.randomUUID) }
})
vi.mock('node:fs', async (importOriginal) => {
  const stat = (path: string) =>
    entries.has(path)
      ? { ino: entries.get(path), dev: 1, isDirectory: () => directories.has(path) }
      : undefined
  return {
    ...(await importOriginal<typeof import('node:fs')>()),
    existsSync: (path: string) => entries.has(path),
    statSync: stat,
    lstatSync: stat,
    renameSync: (from: string, to: string) => {
      if (!entries.has(from) || entries.has(to)) throw new Error(to)
      entries.set(to, entries.get(from)!)
      entries.delete(from)
    },
    rmSync: () => {
      throw new Error('unexpected removal')
    },
  }
})
vi.mock('../src/main/recent-files', () => ({}))
vi.mock('@dtoffice/electron-utils', () => ({}))

const errors = {
  badArgs: '',
  badName: '',
  missing: '',
  exists: '',
  failed: '',
  trashFailed: 'Trash failed',
}

describe('replacement transaction', () => {
  it.each([
    ['Báo cáo.2026.DOCX', false, /^Báo cáo\.2026 \(đã thay thế [0-9a-f]{8}\)\.DOCX$/],
    ['README', false, /^README \(đã thay thế [0-9a-f]{8}\)$/],
    ['Hồ sơ 1.0', true, /^Hồ sơ 1\.0 \(đã thay thế [0-9a-f]{8}\)$/],
    ['.draft.docx', false, /^\(đã thay thế [0-9a-f]{8}\) \.draft\.docx$/],
  ] as const)('keeps %s recognizable in Trash', async (name, folder, pattern) => {
    const { movePathsInto } = await import('../src/main/folder-tree')
    const from = join('src', name)
    const to = join('dest', name)
    entries.clear()
    directories.clear()
    entries.set('dest', 1)
    entries.set(from, 2)
    entries.set(to, 3)
    if (folder) directories.add(to)
    const prepare = vi.fn((_path: string, _parked: string) => vi.fn())
    const trash = vi.fn(async (path: string) => {
      entries.delete(path)
    })
    const result = await movePathsInto([from], 'dest', 'replace', errors, {
      replacedSuffix: 'đã thay thế',
      prepareReplacement: prepare,
      trashItem: trash,
    })
    expect(result.failed).toEqual([])
    expect(trash).toHaveBeenCalledOnce()
    const parked = trash.mock.calls[0]![0]
    expect(dirname(parked)).toBe('dest')
    expect(basename(parked)).not.toMatch(/^\./)
    expect(basename(parked)).toMatch(pattern)
    expect(prepare).toHaveBeenCalledWith(to, parked)
  })

  it.each(['success', 'refused', 'source reused', 'target changed'])('%s', async (mode) => {
    const { movePathsInto } = await import('../src/main/folder-tree')
    const from = join('src', 'report.docx')
    const to = join('dest', 'report.docx')
    entries.clear()
    directories.clear()
    entries.set('dest', 1)
    entries.set(from, 2)
    entries.set(to, 3)
    const existing = join('dest', 'report (replaced 12345678).docx')
    entries.set(existing, 5)
    vi.mocked(randomUUID).mockReturnValueOnce('12345678-abcd-4000-8000-123456789abc')
    let backup = ''
    const commit = vi.fn()
    const result = await movePathsInto([from], 'dest', 'replace', errors, {
      prepareReplacement: () => commit,
      trashItem: async (parked) => {
        backup = parked
        expect(entries.get(parked)).toBe(3)
        expect(commit).not.toHaveBeenCalled()
        if (mode === 'source reused') entries.set(from, 4)
        if (mode === 'target changed') entries.set(to, 4)
        if (mode !== 'success') throw new Error('denied')
        entries.delete(parked)
      },
    })
    expect(basename(backup)).toMatch(/^report \(replaced [0-9a-f]{8}\)\.docx$/)
    expect(backup).not.toBe(existing)
    expect(entries.get(existing)).toBe(5)
    if (mode === 'success') {
      expect(result.moved).toEqual([{ from, to }])
      expect(commit).toHaveBeenCalledOnce()
      expect(entries.get(to)).toBe(2)
      return
    }
    expect(result.moved).toEqual([])
    expect(result.failed[0].error).toContain(errors.trashFailed)
    expect(commit).not.toHaveBeenCalled()
    if (mode === 'target changed') {
      expect(entries.get(to)).toBe(4)
      expect(entries.get(backup)).toBe(3)
      expect(result.failed[0].error).toContain(`${backup} → ${to}`)
    } else if (mode === 'source reused') {
      expect(entries.get(from)).toBe(4)
      expect(entries.get(to)).toBe(3)
      const recovered = [...entries.keys()].find((path) => entries.get(path) === 2)
      expect(recovered).toBeTruthy()
      expect(result.failed[0].error).toContain(recovered!)
    } else {
      expect(entries.get(from)).toBe(2)
      expect(entries.get(to)).toBe(3)
      expect(entries.has(backup)).toBe(false)
    }
  })
})
