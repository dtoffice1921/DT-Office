import { describe, expect, it } from 'vitest'

import {
  collectLaunchPaths,
  decodeOpenFilePath,
  isReadableFile,
  isTemporaryOrCachePath,
  preserveTempOrCacheFile,
} from '../src/main/launch-paths'

describe('collectLaunchPaths', () => {
  it('collects supported argv files in order and removes duplicates', () => {
    expect(
      collectLaunchPaths(
        ['GenOffice.exe', 'first.docx', 'notes.rtf', 'second.xlsx', 'first.docx'],
        undefined,
        () => true,
      ),
    ).toEqual(['first.docx', 'second.xlsx'])
  })

  it('accepts a .tsv from argv or the second-instance payload', () => {
    expect(
      collectLaunchPaths(['GenOffice.app', '/data/variants.tsv'], undefined, () => true),
    ).toEqual(['/data/variants.tsv'])
  })

  it('accepts the legacy Word .doc/.dot documents in either case', () => {
    expect(
      collectLaunchPaths(
        ['GenOffice.app', '/tmp/legacy.doc', '/tmp/TEMPLATE.DOT'],
        undefined,
        () => true,
      ),
    ).toEqual(['/tmp/legacy.doc', '/tmp/TEMPLATE.DOT'])
    expect(
      collectLaunchPaths(['GenOffice.exe'], { launchPaths: ['/tmp/letter.Doc'] }, () => true),
    ).toEqual(['/tmp/letter.Doc'])
  })

  /**
   * A `.txt` or `.json` is now a document the text app opens, so dropping one
   * from argv (or from a second-instance payload, or from a Finder open-file)
   * left the shell at Home with no explanation — the file had been accepted as
   * a path and then thrown away before it ever reached the open route.
   */
  it('accepts the text app extensions from argv', () => {
    expect(collectLaunchPaths(['GenOffice.app', '/notes.txt'], undefined, () => true)).toEqual([
      '/notes.txt',
    ])
    expect(collectLaunchPaths(['GenOffice.app', '/data.json'], undefined, () => true)).toEqual([
      '/data.json',
    ])
    expect(collectLaunchPaths(['GenOffice.app', '/NOTES.TXT'], undefined, () => true)).toEqual([
      '/NOTES.TXT',
    ])
    expect(collectLaunchPaths(['GenOffice.app', '/data.json.md'], undefined, () => true)).toEqual([
      '/data.json.md',
    ])
  })

  it('accepts the text app extensions from the second-instance payload', () => {
    expect(
      collectLaunchPaths(['GenOffice.exe'], { launchPaths: ['/notes.txt'] }, () => true),
    ).toEqual(['/notes.txt'])
  })

  it('still drops a path nothing opens', () => {
    // a file that exists but is not a document the shell can route
    expect(collectLaunchPaths(['GenOffice.app', '/photo.png'], undefined, () => true)).toEqual([])
    expect(collectLaunchPaths(['GenOffice.app', '/notes.txt'], undefined, () => false)).toEqual([])
  })

  it('collects argv and second-instance payload files without duplicates', () => {
    expect(
      collectLaunchPaths(
        ['GenOffice.exe', 'first.docx', 'second.pptx'],
        {
          launchPaths: ['first.docx', 'third.pdf', 42, ''],
          launchPath: 'legacy.md',
        },
        () => true,
      ),
    ).toEqual(['first.docx', 'second.pptx', 'third.pdf', 'legacy.md'])
  })

  it('accepts a legacy launchPath payload', () => {
    expect(
      collectLaunchPaths(['GenOffice.exe'], { launchPath: 'legacy.docx' }, () => true),
    ).toEqual(['legacy.docx'])
  })

  it('falls back to the first existing unsupported argv file', () => {
    expect(
      collectLaunchPaths(
        ['GenOffice.exe', 'missing.doc', 'legacy.rtf'],
        undefined,
        (path) => path === 'legacy.rtf',
      ),
    ).toEqual(['legacy.rtf'])
    // .doc is no longer unsupported: an existing one is collected through the
    // docs route instead of the fallback
    expect(
      collectLaunchPaths(
        ['GenOffice.exe', 'legacy.doc', 'unsupported.rtf'],
        undefined,
        (path) => path === 'legacy.doc' || path === 'unsupported.rtf',
      ),
    ).toEqual(['legacy.doc'])
  })

  it('decodes file:// URIs and percent-encoded paths in argv and payload', () => {
    expect(
      collectLaunchPaths(
        ['GenOffice.app', 'file:///tmp/Quarterly%20Report.docx', '/tmp/My%20Document.xlsx'],
        { launchPaths: ['file:///tmp/Shared%20Notes.docx'] },
        () => true,
      ),
    ).toEqual([
      '/tmp/Quarterly Report.docx',
      '/tmp/My Document.xlsx',
      '/tmp/Shared Notes.docx',
    ])
  })

  it('decodeOpenFilePath properly normalizes paths', () => {
    expect(decodeOpenFilePath('file:///Users/test/Documents/file%20name.docx')).toBe(
      '/Users/test/Documents/file name.docx',
    )
    expect(decodeOpenFilePath('/Users/test/Downloads/my%20file.docx')).toBe(
      '/Users/test/Downloads/my file.docx',
    )
    expect(decodeOpenFilePath('/Users/test/plain path.docx')).toBe(
      '/Users/test/plain path.docx',
    )
    expect(decodeOpenFilePath('')).toBe('')
  })

  it('isTemporaryOrCachePath detects ephemeral temp folders', () => {
    expect(
      isTemporaryOrCachePath(
        '/private/var/folders/qf/4ntkhdqs10v7_zy645_ttchm0000gn/T/UUID/document.docx',
      ),
    ).toBe(true)
    expect(isTemporaryOrCachePath('/tmp/test.docx')).toBe(true)
    expect(isTemporaryOrCachePath('/private/tmp/test.docx')).toBe(true)
    expect(isTemporaryOrCachePath('/Users/test/Library/Caches/com.google.Gemini/file.docx')).toBe(true)
    expect(
      isTemporaryOrCachePath(
        '/Users/test/Library/Group Containers/group.com.apple.notes/Accounts/Media/file.docx',
      ),
    ).toBe(true)
    expect(isTemporaryOrCachePath('/Users/test/Documents/file.docx')).toBe(false)
    expect(isTemporaryOrCachePath('/Users/test/Downloads/file.docx')).toBe(false)
  })

  it('isReadableFile verifies real read permission', () => {
    expect(isReadableFile(__filename)).toBe(true)
    expect(isReadableFile('/non/existent/path.docx')).toBe(false)
    expect(isReadableFile('')).toBe(false)
  })

  it('preserveTempOrCacheFile copies temp files and falls back to external-cache', () => {
    const fakeUserData = '/tmp/fake-user-data-test'
    expect(
      preserveTempOrCacheFile(
        '/private/var/folders/qf/xyz/T/non-existent.docx',
        fakeUserData,
      ),
    ).toBe('/private/var/folders/qf/xyz/T/non-existent.docx')
  })
})
