import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { MAX_LOCAL_IMAGE_BYTES, validateLocalImagePath } from '../src/main/local-image-guard'

const PNG_HEADER = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d])

describe('local-image-guard', () => {
  it('allows real PNG/JPEG/GIF images inside allowedRoots and explicitly picker-granted paths', () => {
    const base = mkdtempSync(join(tmpdir(), 'sheets-img-guard-'))
    const pictures = join(base, 'Pictures')
    const pickedDir = join(base, 'Picked')
    mkdirSync(pictures, { recursive: true })
    mkdirSync(pickedDir, { recursive: true })
    const inPictures = join(pictures, 'logo.png')
    const pickedFile = join(pickedDir, 'chart.jpg')
    writeFileSync(inPictures, PNG_HEADER)
    writeFileSync(pickedFile, Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10]))

    try {
      const okRoot = validateLocalImagePath(inPictures, {
        homeDir: base,
        allowedRoots: [pictures],
      })
      expect(okRoot.ok).toBe(true)

      const okPicked = validateLocalImagePath(pickedFile, {
        homeDir: base,
        allowedRoots: [pictures],
        authorizedPaths: new Set([pickedFile]),
      })
      expect(okPicked.ok).toBe(true)
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })

  it('rejects non-image files in Documents/Desktop, disguised extensions, outside paths, symlink escapes, and >20MB files', () => {
    const base = mkdtempSync(join(tmpdir(), 'sheets-img-attack-'))
    const documents = join(base, 'Documents')
    const outside = join(base, 'Outside')
    const sshDir = join(base, '.ssh')
    mkdirSync(documents, { recursive: true })
    mkdirSync(outside, { recursive: true })
    mkdirSync(sshDir, { recursive: true })

    const docSecret = join(documents, 'notes.txt')
    const fakePng = join(documents, 'disguised.png')
    const outsideImg = join(outside, 'secret.png')
    const sshFile = join(sshDir, 'id_rsa')
    const escapeLink = join(documents, 'escape.png')
    const bigImg = join(documents, 'huge.png')
    writeFileSync(docSecret, 'confidential text')
    writeFileSync(fakePng, '{"apiKey":"not-an-image"}')
    writeFileSync(outsideImg, PNG_HEADER)
    writeFileSync(sshFile, 'private')
    symlinkSync(outsideImg, escapeLink)
    writeFileSync(bigImg, Buffer.concat([PNG_HEADER, Buffer.alloc(MAX_LOCAL_IMAGE_BYTES)]))

    try {
      const opts = {
        homeDir: base,
        allowedRoots: [documents],
        userDataDir: join(base, 'userData'),
      }
      expect(validateLocalImagePath('relative.png', opts)).toEqual({
        ok: false,
        reason: 'not-absolute',
      })
      expect(validateLocalImagePath(docSecret, opts)).toEqual({
        ok: false,
        reason: 'bad-type',
      })
      expect(validateLocalImagePath(fakePng, opts)).toEqual({
        ok: false,
        reason: 'bad-type',
      })
      expect(validateLocalImagePath(outsideImg, opts)).toEqual({
        ok: false,
        reason: 'forbidden',
      })
      expect(validateLocalImagePath('~/.ssh/id_rsa', opts)).toEqual({
        ok: false,
        reason: 'forbidden',
      })
      expect(validateLocalImagePath(escapeLink, opts)).toEqual({
        ok: false,
        reason: 'forbidden',
      })
      expect(validateLocalImagePath(bigImg, opts)).toEqual({
        ok: false,
        reason: 'too-large',
      })
    } finally {
      rmSync(base, { recursive: true, force: true })
    }
  })
})
