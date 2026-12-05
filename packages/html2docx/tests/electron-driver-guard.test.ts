import { mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { describe, expect, it, vi } from 'vitest'

vi.mock('electron', () => ({ BrowserWindow: class {} }))

import { isAllowedDriverRequest } from '../src/drivers/electron'

describe('ElectronBrowserDriver network & file guard', () => {
  it('blocks loopback, private networks, metadata endpoints, and out-of-dir file:// URLs', () => {
    const workDir = mkdtempSync(join(tmpdir(), 'h2d-work-'))
    const outsideDir = mkdtempSync(join(tmpdir(), 'h2d-out-'))
    const okFile = join(workDir, 'export.html')
    const outsideFile = join(outsideDir, 'secret.txt')
    const escapeLink = join(workDir, 'escape.txt')
    writeFileSync(okFile, '<p>ok</p>')
    writeFileSync(outsideFile, 'secret')
    symlinkSync(outsideFile, escapeLink)

    try {
      const policy = { allowedDir: workDir, blockRemoteNetwork: false }
      expect(isAllowedDriverRequest(pathToFileURL(okFile).href, policy)).toBe(true)
      expect(isAllowedDriverRequest('about:blank', policy)).toBe(true)
      expect(isAllowedDriverRequest('html-asset://local/a.png', policy)).toBe(true)
      expect(isAllowedDriverRequest('https://cdn.example.com/font.woff2', policy)).toBe(true)

      expect(isAllowedDriverRequest('http://127.0.0.1:3093/mcp', policy)).toBe(false)
      expect(isAllowedDriverRequest('http://localhost:8080/', policy)).toBe(false)
      expect(isAllowedDriverRequest('http://169.254.169.254/latest/meta-data', policy)).toBe(false)
      expect(isAllowedDriverRequest('http://[::1]:5173/', policy)).toBe(false)
      expect(isAllowedDriverRequest('file:///etc/passwd', policy)).toBe(false)
      expect(isAllowedDriverRequest(pathToFileURL(outsideFile).href, policy)).toBe(false)
      expect(isAllowedDriverRequest(pathToFileURL(escapeLink).href, policy)).toBe(false)

      const strictPolicy = { allowedDir: workDir, blockRemoteNetwork: true }
      expect(isAllowedDriverRequest('https://cdn.example.com/font.woff2', strictPolicy)).toBe(false)
    } finally {
      rmSync(workDir, { recursive: true, force: true })
      rmSync(outsideDir, { recursive: true, force: true })
    }
  })
})
