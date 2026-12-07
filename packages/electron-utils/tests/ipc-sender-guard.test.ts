import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { pathToFileURL } from 'node:url'
import { describe, expect, it } from 'vitest'
import {
  assertTrustedIpcSender,
  isSafeAttachmentPath,
  isTrustedIpcSender,
  resolveMediaCorsHeaders,
} from '../src/index'

describe('ipc-sender-guard', () => {
  const rendererRoot = join(tmpdir(), 'dtoffice-renderer')
  const indexHtmlUrl = pathToFileURL(join(rendererRoot, 'index.html')).href

  it('trusts top-level app scheme and packaged file:// inside allowedFileRoots', () => {
    const mainFrame = { frameTreeNodeId: 1, url: 'genoffice-app://docs/index.html' }
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 10, getURL: () => mainFrame.url, mainFrame },
          senderFrame: mainFrame,
        },
        { isDev: false },
      ),
    ).toBe(true)

    const shellFrame = { frameTreeNodeId: 2, url: indexHtmlUrl }
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 1, getURL: () => shellFrame.url, mainFrame: shellFrame },
          senderFrame: shellFrame,
        },
        { isDev: false, allowedFileRoots: [rendererRoot], requiredWebContentsId: 1 },
      ),
    ).toBe(true)
  })

  it('rejects nested frames, wrong webContentsId, arbitrary file://, and dev origins in prod', () => {
    const mainFrame = { frameTreeNodeId: 1, url: 'genoffice-app://docs/index.html' }
    const childFrame = { frameTreeNodeId: 99, url: 'html-preview://frame/1' }
    expect(() =>
      assertTrustedIpcSender(
        {
          sender: { id: 10, getURL: () => mainFrame.url, mainFrame },
          senderFrame: childFrame,
        },
        { isDev: false },
      ),
    ).toThrow('Untrusted IPC sender')

    const shellFrame = { frameTreeNodeId: 2, url: indexHtmlUrl }
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 2, getURL: () => shellFrame.url, mainFrame: shellFrame },
          senderFrame: shellFrame,
        },
        { isDev: false, allowedFileRoots: [rendererRoot], requiredWebContentsId: 1 },
      ),
    ).toBe(false)

    const outsideFileFrame = {
      frameTreeNodeId: 3,
      url: pathToFileURL(join(tmpdir(), 'outside.html')).href,
    }
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 1, getURL: () => outsideFileFrame.url, mainFrame: outsideFileFrame },
          senderFrame: outsideFileFrame,
        },
        { isDev: false, allowedFileRoots: [rendererRoot] },
      ),
    ).toBe(false)

    const devFrame = { frameTreeNodeId: 4, url: 'http://localhost:5173/' }
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 4, getURL: () => devFrame.url, mainFrame: devFrame },
          senderFrame: devFrame,
        },
        { isDev: false },
      ),
    ).toBe(false)
    expect(
      isTrustedIpcSender(
        {
          sender: { id: 4, getURL: () => devFrame.url, mainFrame: devFrame },
          senderFrame: devFrame,
        },
        { isDev: true },
      ),
    ).toBe(true)
  })

  it('narrows media CORS headers by Origin and mode', () => {
    expect(resolveMediaCorsHeaders(undefined, 'docs', false)).toEqual({ ok: true, headers: {} })
    expect(resolveMediaCorsHeaders('genoffice-app://docs', 'docs', false)).toEqual({
      ok: true,
      headers: { 'Access-Control-Allow-Origin': 'genoffice-app://docs', Vary: 'Origin' },
    })
    expect(resolveMediaCorsHeaders('genoffice-app://slides', 'docs', false)).toEqual({ ok: false })
    expect(resolveMediaCorsHeaders('http://localhost:5173', 'docs', false)).toEqual({ ok: false })
    expect(resolveMediaCorsHeaders('http://localhost:5173', 'docs', true)).toEqual({
      ok: true,
      headers: { 'Access-Control-Allow-Origin': 'http://localhost:5173', Vary: 'Origin' },
    })
    expect(resolveMediaCorsHeaders('https://evil.example', 'slides', true)).toEqual({ ok: false })
  })

  it('blocks secret and config filenames in isSafeAttachmentPath', () => {
    for (const fileName of [
      'markdown-settings.json',
      'app-settings.json',
      'mcp-token',
      'genoffice-auth.json',
      'ai-settings.json',
      '.env',
      '.env.local',
    ]) {
      expect(isSafeAttachmentPath(join(tmpdir(), 'work', fileName))).toBe(false)
    }
    expect(isSafeAttachmentPath(join(tmpdir(), 'work', 'report.pdf'))).toBe(true)
  })
})
