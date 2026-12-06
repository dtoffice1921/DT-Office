import { EventEmitter } from 'node:events'
import { chmodSync, mkdtempSync, readFileSync, rmSync, statSync } from 'node:fs'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { tmpdir } from 'node:os'
import { delimiter, join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { runCli } from '@dtoffice/cli'
import { loadOrCreateMcpToken, verifyBearerToken } from '../../src/main/mcp/mcp-auth'
import { McpServerService } from '../../src/main/mcp/mcp-server'
import { createCliRunner } from '../../src/main/mcp/cli-runner'

const dirs: string[] = []
function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'mcp-auth-test-'))
  dirs.push(dir)
  return dir
}

afterEach(() => {
  while (dirs.length > 0) {
    const dir = dirs.pop()!
    rmSync(dir, { recursive: true, force: true })
  }
})

function mockReqRes(opts: {
  method: string
  url: string
  port?: number
  headers?: Record<string, string>
  body?: unknown
}): {
  req: IncomingMessage
  res: ServerResponse
  status: () => number
  headers: () => Record<string, string>
  bodyText: () => string
} {
  const port = opts.port ?? 3093
  const reqEmitter = new EventEmitter() as IncomingMessage
  reqEmitter.method = opts.method
  reqEmitter.url = opts.url
  reqEmitter.headers = { host: `127.0.0.1:${port}`, ...opts.headers }

  const respHeaders: Record<string, string> = {}
  const chunks: string[] = []
  const resEmitter = new EventEmitter() as ServerResponse
  resEmitter.statusCode = 200
  resEmitter.headersSent = false
  resEmitter.setHeader = ((k: string, v: string | number | readonly string[]) => {
    respHeaders[k.toLowerCase()] = Array.isArray(v) ? v.join(', ') : String(v)
    return resEmitter
  }) as ServerResponse['setHeader']
  resEmitter.getHeader = ((k: string) =>
    respHeaders[k.toLowerCase()]) as ServerResponse['getHeader']
  resEmitter.writeHead = ((code: number) => {
    resEmitter.statusCode = code
    ;(resEmitter as { headersSent: boolean }).headersSent = true
    return resEmitter
  }) as ServerResponse['writeHead']
  resEmitter.end = ((chunk?: string | Buffer) => {
    if (chunk !== undefined) chunks.push(chunk.toString())
    ;(resEmitter as { headersSent: boolean }).headersSent = true
    ;(resEmitter as { writableEnded: boolean }).writableEnded = true
    return resEmitter
  }) as ServerResponse['end']

  if (opts.body !== undefined) {
    queueMicrotask(() => {
      reqEmitter.emit('data', Buffer.from(JSON.stringify(opts.body)))
      reqEmitter.emit('end')
    })
  } else {
    queueMicrotask(() => reqEmitter.emit('end'))
  }

  return {
    req: reqEmitter,
    res: resEmitter,
    status: () => resEmitter.statusCode,
    headers: () => respHeaders,
    bodyText: () => chunks.join(''),
  }
}

describe('MCP Bearer token auth', () => {
  it('generates and persists a 0600 hex token file across reloads', () => {
    const dir = makeTempDir()
    const tokenPath = join(dir, 'mcp-token')
    const first = loadOrCreateMcpToken(tokenPath)
    expect(first).toMatch(/^[a-f0-9]{64}$/)
    if (process.platform !== 'win32') {
      expect(statSync(tokenPath).mode & 0o777).toBe(0o600)
      chmodSync(tokenPath, 0o644)
    }
    const second = loadOrCreateMcpToken(tokenPath)
    expect(second).toBe(first)
    expect(readFileSync(tokenPath, 'utf8').trim()).toBe(first)
    if (process.platform !== 'win32') {
      expect(statSync(tokenPath).mode & 0o777).toBe(0o600)
    }
  })

  it('verifies Bearer tokens using constant-time comparison', () => {
    const token = 'a'.repeat(64)
    expect(verifyBearerToken(`Bearer ${token}`, token)).toBe(true)
    expect(verifyBearerToken(`bearer ${token}`, token)).toBe(true)
    expect(verifyBearerToken(undefined, token)).toBe(false)
    expect(verifyBearerToken(`Basic ${token}`, token)).toBe(false)
    expect(verifyBearerToken(`Bearer ${'b'.repeat(64)}`, token)).toBe(false)
    expect(verifyBearerToken(`Bearer ${token.slice(0, 32)}`, token)).toBe(false)
  })

  it('rejects missing or wrong Bearer token with 401 on /mcp, /sse, /messages', async () => {
    const service = new McpServerService({
      port: 3093,
      authToken: 'secret-token-1234567890abcdef1234567890abcdef',
      tools: [
        {
          name: 'ping',
          description: 'ping',
          inputSchema: { text: z.string() },
          handler: () => ({ ok: true }),
        },
      ],
    })

    for (const [method, url] of [
      ['POST', '/mcp'],
      ['GET', '/mcp'],
      ['GET', '/sse'],
      ['POST', '/messages?sessionId=abc'],
    ] as const) {
      const missing = mockReqRes({ method, url })
      await service.handleHttpRequest(missing.req, missing.res)
      expect(missing.status()).toBe(401)
      expect(missing.headers()['www-authenticate']).toBe('Bearer')

      const wrong = mockReqRes({
        method,
        url,
        headers: { authorization: 'Bearer wrong-token' },
      })
      await service.handleHttpRequest(wrong.req, wrong.res)
      expect(wrong.status()).toBe(401)
    }

    // /health stays accessible without exposing the token
    const health = mockReqRes({ method: 'GET', url: '/health' })
    await service.handleHttpRequest(health.req, health.res)
    expect(health.status()).toBe(200)
    expect(health.bodyText()).not.toContain('secret-token')

    // Valid token passes auth check into endpoint validation (/messages returns 400 Unknown session, not 401)
    const authedMessages = mockReqRes({
      method: 'POST',
      url: '/messages?sessionId=nonexistent',
      headers: { authorization: `Bearer ${service.getAuthToken()}` },
    })
    await service.handleHttpRequest(authedMessages.req, authedMessages.res)
    expect(authedMessages.status()).toBe(400)

    // Valid token passes auth check into /mcp validation (uninitialized non-init returns 400, not 401)
    const authedMcp = mockReqRes({
      method: 'POST',
      url: '/mcp',
      headers: { authorization: `Bearer ${service.getAuthToken()}` },
      body: { jsonrpc: '2.0', id: 1, method: 'tools/list', params: {} },
    })
    await service.handleHttpRequest(authedMcp.req, authedMcp.res)
    expect(authedMcp.status()).toBe(400)
  })
})

describe('DTOFFICE_ALLOWED_ROOTS enforcement for CLI runner', () => {
  it('passes dynamic DTOFFICE_ALLOWED_ROOTS and extraAllowedRoots to the spawned CLI', async () => {
    const dir = makeTempDir()
    const allowedRoot = join(dir, 'allowed')
    const stagedRoot = join(dir, 'staged')
    const child = join(dir, 'echo-env.cjs')
    const { writeFileSync, mkdirSync } = await import('node:fs')
    mkdirSync(allowedRoot, { recursive: true })
    mkdirSync(stagedRoot, { recursive: true })
    writeFileSync(
      child,
      `console.log(JSON.stringify({ status: 'ok', command: 'env', summary: process.env.DTOFFICE_ALLOWED_ROOTS || '' }))`,
    )
    const runner = createCliRunner({
      executable: process.execPath,
      entry: child,
      env: () => ({ DTOFFICE_ALLOWED_ROOTS: allowedRoot }),
    })
    const outcome = await runner.run([], { extraAllowedRoots: [stagedRoot] })
    expect(outcome.ok).toBe(true)
    expect(outcome.json?.status).toBe('ok')
    if (outcome.json?.status === 'ok') {
      const roots = outcome.json.summary.split(delimiter)
      expect(roots).toEqual([allowedRoot, stagedRoot])
    }
  })

  it('refuses reads outside DTOFFICE_ALLOWED_ROOTS in the CLI', async () => {
    const dir = makeTempDir()
    const allowedRoot = join(dir, 'allowed')
    const outsideFile = join(dir, 'outside.docx')
    const { mkdirSync, writeFileSync } = await import('node:fs')
    mkdirSync(allowedRoot, { recursive: true })
    writeFileSync(outsideFile, 'not allowed')

    let stdout = ''
    const code = await runCli(['docs', 'read', outsideFile, '--json'], {
      env: { ...process.env, DTOFFICE_ALLOWED_ROOTS: allowedRoot },
      io: { stdout: (t) => (stdout += t), stderr: () => {} },
    })
    expect(code).not.toBe(0)
    expect(stdout).toContain('outside DTOFFICE_ALLOWED_ROOTS')
  })
})

describe('internal MCP clients Bearer token wiring', () => {
  it('McpServerSection config snippet includes Bearer authorization header', async () => {
    const { mcpConfigExample } = await import('../../src/renderer/src/McpServerSection')
    const parsed = JSON.parse(mcpConfigExample('3093', 'tok-123')) as {
      mcpServers: { 'genoffice-editor': { url: string; headers?: { Authorization?: string } } }
    }
    expect(parsed.mcpServers['genoffice-editor'].url).toBe('http://127.0.0.1:3093/mcp')
    expect(parsed.mcpServers['genoffice-editor'].headers?.Authorization).toBe('Bearer tok-123')
  })

  it('stdio bridge reads DTOFFICE_USER_DATA/mcp-token and attaches Authorization header', () => {
    const bridgeSource = readFileSync(
      join(import.meta.dirname, '../../../../scripts/mcp-stdio-bridge.js'),
      'utf8',
    )
    expect(bridgeSource).toContain('DTOFFICE_USER_DATA')
    expect(bridgeSource).toContain("'mcp-token'")
    expect(bridgeSource).toContain('Authorization: `Bearer ${token}`')
    expect(bridgeSource).toContain('http.get(url.href, { headers: authHeaders() }')
  })

  it('all E2E MCP specs authenticate with readMcpToken + Authorization: Bearer', async () => {
    const { readdirSync } = await import('node:fs')
    const e2eDir = join(import.meta.dirname, '../../../../e2e')
    const helpers = readFileSync(join(e2eDir, 'helpers.ts'), 'utf8')
    expect(helpers).toContain("join(userDataDir, 'mcp-token')")
    expect(helpers).toContain('Authorization: `Bearer ${token}`')

    const mcpSpecs = readdirSync(e2eDir).filter(
      (f) => f.startsWith('mcp-') && f.endsWith('.spec.ts'),
    )
    expect(mcpSpecs.length).toBeGreaterThanOrEqual(7)
    for (const spec of mcpSpecs) {
      const content = readFileSync(join(e2eDir, spec), 'utf8')
      const usesSharedHelper =
        content.includes('connectMcpSession(') ||
        (content.includes('postMcpRaw(') && content.includes('readMcpToken('))
      expect(usesSharedHelper, `${spec} must use authenticated MCP helper`).toBe(true)
    }
  })
})
