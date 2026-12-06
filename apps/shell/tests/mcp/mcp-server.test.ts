import { afterEach, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { request as httpRequest } from 'node:http'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import { SSEClientTransport } from '@modelcontextprotocol/sdk/client/sse.js'
import { McpServerService, type McpToolDefinition } from '../../src/main/mcp/mcp-server'
import { authRequestInit, freePort } from './helpers'

/**
 * M2: transport-level behaviour of the local MCP server.
 *
 * Uses the SDK's own client against the service in-process, so the assertions
 * cover the real handshake rather than a mock.
 */

const TOOLS: McpToolDefinition[] = [
  {
    name: 'echo',
    description: 'echo the given text back',
    inputSchema: { text: z.string() },
    handler: (args) => ({ echoed: String(args.text) }),
  },
  {
    name: 'boom',
    description: 'always throws',
    handler: () => {
      throw new Error('tool exploded')
    },
  },
]

let service: McpServerService | undefined

afterEach(async () => {
  await service?.stop()
  service = undefined
})

async function startService(): Promise<{ port: number; token: string }> {
  const port = await freePort()
  service = new McpServerService({ port, tools: TOOLS })
  await service.start()
  return { port, token: service.getAuthToken() }
}

describe('MCP server core', () => {
  it('answers /health on loopback', async () => {
    const { port } = await startService()
    const res = await fetch(`http://127.0.0.1:${port}/health`)
    expect(res.status).toBe(200)
    const body = (await res.json()) as { status: string; server: string }
    expect(body.status).toBe('ok')
    expect(body.server).toBe('GenOffice')
  })

  it('completes initialize and lists the registered tools', async () => {
    const { port, token } = await startService()
    const client = new Client({ name: 'test-client', version: '0.0.0' })
    const transport = new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
      requestInit: authRequestInit(token),
    })
    await client.connect(transport)

    const { tools } = await client.listTools()
    expect(tools.map((t) => t.name).sort()).toEqual(['boom', 'echo'])

    await client.close()
  })

  it('runs a tool and returns its JSON result', async () => {
    const { port, token } = await startService()
    const client = new Client({ name: 'test-client', version: '0.0.0' })
    await client.connect(
      new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
        requestInit: authRequestInit(token),
      }),
    )

    const result = await client.callTool({ name: 'echo', arguments: { text: 'hi' } })
    const content = result.content as Array<{ type: string; text?: string }>
    expect(content[0].type).toBe('text')
    expect(content[0].text).toContain('hi')

    await client.close()
  })

  it('reports a throwing tool as isError without killing the session', async () => {
    const { port, token } = await startService()
    const client = new Client({ name: 'test-client', version: '0.0.0' })
    await client.connect(
      new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
        requestInit: authRequestInit(token),
      }),
    )

    const result = await client.callTool({ name: 'boom', arguments: {} })
    expect(result.isError).toBe(true)
    const content = result.content as Array<{ type: string; text?: string }>
    expect(content[0].text).toContain('tool exploded')

    // the session still works
    const ok = await client.callTool({ name: 'echo', arguments: { text: 'still alive' } })
    expect(ok.isError).toBeFalsy()

    await client.close()
  })

  it('rejects a foreign Host header', async () => {
    const { port } = await startService()
    // fetch/undici refuses to override Host, so go through node:http directly
    const status = await new Promise<number>((resolve, reject) => {
      const req = httpRequest(
        {
          host: '127.0.0.1',
          port,
          path: '/health',
          method: 'GET',
          headers: { host: `evil.example.com:${port}` },
        },
        (res) => {
          res.resume()
          res.on('end', () => resolve(res.statusCode ?? 0))
        },
      )
      req.on('error', reject)
      req.end()
    })
    expect(status).toBe(403)
  })

  it('rejects a foreign Origin header', async () => {
    const { port } = await startService()
    const res = await fetch(`http://127.0.0.1:${port}/health`, {
      headers: { origin: 'http://evil.example.com' },
    })
    expect(res.status).toBe(403)
  })

  it('serves the legacy SSE transport (GET /sse + POST /messages)', async () => {
    const { port, token } = await startService()
    const client = new Client({ name: 'sse-test', version: '0.0.0' })
    const transport = new SSEClientTransport(new URL(`http://127.0.0.1:${port}/sse`), {
      requestInit: authRequestInit(token),
      fetch: (input, init) => {
        const headers = new Headers(init?.headers)
        headers.set('Authorization', `Bearer ${token}`)
        return fetch(input, { ...init, headers })
      },
    })
    await client.connect(transport)

    const { tools } = await client.listTools()
    expect(tools.map((t) => t.name).sort()).toEqual(['boom', 'echo'])

    const result = await client.callTool({ name: 'echo', arguments: { text: 'over sse' } })
    const content = result.content as Array<{ type: string; text?: string }>
    expect(content[0].text).toContain('over sse')

    await client.close()
  })

  it('bind failure on an occupied port surfaces as EADDRINUSE after retries', async () => {
    const port = await freePort()
    service = new McpServerService({ port, tools: TOOLS })
    await service.start()

    const second = new McpServerService({
      port,
      tools: TOOLS,
      maxListenAttempts: 3,
      listenRetryDelayMs: 10,
    })
    await expect(second.start()).rejects.toMatchObject({ code: 'EADDRINUSE' })
  })

  it('toolsFactory runs once per client session, giving each its own tool state', async () => {
    const port = await freePort()
    let builds = 0
    // a stateful tool: each build gets a fresh counter closure
    service = new McpServerService({
      port,
      toolsFactory: () => {
        builds++
        let count = 0
        return [
          {
            name: 'count',
            description: 'increments a session-local counter',
            handler: () => ({ count: ++count }),
          },
        ]
      },
    })
    await service.start()

    const token = service.getAuthToken()
    const connect = async (): Promise<Client> => {
      const c = new Client({ name: 'factory-test', version: '0.0.0' })
      await c.connect(
        new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
          requestInit: authRequestInit(token),
        }),
      )
      return c
    }
    const text = (r: { content: unknown }): string =>
      (r.content as Array<{ text?: string }>).map((c) => c.text ?? '').join('')

    const a = await connect()
    const b = await connect()
    expect(builds).toBe(2) // one factory call per session

    // each client's counter is independent: two calls on A reach 2, B starts at 1
    await a.callTool({ name: 'count', arguments: {} })
    const aSecond = await a.callTool({ name: 'count', arguments: {} })
    expect(text(aSecond)).toContain('2')
    const bFirst = await b.callTool({ name: 'count', arguments: {} })
    expect(text(bFirst)).toContain('1')

    await a.close()
    await b.close()
  })

  it('rejects missing or invalid Bearer tokens over real HTTP while serving /health unauthenticated', async () => {
    const { port, token } = await startService()

    const health = await fetch(`http://127.0.0.1:${port}/health`)
    expect(health.status).toBe(200)
    const healthText = await health.text()
    expect(healthText).not.toContain(token)

    const missing = await fetch(`http://127.0.0.1:${port}/mcp`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize' }),
    })
    expect(missing.status).toBe(401)
    expect(missing.headers.get('www-authenticate')).toBe('Bearer')

    const wrong = await fetch(`http://127.0.0.1:${port}/mcp`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        Authorization: 'Bearer invalid-token',
      },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize' }),
    })
    expect(wrong.status).toBe(401)
  })
})
