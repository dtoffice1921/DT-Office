import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { createServer, type Server } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { createContext, disposeContext, type McpContext } from '../src/mcp/run'
import { createMcpServer, SERVER_NAME } from '../src/mcp/server'

/** A stand-in for DT Office Lite's document engine: two live tools on a socket. */
function startApp(socketPath: string): Promise<Server> {
  const server = createServer((socket) => {
    const mcp = new McpServer({ name: 'DT Office', version: 'test' })
    mcp.registerTool(
      'open_documents',
      { description: 'documents open in the app', inputSchema: { action: z.string() } },
      async (args) => ({ content: [{ type: 'text', text: `listed ${args.action}` }] }),
    )
    // same name as a CLI tool: the CLI's own stays
    mcp.registerTool('docs_read', { description: 'shadowed' }, async () => ({
      content: [{ type: 'text', text: 'from the app' }],
    }))
    void mcp.connect(new StdioServerTransport(socket, socket))
    socket.on('close', () => void mcp.close())
  })
  return new Promise((resolve) => server.listen(socketPath, () => resolve(server)))
}

async function connectClient(ctx: McpContext, liveSocket: string) {
  const server = await createMcpServer(ctx, { compactSchemas: true, liveSocket })
  const [a, b] = InMemoryTransport.createLinkedPair()
  const client = new Client({ name: 'test', version: '1' })
  await server.connect(a)
  await client.connect(b)
  return { client, server }
}

describe('DT Office Lite live tools', () => {
  let dir: string
  let ctx: McpContext
  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'dto-live-'))
    ctx = createContext({ cwd: dir, env: {}, log: () => {} })
  })
  afterEach(() => {
    disposeContext(ctx)
    rmSync(dir, { recursive: true, force: true })
  })

  it('lists and forwards the running app tools, keeping its own on a name clash', async () => {
    const socketPath = join(dir, 'live-mcp.sock')
    const app = await startApp(socketPath)
    try {
      const { client, server } = await connectClient(ctx, socketPath)
      expect(client.getServerVersion()?.name).toBe(SERVER_NAME)
      const { tools } = await client.listTools()
      const names = tools.map((t) => t.name)
      expect(names).toContain('open_documents')
      expect(names.filter((n) => n === 'docs_read')).toHaveLength(1)
      expect(tools.find((t) => t.name === 'docs_read')?.description).not.toBe('shadowed')
      const result = await client.callTool({
        name: 'open_documents',
        arguments: { action: 'list' },
      })
      expect(result.content).toEqual([{ type: 'text', text: 'listed list' }])
      await client.close()
      await server.close()
    } finally {
      app.close()
    }
  })

  it('keeps the tools listed while the app is closed, and says to open it', async () => {
    const socketPath = join(dir, 'live-mcp.sock')
    writeFileSync(
      join(dir, 'live-mcp-tools.json'),
      JSON.stringify({
        tools: [{ name: 'open_documents', inputSchema: { type: 'object', properties: {} } }],
      }),
    )
    const { client, server } = await connectClient(ctx, socketPath)
    const { tools } = await client.listTools()
    expect(tools.map((t) => t.name)).toContain('open_documents')
    const result = await client.callTool({ name: 'open_documents', arguments: {} })
    expect(result.isError).toBe(true)
    expect(JSON.stringify(result.content)).toContain('not open')
    await client.close()
    await server.close()
  })

  it('adds nothing without the socket', async () => {
    const server = await createMcpServer(ctx, { compactSchemas: true })
    const [a, b] = InMemoryTransport.createLinkedPair()
    const client = new Client({ name: 'test', version: '1' })
    await server.connect(a)
    await client.connect(b)
    const { tools } = await client.listTools()
    expect(tools.map((t) => t.name)).not.toContain('open_documents')
    await client.close()
    await server.close()
  })
})
