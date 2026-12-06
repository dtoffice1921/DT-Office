import { mkdtemp, rm } from 'node:fs/promises'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import { loadOrCreateMcpToken } from '../../src/main/mcp/mcp-auth'
import { McpServerService, type McpToolDefinition } from '../../src/main/mcp/mcp-server'

export async function freePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const server = createServer()
    server.on('error', reject)
    server.listen(0, '127.0.0.1', () => {
      const address = server.address()
      const port = typeof address === 'object' && address ? address.port : 0
      server.close(() => resolve(port))
    })
  })
}

export function authHeaders(token: string): Record<string, string> {
  return { Authorization: `Bearer ${token}` }
}

export function authRequestInit(token: string): RequestInit {
  return { headers: authHeaders(token) }
}

export interface StartedMcpHarness {
  port: number
  token: string
  service: McpServerService
  client: Client
  close: () => Promise<void>
}

export async function connectAuthenticatedClient(
  port: number,
  token: string,
  clientInfo: { name: string; version?: string },
): Promise<Client> {
  const client = new Client({ name: clientInfo.name, version: clientInfo.version ?? '0.0.0' })
  await client.connect(
    new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`), {
      requestInit: authRequestInit(token),
    }),
  )
  return client
}

/**
 * Start a real McpServerService protected by Bearer auth and connect an SDK
 * Client over Streamable HTTP with `Authorization: Bearer <token>`. When
 * `tokenFileDir` is provided, the service uses the same `0600` `mcp-token`
 * file (`loadOrCreateMcpToken`) as production app startup.
 */
export async function startAuthenticatedMcpServer(options: {
  name: string
  version?: string
  tools?: McpToolDefinition[]
  toolsFactory?: () => McpToolDefinition[]
  tokenFileDir?: string
}): Promise<StartedMcpHarness> {
  const port = await freePort()
  const fileToken = options.tokenFileDir
    ? loadOrCreateMcpToken(join(options.tokenFileDir, 'mcp-token'))
    : undefined
  const service = new McpServerService({
    port,
    ...(options.tools ? { tools: options.tools } : {}),
    ...(options.toolsFactory ? { toolsFactory: options.toolsFactory } : {}),
    ...(fileToken ? { authToken: fileToken } : {}),
  })
  await service.start()
  const token = options.tokenFileDir
    ? loadOrCreateMcpToken(join(options.tokenFileDir, 'mcp-token'))
    : service.getAuthToken()

  let client: Client | undefined
  try {
    client = await connectAuthenticatedClient(port, token, {
      name: options.name,
      version: options.version,
    })
  } catch (error) {
    await client?.close().catch(() => {})
    await service.stop().catch(() => {})
    throw error
  }

  return {
    port,
    token,
    service,
    client,
    close: async () => {
      await client?.close()
      await service.stop()
    },
  }
}

export async function makeMcpTempDir(prefix: string): Promise<string> {
  return mkdtemp(join(tmpdir(), prefix))
}

export async function removeTempDir(dir: string | undefined): Promise<void> {
  if (dir) await rm(dir, { recursive: true, force: true })
}
