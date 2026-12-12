import { existsSync, readFileSync } from 'node:fs'
import { connect, type Socket } from 'node:net'
import { dirname, join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { ReadBuffer, serializeMessage } from '@modelcontextprotocol/sdk/shared/stdio.js'
import type { Transport } from '@modelcontextprotocol/sdk/shared/transport.js'
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  type CallToolResult,
  type JSONRPCMessage,
  type Tool,
} from '@modelcontextprotocol/sdk/types.js'

/**
 * DT Office Lite: the tools that edit the documents open in the app.
 *
 * The app's document engine serves the Electron build's live MCP tools
 * (create_session, apply_ops, open_documents...) on a local socket. The app's
 * own `genoffice` launcher names it in DTO_LIVE_SOCKET, and this stdio server
 * offers those tools next to its own: calls go through to the running app.
 * While the app is closed the tools stay listed (from the list it left beside
 * the socket), and a call says to open DT Office.
 */

export const LIVE_INSTRUCTIONS =
  'DT Office is open on this computer when its tools create_session, open_documents, apply_ops, insert_content and the like answer: they edit the documents in its windows, live, and the user sees each change. Prefer them when the user talks about a document they have open. A file open in DT Office is saved by those tools, not overwritten by the file tools.'

const NOT_RUNNING =
  'DT Office is not open on this computer, so its open documents cannot be reached. Ask the user to open DT Office, then call this tool again.'

const CONNECT_TIMEOUT_MS = 1500
const RECHECK_MS = 5000
/** a live edit may wait on a dialog the user keeps open */
const CALL_TIMEOUT_MS = 10 * 60_000

/** MCP over a stream socket: newline-delimited JSON, as on stdio. */
class SocketTransport implements Transport {
  onclose?: () => void
  onerror?: (error: Error) => void
  onmessage?: (message: JSONRPCMessage) => void
  private readonly buffer = new ReadBuffer()

  constructor(private readonly socket: Socket) {}

  async start(): Promise<void> {
    this.socket.on('data', (chunk: Buffer) => {
      this.buffer.append(chunk)
      for (;;) {
        let message: JSONRPCMessage | null
        try {
          message = this.buffer.readMessage()
        } catch (error) {
          this.onerror?.(error as Error)
          continue
        }
        if (!message) break
        this.onmessage?.(message)
      }
    })
    this.socket.on('error', (error) => this.onerror?.(error))
    this.socket.on('close', () => this.onclose?.())
  }

  async send(message: JSONRPCMessage): Promise<void> {
    await new Promise<void>((resolve, reject) => {
      this.socket.write(serializeMessage(message), (error) => (error ? reject(error) : resolve()))
    })
  }

  async close(): Promise<void> {
    this.socket.destroy()
  }
}

function openSocket(path: string): Promise<Socket | null> {
  return new Promise((resolve) => {
    const socket = connect(path)
    const timer = setTimeout(() => {
      socket.destroy()
      resolve(null)
    }, CONNECT_TIMEOUT_MS)
    socket.once('connect', () => {
      clearTimeout(timer)
      // the app's line never keeps the launcher alive on its own
      socket.unref()
      resolve(socket)
    })
    socket.once('error', () => {
      clearTimeout(timer)
      resolve(null)
    })
  })
}

function readCache(path: string): Tool[] {
  try {
    const cached = JSON.parse(readFileSync(path, 'utf8')) as { tools?: Tool[] }
    return Array.isArray(cached.tools) ? cached.tools : []
  } catch {
    return []
  }
}

type RawHandler = (request: unknown, extra: unknown) => Promise<unknown>

/** Offer the running app's tools through `server` (call after every own tool is registered). */
export function attachLiveTools(server: McpServer, socketPath: string, version: string): void {
  const handlers = (server.server as unknown as { _requestHandlers: Map<string, RawHandler> })
    ._requestHandlers
  const ownList = handlers.get('tools/list')
  const ownCall = handlers.get('tools/call')
  if (!ownList || !ownCall) return
  const own = new Set(
    Object.keys((server as unknown as { _registeredTools?: object })._registeredTools ?? {}),
  )
  const cachePath = join(dirname(socketPath), 'live-mcp-tools.json')
  let live: Tool[] = readCache(cachePath).filter((tool) => !own.has(tool.name))
  let client: Client | null = null
  let connecting: Promise<Client | null> | null = null

  const names = (tools: Tool[]) =>
    tools
      .map((tool) => tool.name)
      .sort()
      .join(',')

  const setLive = (tools: Tool[]) => {
    const next = tools.filter((tool) => !own.has(tool.name))
    const changed = names(next) !== names(live)
    live = next
    if (changed && server.isConnected()) server.sendToolListChanged()
  }

  const reach = (): Promise<Client | null> => {
    if (client) return Promise.resolve(client)
    if (connecting) return connecting
    connecting = (async () => {
      if (!existsSync(socketPath)) return null
      const socket = await openSocket(socketPath)
      if (!socket) return null
      const next = new Client({ name: 'dt-office-launcher', version })
      const transport = new SocketTransport(socket)
      try {
        await next.connect(transport)
        const { tools } = await next.listTools()
        transport.onclose = () => {
          if (client === next) client = null
        }
        client = next
        setLive(tools)
        return next
      } catch {
        socket.destroy()
        return null
      }
    })().finally(() => {
      connecting = null
    })
    return connecting
  }

  server.server.setRequestHandler(ListToolsRequestSchema, async (request, extra) => {
    const base = (await ownList(request, extra)) as { tools: Tool[] }
    await reach()
    return { ...base, tools: [...base.tools, ...live] }
  })

  server.server.setRequestHandler(CallToolRequestSchema, async (request, extra) => {
    const name = request.params.name
    if (own.has(name) || !live.some((tool) => tool.name === name)) {
      return (await ownCall(request, extra)) as CallToolResult
    }
    const app = await reach()
    if (!app) return { isError: true, content: [{ type: 'text', text: NOT_RUNNING }] }
    try {
      return (await app.callTool(
        { name, arguments: request.params.arguments ?? {} },
        undefined,
        { timeout: CALL_TIMEOUT_MS, signal: extra.signal },
      )) as CallToolResult
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      return { isError: true, content: [{ type: 'text', text: `DT Office: ${message}` }] }
    }
  })

  // the app may open (or update) after the client listed the tools
  const timer = setInterval(() => void reach(), RECHECK_MS)
  timer.unref()
  const previous = server.server.onclose
  server.server.onclose = () => {
    clearInterval(timer)
    void client?.close().catch(() => {})
    previous?.()
  }
}
