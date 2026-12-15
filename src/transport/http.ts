import { randomBytes, randomUUID, timingSafeEqual } from 'node:crypto'
import { createReadStream, createWriteStream, rmSync, statSync } from 'node:fs'
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import type { Socket } from 'node:net'
import { tmpdir } from 'node:os'
import { delimiter, join } from 'node:path'
import { Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js'
import { createExecutionContext, disposeExecutionContext } from '../engine/dispatcher.js'
import { createNidoOfficeMcpServer } from '../server.js'
import { SERVER_NAME, SERVER_VERSION, type ExecutionContext, type ServerOptions } from '../types.js'
import { FileStore, MAX_TRANSFER_BYTES, mimeTypeForPath, sanitizeFilename } from './file-store.js'

export interface HttpServerOptions extends ServerOptions {
  port: number
  host?: string
  token?: string
}

export interface HttpServerHandle {
  url: string
  port: number
  close(): Promise<void>
}

interface ActiveSession {
  transport: StreamableHTTPServerTransport
  server: McpServer
  ctx: ExecutionContext
}

const MAX_JSON_BODY_BYTES = 16 * 1024 * 1024
const MAX_SESSIONS = 100
const LOOPBACK_HOSTS = new Set(['127.0.0.1', 'localhost', '::1', '[::1]'])

export async function startHttpServer(opts: HttpServerOptions): Promise<HttpServerHandle> {
  const host = opts.host?.trim() || '127.0.0.1'
  const baseEnv = opts.env ?? process.env
  const log = opts.log ?? ((msg: string) => console.error(msg))

  if (!LOOPBACK_HOSTS.has(host) && !opts.token && baseEnv.NIDOOFFICE_ALLOW_UNAUTHENTICATED_HTTP !== '1') {
    throw new Error(
      `Refusing to bind unauthenticated HTTP MCP server on non-loopback host "${host}". Provide --token <secret> or bind to 127.0.0.1.`,
    )
  }

  const fileStore = new FileStore(
    join(tmpdir(), `nidooffice-mcp-http-${process.pid}-${randomBytes(4).toString('hex')}`),
  )

  const existingRoots = (baseEnv.NIDOOFFICE_ALLOWED_ROOTS ?? baseEnv.GENOFFICE_ALLOWED_ROOTS)?.trim()
  const scopedRoots = existingRoots ? `${existingRoots}${delimiter}${fileStore.root}` : fileStore.root
  const scopedEnv: NodeJS.ProcessEnv = {
    ...baseEnv,
    NIDOOFFICE_ALLOWED_ROOTS: scopedRoots,
    GENOFFICE_ALLOWED_ROOTS: scopedRoots,
  }

  const sessions = new Map<string, ActiveSession>()
  const sockets = new Set<Socket>()

  const sendJson = (res: ServerResponse, status: number, body: unknown): void => {
    res.statusCode = status
    res.setHeader('content-type', 'application/json')
    res.end(JSON.stringify(body))
  }

  const sendRpcError = (res: ServerResponse, status: number, code: number, message: string): void => {
    sendJson(res, status, { jsonrpc: '2.0', error: { code, message }, id: null })
  }

  const isAuthorized = (req: IncomingMessage): boolean => {
    if (!opts.token) return true
    const auth = req.headers.authorization ?? ''
    const match = /^Bearer\s+(.+)$/i.exec(auth)
    const token = match?.[1]?.trim() ?? ''
    const a = Buffer.from(token)
    const b = Buffer.from(opts.token)
    return a.length === b.length && timingSafeEqual(a, b)
  }

  let boundPort = opts.port

  const resolveBaseUrl = (req: IncomingMessage): string => {
    const trustProxy = baseEnv.NIDOOFFICE_TRUST_PROXY_HEADERS === '1'
    const proto =
      (trustProxy ? firstHeader(req.headers['x-forwarded-proto'])?.split(',')[0]?.trim() : undefined) ||
      'http'
    const hostHdr =
      (trustProxy ? firstHeader(req.headers['x-forwarded-host'])?.split(',')[0]?.trim() : undefined) ||
      firstHeader(req.headers.host)
    return `${proto}://${hostHdr ?? `${host}:${boundPort}`}`
  }

  const openSession = async (req: IncomingMessage): Promise<ActiveSession> => {
    const id = randomUUID()
    const sessionDir = join(fileStore.root, 'sessions', id)
    const ctx = createExecutionContext({
      cwd: sessionDir,
      scratchDir: sessionDir,
      env: scopedEnv,
      log,
      mode: 'http',
      engine: opts.engine,
      cliPath: opts.cliPath,
      files: fileStore,
      baseUrl: resolveBaseUrl(req),
    })

    const server = createNidoOfficeMcpServer(ctx)
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: () => id })
    const session: ActiveSession = { transport, server, ctx }

    transport.onclose = () => {
      if (sessions.delete(id)) {
        disposeExecutionContext(ctx)
        log(`[http] session ${id} closed`)
      }
    }

    while (sessions.size >= MAX_SESSIONS) {
      const oldestId = sessions.keys().next().value
      if (!oldestId) break
      const evicted = sessions.get(oldestId)
      sessions.delete(oldestId)
      if (evicted) {
        void evicted.transport.close().catch(() => {})
        disposeExecutionContext(evicted.ctx)
        log(`[http] evicted oldest session ${oldestId}`)
      }
    }

    sessions.set(id, session)
    try {
      await server.connect(transport)
    } catch (err) {
      sessions.delete(id)
      disposeExecutionContext(ctx)
      throw err
    }
    return session
  }

  const handleMcpRequest = async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    const method = req.method ?? 'GET'
    const sessionId = firstHeader(req.headers['mcp-session-id'])
    const existing = sessionId ? sessions.get(sessionId) : undefined

    if (method === 'GET' || method === 'DELETE') {
      if (!existing) {
        sendRpcError(
          res,
          sessionId ? 404 : 400,
          sessionId ? -32001 : -32000,
          sessionId ? 'Session not found' : 'Mcp-Session-Id header is required',
        )
        return
      }
      await existing.transport.handleRequest(req, res)
      return
    }

    if (method !== 'POST') {
      res.statusCode = 405
      res.setHeader('allow', 'GET, POST, DELETE')
      res.end()
      return
    }

    let body: unknown
    try {
      body = await readJsonBody(req)
    } catch (err) {
      sendRpcError(res, 400, -32700, err instanceof Error ? err.message : 'Invalid JSON body')
      return
    }

    if (sessionId && !existing) {
      sendRpcError(res, 404, -32001, `Session not found: ${sessionId}`)
      return
    }
    if (!existing && !isInitializeRequest(body)) {
      sendRpcError(res, 400, -32000, 'Initialize the MCP session before sending tool calls')
      return
    }

    const session = existing ?? (await openSession(req))
    await session.transport.handleRequest(req, res, body)
  }

  const handleFileUpload = async (
    req: IncomingMessage,
    res: ServerResponse,
    rawName: string,
  ): Promise<void> => {
    const declared = Number(req.headers['content-length'] ?? 0)
    if (declared > MAX_TRANSFER_BYTES) {
      sendJson(res, 413, { error: `Upload exceeds ${MAX_TRANSFER_BYTES} byte limit` })
      return
    }
    const target = fileStore.allocateUploadPath(rawName)
    let bytes = 0
    const counter = new Transform({
      transform(chunk: Buffer, _enc, cb) {
        bytes += chunk.byteLength
        if (bytes > MAX_TRANSFER_BYTES) cb(new Error('Upload too large'))
        else cb(null, chunk)
      },
    })
    try {
      await pipeline(req, counter, createWriteStream(target))
    } catch (err) {
      rmSync(join(target, '..'), { recursive: true, force: true })
      sendJson(res, 413, { error: err instanceof Error ? err.message : String(err) })
      return
    }
    const stored = fileStore.expose(target)
    sendJson(res, 201, {
      id: stored.id,
      name: stored.name,
      size: bytes,
      url: fileStore.urlFor(stored, resolveBaseUrl(req)),
    })
  }

  const httpServer: Server = createServer((req, res) => {
    void (async () => {
      try {
        const parsedUrl = new URL(req.url ?? '/', `http://${firstHeader(req.headers.host) ?? 'localhost'}`)
        const pathname = parsedUrl.pathname

        if (pathname === '/health' && req.method === 'GET') {
          sendJson(res, 200, {
            status: 'ok',
            server: SERVER_NAME,
            version: SERVER_VERSION,
            sessions: sessions.size,
          })
          return
        }

        if (!isAuthorized(req)) {
          res.setHeader('www-authenticate', 'Bearer')
          sendJson(res, 401, { error: 'Unauthorized: Bearer token required' })
          return
        }

        if (pathname === '/mcp') {
          await handleMcpRequest(req, res)
          return
        }

        const putMatch = /^\/files\/([^/]+)$/.exec(pathname)
        if (putMatch && req.method === 'PUT') {
          await handleFileUpload(req, res, decodeURIComponent(putMatch[1]!))
          return
        }

        if (pathname === '/files' && req.method === 'POST') {
          const name = parsedUrl.searchParams.get('name') ?? 'upload.bin'
          await handleFileUpload(req, res, name)
          return
        }

        const getMatch = /^\/files\/([a-f0-9]{16})\/([^/]+)$/.exec(pathname)
        if (getMatch && req.method === 'GET') {
          const stored = fileStore.get(getMatch[1]!)
          if (!stored) {
            sendJson(res, 404, { error: 'File not found or expired' })
            return
          }
          const stat = statSync(stored.path)
          res.statusCode = 200
          res.setHeader('content-type', mimeTypeForPath(stored.path))
          res.setHeader('content-length', String(stat.size))
          res.setHeader('content-disposition', `attachment; filename="${sanitizeFilename(stored.name)}"`)
          await pipeline(createReadStream(stored.path), res)
          return
        }

        sendJson(res, 404, { error: 'Not found' })
      } catch (err) {
        log(`[http] request error: ${err instanceof Error ? err.stack ?? err.message : String(err)}`)
        if (!res.headersSent) {
          sendJson(res, 500, { error: 'Internal server error' })
        }
      }
    })()
  })

  httpServer.on('connection', (socket) => {
    sockets.add(socket)
    socket.on('close', () => sockets.delete(socket))
  })

  await new Promise<void>((resolve, reject) => {
    httpServer.once('error', reject)
    httpServer.listen(opts.port, host, () => {
      httpServer.off('error', reject)
      const addr = httpServer.address()
      if (addr && typeof addr === 'object') boundPort = addr.port
      resolve()
    })
  })

  const url = `http://${host}:${boundPort}/mcp`
  log(`[http] ${SERVER_NAME} v${SERVER_VERSION} listening on ${url}`)

  return {
    url,
    port: boundPort,
    async close() {
      for (const s of sessions.values()) {
        await s.transport.close().catch(() => {})
        disposeExecutionContext(s.ctx)
      }
      sessions.clear()
      for (const sock of sockets) sock.destroy()
      sockets.clear()
      await new Promise<void>((resolve) => httpServer.close(() => resolve()))
      fileStore.dispose()
    },
  }
}

function firstHeader(value: string | string[] | undefined): string | undefined {
  return Array.isArray(value) ? value[0] : value
}

async function readJsonBody(req: IncomingMessage): Promise<unknown> {
  const chunks: Buffer[] = []
  let total = 0
  for await (const chunk of req) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as string)
    total += buf.byteLength
    if (total > MAX_JSON_BODY_BYTES) throw new Error('JSON body exceeds maximum size')
    chunks.push(buf)
  }
  const raw = Buffer.concat(chunks).toString('utf8').trim()
  if (!raw) throw new Error('Empty JSON request body')
  return JSON.parse(raw)
}

function isInitializeRequest(body: unknown): boolean {
  if (Array.isArray(body)) {
    return body.some((item) => isInitializeRequest(item))
  }
  return Boolean(
    body && typeof body === 'object' && (body as { method?: unknown }).method === 'initialize',
  )
}
