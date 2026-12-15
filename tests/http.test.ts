import { afterEach, describe, expect, it } from 'vitest'
import { startHttpServer, type HttpServerHandle } from '../src/index.js'

describe('Streamable HTTP transport & file store', () => {
  let handle: HttpServerHandle | undefined

  afterEach(async () => {
    if (handle) {
      await handle.close()
      handle = undefined
    }
  })

  it('refuses unauthenticated non-loopback binds', async () => {
    await expect(
      startHttpServer({ port: 0, host: '0.0.0.0', engine: 'standalone', log: () => {} }),
    ).rejects.toThrow(/non-loopback/i)
  })

  it('enforces Bearer auth, supports file upload/download, and runs MCP tools over HTTP', async () => {
    const token = 'test-secret-token'
    handle = await startHttpServer({
      port: 0,
      host: '127.0.0.1',
      token,
      engine: 'standalone',
      log: () => {},
    })
    const baseUrl = `http://127.0.0.1:${handle.port}`

    // /health is open
    const health = await fetch(`${baseUrl}/health`)
    expect(health.status).toBe(200)
    const healthJson = (await health.json()) as { status: string; server: string }
    expect(healthJson.status).toBe('ok')
    expect(healthJson.server).toBe('nidooffice-mcp')

    // Unauthenticated /mcp is rejected
    const unauth = await fetch(`${baseUrl}/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: {} }),
    })
    expect(unauth.status).toBe(401)

    // Upload CSV file via PUT /files
    const authHeaders = { authorization: `Bearer ${token}` }
    const uploadRes = await fetch(`${baseUrl}/files/sales.csv`, {
      method: 'PUT',
      headers: authHeaders,
      body: 'Item,Price\nNotebook,12\nPen,3\n',
    })
    expect(uploadRes.status).toBe(201)
    const uploaded = (await uploadRes.json()) as { url: string; name: string }
    expect(uploaded.name).toBe('sales.csv')

    // Initialize MCP session over Streamable HTTP
    const initRes = await fetch(`${baseUrl}/mcp`, {
      method: 'POST',
      headers: {
        ...authHeaders,
        'content-type': 'application/json',
        accept: 'application/json, text/event-stream',
      },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'initialize',
        params: {
          protocolVersion: '2025-03-26',
          capabilities: {},
          clientInfo: { name: 'http-test', version: '1.0.0' },
        },
      }),
    })
    expect(initRes.status).toBe(200)
    const sessionId = initRes.headers.get('mcp-session-id')
    expect(sessionId).toBeTruthy()

    // Call create_xlsx from the uploaded CSV URL with omitted `out`
    const callRes = await fetch(`${baseUrl}/mcp`, {
      method: 'POST',
      headers: {
        ...authHeaders,
        'content-type': 'application/json',
        accept: 'application/json, text/event-stream',
        'mcp-session-id': sessionId!,
      },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 2,
        method: 'tools/call',
        params: {
          name: 'create_xlsx',
          arguments: { from: uploaded.url, header: true },
        },
      }),
    })
    expect(callRes.status).toBe(200)
    const rawSse = await callRes.text()
    const dataLine = rawSse
      .split(/\r?\n/)
      .find((line) => line.startsWith('data:'))
      ?.slice('data:'.length)
      .trim()
    const rpc = JSON.parse(dataLine ?? rawSse) as {
      result: {
        content: Array<{ type: string; text?: string; resource?: { uri: string; blob: string } }>
      }
    }
    const textBlock = rpc.result.content.find((c) => c.type === 'text')
    const envelope = JSON.parse(textBlock!.text!) as { status: string; output_url: string }
    expect(envelope.status).toBe('ok')
    expect(envelope.output_url).toContain('/files/')

    // Download the generated .xlsx via output_url
    const download = await fetch(envelope.output_url, { headers: authHeaders })
    expect(download.status).toBe(200)
    const bytes = new Uint8Array(await download.arrayBuffer())
    // ZIP magic bytes "PK"
    expect(bytes[0]).toBe(0x50)
    expect(bytes[1]).toBe(0x4b)
  })
})
