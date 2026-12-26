import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { afterEach, describe, expect, it } from 'vitest'
import {
  createExecutionContext,
  createNidoOfficeMcpServer,
  disposeExecutionContext,
  type ExecutionContext,
} from '../src/index.js'

async function connectTestPair(mode: 'stdio' | 'http' = 'stdio') {
  const ctx = createExecutionContext({
    cwd: process.cwd(),
    env: process.env,
    log: () => {},
    mode,
    engine: 'standalone',
  })
  const server = createNidoOfficeMcpServer(ctx)
  const client = new Client({ name: 'test-client', version: '1.0.0' })
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair()
  await Promise.all([server.connect(serverTransport), client.connect(clientTransport)])
  return { client, server, ctx, close: async () => {
    await client.close()
    await server.close()
    disposeExecutionContext(ctx)
  }}
}

describe('NidoOffice MCP Server protocol compliance', () => {
  let activeClose: (() => Promise<void>) | undefined

  afterEach(async () => {
    if (activeClose) {
      await activeClose()
      activeClose = undefined
    }
  })

  it('registers all 41 tools in stdio mode with accurate annotations', async () => {
    const pair = await connectTestPair('stdio')
    activeClose = pair.close

    const { tools } = await pair.client.listTools()
    expect(tools).toHaveLength(41)

    const names = new Set(tools.map((t) => t.name))
    expect(names.has('info')).toBe(true)
    expect(names.has('docs_read')).toBe(true)
    expect(names.has('docs_compare')).toBe(true)
    expect(names.has('sheet_apply')).toBe(true)
    expect(names.has('sheet_recalc')).toBe(true)
    expect(names.has('sheet_links')).toBe(true)
    expect(names.has('schema')).toBe(true)
    expect(names.has('deck_start')).toBe(true)
    expect(names.has('deck_replace')).toBe(true)
    expect(names.has('space_inspect')).toBe(true)
    expect(names.has('space_lineage')).toBe(true)
    expect(names.has('space_checklist')).toBe(true)
    expect(names.has('scrub')).toBe(true)
    expect(names.has('open')).toBe(true)
    expect(names.has('selection')).toBe(true)

    const infoTool = tools.find((t) => t.name === 'info')
    expect(infoTool?.annotations?.readOnlyHint).toBe(true)
    expect(infoTool?.annotations?.openWorldHint).toBe(false)

    const searchTool = tools.find((t) => t.name === 'search')
    expect(searchTool?.annotations?.openWorldHint).toBe(true)

    const docsApply = tools.find((t) => t.name === 'docs_apply')
    expect(docsApply?.annotations?.destructiveHint).toBe(true)
  })

  it('omits localOnly GUI tools in http mode (39 tools)', async () => {
    const pair = await connectTestPair('http')
    activeClose = pair.close

    const { tools } = await pair.client.listTools()
    expect(tools).toHaveLength(39)
    const names = new Set(tools.map((t) => t.name))
    expect(names.has('open')).toBe(false)
    expect(names.has('selection')).toBe(false)
    expect(names.has('schema')).toBe(true)
    expect(names.has('docs_compare')).toBe(true)
    expect(names.has('sheet_recalc')).toBe(true)
    expect(names.has('sheet_links')).toBe(true)
    expect(names.has('space_inspect')).toBe(true)
    expect(names.has('space_lineage')).toBe(true)
    expect(names.has('space_checklist')).toBe(true)
    expect(names.has('scrub')).toBe(true)
  })

  it('exposes all 11 resources (5 guides, 5 JSON schemas, plus ui://nidooffice/preview.html)', async () => {
    const pair = await connectTestPair('stdio')
    activeClose = pair.close

    const { resources } = await pair.client.listResources()
    expect(resources).toHaveLength(11)
    const uris = resources.map((r) => r.uri)
    expect(uris).toContain('ui://nidooffice/preview.html')
    expect(uris).toContain('nidooffice://guide/docs')
    expect(uris).toContain('nidooffice://guide/sheets')
    expect(uris).toContain('nidooffice://guide/slides')
    expect(uris).toContain('nidooffice://guide/slides/design')
    expect(uris).toContain('nidooffice://guide/slides/spec')
    expect(uris).toContain('nidooffice://schema/docs')
    expect(uris).toContain('nidooffice://schema/sheets')
    expect(uris).toContain('nidooffice://schema/slides')
    expect(uris).toContain('nidooffice://schema/pdf')
    expect(uris).toContain('nidooffice://schema/space')

    const read = await pair.client.readResource({ uri: 'nidooffice://guide/docs' })
    const first = read.contents[0]
    expect(first && 'text' in first ? first.text : '').toContain('docs_apply')

    const schemaRead = await pair.client.readResource({ uri: 'nidooffice://schema/pdf' })
    const schemaText = schemaRead.contents[0] && 'text' in schemaRead.contents[0] ? schemaRead.contents[0].text : ''
    const pdfSchema = JSON.parse(schemaText) as { domain: string; tool_count: number }
    expect(pdfSchema.domain).toBe('pdf')
    expect(pdfSchema.tool_count).toBeGreaterThan(0)
  })

  it('exposes 3 workflow prompts and expands them', async () => {
    const pair = await connectTestPair('stdio')
    activeClose = pair.close

    const { prompts } = await pair.client.listPrompts()
    expect(prompts.map((p) => p.name)).toEqual([
      'create-presentation',
      'audit-document',
      'fill-template',
    ])

    const prompt = await pair.client.getPrompt({
      name: 'audit-document',
      arguments: { file: 'quarterly.xlsx' },
    })
    expect(prompt.messages).toHaveLength(1)
    const msg = prompt.messages[0]?.content
    expect(msg?.type === 'text' ? msg.text : '').toContain('quarterly.xlsx')
  })

  it('executes capabilities and guide tools via MCP callTool', async () => {
    const pair = await connectTestPair('stdio')
    activeClose = pair.close

    const capRes = await pair.client.callTool({ name: 'capabilities', arguments: {} })
    expect(capRes.isError).toBeFalsy()
    const capText = capRes.content[0]?.type === 'text' ? capRes.content[0].text : ''
    const parsed = JSON.parse(capText) as { status: string; detail: { standalone: { available: boolean } } }
    expect(parsed.status).toBe('ok')
    expect(parsed.detail.standalone.available).toBe(true)

    const guideRes = await pair.client.callTool({
      name: 'guide',
      arguments: { domain: 'slides', topic: 'spec' },
    })
    expect(guideRes.isError).toBeFalsy()
    const guideText = guideRes.content[0]?.type === 'text' ? guideRes.content[0].text : ''
    expect(guideText).toContain('1280 x 720')

    const schemaRes = await pair.client.callTool({
      name: 'schema',
      arguments: { domain: 'space', item: 'space_inspect' },
    })
    expect(schemaRes.isError).toBeFalsy()
    const schemaText = schemaRes.content[0]?.type === 'text' ? schemaRes.content[0].text : ''
    const schemaBody = JSON.parse(schemaText) as { status: string; detail: { tool: string; readOnly: boolean } }
    expect(schemaBody.status).toBe('ok')
    expect(schemaBody.detail.tool).toBe('space_inspect')
    expect(schemaBody.detail.readOnly).toBe(true)
  })
})
