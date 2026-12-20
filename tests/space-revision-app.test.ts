import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { initLocalSpaceFromPreset, snapshotSpaceLineage } from '@nido/space'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import {
  assertPathAllowed,
  computeFileRevision,
  createExecutionContext,
  createNidoOfficeMcpServer,
  disposeExecutionContext,
  PREVIEW_APP_MIME,
  PREVIEW_APP_URI,
  SpaceWriteProtectedError,
  type ExecutionContext,
} from '../src/index.js'

function writeAtomic(filePath: string, data: Buffer): void {
  mkdirSync(dirname(filePath), { recursive: true })
  writeFileSync(filePath, data)
}

describe('Space write-boundary, optimistic revision lock, and MCP Apps preview', () => {
  let root: string
  let spaceDir: string
  let ctx: ExecutionContext
  let client: Client

  const call = async (name: string, args: Record<string, unknown>) => {
    const r = await client.callTool({ name, arguments: args })
    const content = r.content as Array<{ type: string; text?: string }>
    const text = content.find((c) => c.type === 'text')?.text ?? ''
    return {
      isError: r.isError === true,
      content,
      structuredContent: r.structuredContent as Record<string, unknown> | undefined,
      text,
      json: () => JSON.parse(text),
    }
  }

  beforeAll(async () => {
    root = mkdtempSync(join(tmpdir(), 'nidooffice-mcp-space-'))
    spaceDir = join(root, 'contract-space')
    mkdirSync(spaceDir, { recursive: true })
    await initLocalSpaceFromPreset(
      spaceDir,
      [root],
      {
        preset: 'contract',
        name: 'Contract Space',
        createSubfolders: true,
        writeStarterGuide: true,
        writeStarterChecklist: true,
      },
      writeAtomic,
    )

    ctx = createExecutionContext({
      cwd: spaceDir,
      env: { ...process.env, NIDOOFFICE_ALLOWED_ROOTS: root },
      log: () => {},
      mode: 'stdio',
      engine: 'standalone',
    })
    const server = createNidoOfficeMcpServer(ctx)
    client = new Client({ name: 'space-test-client', version: '1.1.0' })
    const [a, b] = InMemoryTransport.createLinkedPair()
    await Promise.all([server.connect(a), client.connect(b)])

    // Create sample files inside output, template, source, and archive folders
    const draftPptx = join(spaceDir, '01_Du_thao', 'deck.pptx')
    const specRes = await call('create_pptx', {
      out: draftPptx,
      spec: {
        pages: [
          {
            title: 'Cover',
            elements: [
              {
                kind: 'text',
                x: 80,
                y: 80,
                w: 800,
                h: 120,
                text: 'Original Slide',
                fontSize: 28,
                bold: true,
                color: '#112233',
              },
            ],
          },
        ],
      },
    })
    expect(specRes.isError, specRes.text).toBe(false)

    writeFileSync(join(spaceDir, '02_Mau_noi_bo', 'template.md'), '# Standard Clause\n', 'utf8')
    writeFileSync(join(spaceDir, '03_Tai_lieu_doi_tac', 'evidence.md'), '# Signed Evidence\n', 'utf8')
    writeFileSync(join(spaceDir, '04_Ban_cu', 'old.md'), '# Superseded\n', 'utf8')
    await snapshotSpaceLineage(spaceDir, [root], writeAtomic)
  })

  afterAll(async () => {
    await client.close()
    disposeExecutionContext(ctx)
    rmSync(root, { recursive: true, force: true })
  })

  it('enforces @nido/space write boundaries in both restricted and unrestricted modes', () => {
    for (const env of [{ NIDOOFFICE_ALLOWED_ROOTS: root }, {}]) {
      expect(() =>
        assertPathAllowed(join(spaceDir, '03_Tai_lieu_doi_tac', 'evidence.md'), spaceDir, env, 'write'),
      ).toThrow(SpaceWriteProtectedError)
      expect(() =>
        assertPathAllowed(join(spaceDir, '03_Tai_lieu_doi_tac', 'new.docx'), spaceDir, env, 'write'),
      ).toThrow(SpaceWriteProtectedError)
      expect(() =>
        assertPathAllowed(join(spaceDir, '04_Ban_cu', 'new.docx'), spaceDir, env, 'write'),
      ).toThrow(SpaceWriteProtectedError)
      expect(() =>
        assertPathAllowed(join(spaceDir, '.nido', 'space.json'), spaceDir, env, 'write'),
      ).toThrow(SpaceWriteProtectedError)
      expect(() =>
        assertPathAllowed(join(spaceDir, '02_Mau_noi_bo', 'template.md'), spaceDir, env, 'write'),
      ).toThrow(SpaceWriteProtectedError)
      expect(
        assertPathAllowed(join(spaceDir, '01_Du_thao', 'ok.docx'), spaceDir, env, 'write'),
      ).toBe(join(spaceDir, '01_Du_thao', 'ok.docx'))
    }
  })

  it('blocks MCP writes into read-only Space folders via create_docx', async () => {
    const target = join(spaceDir, '03_Tai_lieu_doi_tac', 'blocked.docx')
    const r = await call('create_docx', { markdown: '# Nope', out: target })
    expect(r.isError).toBe(true)
    expect(r.json().error).toBe('space_write_protected')
  })

  it('returns SHA-256 revision on reads and enforces expected_revision on slides_replace', async () => {
    const draftPptx = join(spaceDir, '01_Du_thao', 'deck.pptx')
    const read = await call('slides_read', { file: draftPptx })
    expect(read.isError).toBe(false)
    const rev1 = read.json().detail.revision as string
    expect(rev1).toMatch(/^[0-9a-f]{16}$/)
    expect(rev1).toBe(computeFileRevision(draftPptx))
    expect(read.json().detail.space_role).toBe('output')

    const pageSpecPath = join(root, 'page-0.json')
    writeFileSync(
      pageSpecPath,
      JSON.stringify({
        title: 'Updated Cover',
        elements: [
          {
            kind: 'text',
            x: 80,
            y: 80,
            w: 800,
            h: 120,
            text: 'Updated Slide Content v2',
            fontSize: 32,
            bold: true,
            color: '#2563EB',
          },
        ],
      }),
      'utf8',
    )

    // Matching expected_revision succeeds and returns a new revision
    const okReplace = await call('slides_replace', {
      file: draftPptx,
      slide: 0,
      spec: pageSpecPath,
      expected_revision: rev1,
    })
    expect(okReplace.isError, okReplace.text).toBe(false)
    const rev2 = okReplace.json().detail.revision as string
    expect(rev2).toMatch(/^[0-9a-f]{16}$/)
    expect(rev2).not.toBe(rev1)

    // Stale expected_revision fails with revision_conflict without touching disk
    const bytesBeforeConflict = readFileSync(draftPptx)
    const conflict = await call('slides_replace', {
      file: draftPptx,
      slide: 0,
      spec: pageSpecPath,
      expected_revision: rev1,
    })
    expect(conflict.isError).toBe(true)
    expect(conflict.json()).toMatchObject({
      status: 'error',
      error: 'revision_conflict',
      detail: {
        expected_revision: rev1,
        actual_revision: rev2,
      },
    })
    expect(readFileSync(draftPptx).equals(bytesBeforeConflict)).toBe(true)
  })

  it('runs space_inspect and space_lineage with SHA-256 drift detection', async () => {
    const inspect = await call('space_inspect', { folder: spaceDir })
    expect(inspect.isError).toBe(false)
    expect(inspect.json().detail).toMatchObject({
      initialized: true,
      preset: 'contract',
      has_guide: true,
      role_counts: { source: 1, template: 1, output: 1, archive: 1 },
    })

    const fresh = await call('space_lineage', { folder: spaceDir })
    expect(fresh.isError).toBe(false)
    expect(fresh.json().detail.summary).toMatchObject({ fresh: 2, modified: 0, missing: 0 })

    const evidencePath = join(spaceDir, '03_Tai_lieu_doi_tac', 'evidence.md')
    const original = readFileSync(evidencePath, 'utf8')
    writeFileSync(evidencePath, `${original}Modified!\n`, 'utf8')
    try {
      const drifted = await call('space_lineage', { folder: spaceDir })
      expect(drifted.isError).toBe(false)
      expect(drifted.json().detail.summary).toMatchObject({ fresh: 1, modified: 1, missing: 0 })
    } finally {
      writeFileSync(evidencePath, original, 'utf8')
    }
  })

  it('serves the offline SEP-1865 MCP App preview resource and structuredContent', async () => {
    const { resources } = await client.listResources()
    const previewRes = resources.find((r) => r.uri === PREVIEW_APP_URI)
    expect(previewRes?.mimeType).toBe(PREVIEW_APP_MIME)

    const loaded = await client.readResource({ uri: PREVIEW_APP_URI })
    const html = (loaded.contents[0] as { text: string }).text
    expect(html.toLowerCase()).toContain('<!doctype html>')
    expect(html).toContain('<script>')
    expect(html).not.toMatch(/<script[^>]+src=/i)
    expect(html).not.toMatch(/<link[^>]+href=["']https?:/i)

    const { tools } = await client.listTools()
    for (const toolName of ['info', 'docs_read', 'space_inspect', 'space_lineage', 'space_checklist']) {
      const tool = tools.find((t) => t.name === toolName)
      expect(tool?._meta).toMatchObject({ ui: { resourceUri: PREVIEW_APP_URI } })
    }

    const info = await call('info', { file: join(spaceDir, '03_Tai_lieu_doi_tac', 'evidence.md') })
    expect(info.isError).toBe(false)
    expect(info.structuredContent).toMatchObject({
      tool: 'info',
      title: 'evidence.md',
      format: 'md',
      spaceRole: 'source',
      canOpenDesktop: true,
    })
    expect(info.structuredContent?.revision).toMatch(/^[0-9a-f]{16}$/)
  })

  it('runs space_checklist and standalone offline scrub with @nido/space write protection', async () => {
    const cl = await call('space_checklist', { folder: spaceDir })
    expect(cl.isError).toBe(false)
    expect(cl.json().detail.recorded).toBe(true)
    expect(cl.json().detail.total).toBeGreaterThan(0)
    expect(cl.structuredContent).toMatchObject({
      tool: 'space_checklist',
      canOpenDesktop: true,
    })

    // Build a sensitive Vietnamese DOCX inside output folder, then scrub it cleanly
    const sensitiveDoc = join(spaceDir, '01_Du_thao', 'sensitive.docx')
    const created = await call('create_docx', {
      markdown: '# Hợp đồng Nguyễn Văn Mẫu\n\nSố tiền thanh toán: 150000000 VND.',
      out: sensitiveDoc,
    })
    expect(created.isError, created.text).toBe(false)

    const scrubbedDoc = join(spaceDir, '01_Du_thao', 'scrubbed.docx')
    const okScrub = await call('scrub', { file: sensitiveDoc, out: scrubbedDoc })
    expect(okScrub.isError, okScrub.text).toBe(false)
    expect(okScrub.json().detail).toMatchObject({
      format: 'docx',
      metadataPreserved: false,
    })
    expect(okScrub.json().detail.textNodesScrubbed).toBeGreaterThan(0)

    const readBack = await call('docs_read', { file: scrubbedDoc, full: true })
    expect(readBack.isError).toBe(false)
    expect(readBack.text).not.toContain('Nguyễn Văn Mẫu')
    expect(readBack.text).not.toContain('150000000')
    expect(readBack.text).toContain('888888888')

    // Scrubbing into a read-only Space folder is blocked in code
    const blocked = await call('scrub', {
      file: sensitiveDoc,
      out: join(spaceDir, '03_Tai_lieu_doi_tac', 'evil-scrubbed.docx'),
    })
    expect(blocked.isError).toBe(true)
    expect(blocked.json().error).toBe('space_write_protected')
  })
})
