import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  createExecutionContext,
  DECK_TOOLS,
  disposeExecutionContext,
  executeStandaloneTool,
  runDeckToolSafe,
  type ExecutionContext,
} from '../src/index.js'

describe('Standalone pure-TypeScript OOXML & document engine', () => {
  let workDir: string
  let ctx: ExecutionContext

  beforeEach(() => {
    workDir = mkdtempSync(join(tmpdir(), 'nidooffice-standalone-test-'))
    ctx = createExecutionContext({
      cwd: workDir,
      env: { ...process.env, NIDOOFFICE_ALLOWED_ROOTS: workDir },
      log: () => {},
      engine: 'standalone',
    })
  })

  afterEach(() => {
    disposeExecutionContext(ctx)
    rmSync(workDir, { recursive: true, force: true })
  })

  it('creates, inspects, reads, audits, merges, and converts a .docx file', async () => {
    const templatePath = join(workDir, 'proposal.docx')
    const created = await executeStandaloneTool(
      'create_docx',
      {
        markdown: [
          '# Proposal for {{client.name}}',
          '',
          'Prepared by **NidoOffice MCP** for {{client.region}}.',
          '',
          '- Local-first processing',
          '- Zero cloud upload',
          '',
          '| Item | Amount |',
          '| --- | --- |',
          '| License | {{amount}} |',
        ].join('\n'),
        out: templatePath,
      },
      ctx,
    )
    expect(created.ok?.status).toBe('ok')
    expect(created.ok?.output_path).toBe(templatePath)

    const info = await executeStandaloneTool('info', { file: templatePath }, ctx)
    expect(info.ok?.detail?.format).toBe('docx')
    expect(info.ok?.detail?.heading_count).toBe(1)
    expect(info.ok?.detail?.table_count).toBe(1)

    const read = await executeStandaloneTool(
      'docs_read',
      { file: templatePath, full: true, properties: true },
      ctx,
    )
    const blocks = read.ok?.detail?.blocks as Array<{ type: string; text: string }>
    expect(blocks[0]?.type).toBe('heading')
    expect(blocks[0]?.text).toContain('{{client.name}}')

    const check = await executeStandaloneTool('docs_check', { file: templatePath }, ctx)
    expect(check.ok?.detail?.finding_count).toBe(0)

    // Strict merge rejects missing keys
    const mergedPath = join(workDir, 'proposal-merged.docx')
    const strictFail = await executeStandaloneTool(
      'merge',
      {
        file: templatePath,
        data: { client: { name: 'Acme Corp' } },
        out: mergedPath,
        strict: true,
      },
      ctx,
    )
    expect(strictFail.error?.error).toBe('unresolved_placeholders')

    // Complete merge succeeds
    const merged = await executeStandaloneTool(
      'merge',
      {
        file: templatePath,
        data: { client: { name: 'Acme Corp', region: 'APAC' }, amount: '$12,000', extra: 'unused' },
        out: mergedPath,
        strict: true,
      },
      ctx,
    )
    expect(merged.ok?.detail?.used_keys).toEqual(['client.name', 'client.region', 'amount'])
    expect(merged.ok?.detail?.unused_keys).toEqual(['extra'])

    const mergedRead = await executeStandaloneTool('docs_read', { file: mergedPath, full: true }, ctx)
    const mergedBlocks = mergedRead.ok?.detail?.blocks as Array<{ text: string }>
    expect(mergedBlocks[0]?.text).toBe('Proposal for Acme Corp')

    // Convert docx -> md
    const mdOut = join(workDir, 'proposal.md')
    const conv = await executeStandaloneTool('convert', { file: mergedPath, to: 'md', out: mdOut }, ctx)
    expect(conv.ok?.output_path).toBe(mdOut)
    expect(readFileSync(mdOut, 'utf8')).toContain('# Proposal for Acme Corp')
  })

  it('creates, reads, audits, and converts a multi-sheet .xlsx workbook', async () => {
    const xlsxPath = join(workDir, 'budget.xlsx')
    const created = await executeStandaloneTool(
      'create_xlsx',
      {
        data: {
          sheets: [
            {
              name: 'Summary',
              rows: [
                ['Quarter', 'Revenue', 'Cost', 'Net'],
                ['Q1', 1000, 400, '=B2-C2'],
                ['Q2', 1500, 500, '=B3-C3'],
                ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)', '=MissingSheet!A1'],
              ],
            },
            {
              name: 'Notes',
              rows: [['Author', 'Dat']],
            },
          ],
        },
        header: true,
        out: xlsxPath,
      },
      ctx,
    )
    expect(created.ok?.status).toBe('ok')

    const stats = await executeStandaloneTool('sheet_read', { file: xlsxPath, stats: true }, ctx)
    expect(stats.ok?.detail?.sheets).toEqual(['Summary', 'Notes'])
    expect((stats.ok?.detail?.counts as { formulas: number }).formulas).toBe(5)

    const formulasOnly = await executeStandaloneTool(
      'sheet_read',
      { file: xlsxPath, sheet: 'Summary', where: 'formula' },
      ctx,
    )
    expect((formulasOnly.ok?.detail?.cells as unknown[]).length).toBe(5)

    const check = await executeStandaloneTool('sheet_check', { file: xlsxPath }, ctx)
    const findings = check.ok?.detail?.findings as Array<{ code: string }>
    expect(findings.some((f) => f.code === 'missing_sheet_ref')).toBe(true)

    const csvOut = join(workDir, 'summary.csv')
    const conv = await executeStandaloneTool(
      'convert',
      { file: xlsxPath, to: 'csv', sheet: 'Summary', out: csvOut },
      ctx,
    )
    expect(conv.ok?.output_path).toBe(csvOut)
    expect(readFileSync(csvOut, 'utf8')).toContain('Quarter,Revenue,Cost,Net')
  })

  it('runs the full staged deck workflow (deck_start -> deck_page -> deck_build -> slides_audit -> deck_replace)', async () => {
    const deckDir = join(workDir, 'q4-deck')
    const deckStart = DECK_TOOLS.find((t) => t.name === 'deck_start')!
    const deckPage = DECK_TOOLS.find((t) => t.name === 'deck_page')!
    const deckBuild = DECK_TOOLS.find((t) => t.name === 'deck_build')!
    const deckReplace = DECK_TOOLS.find((t) => t.name === 'deck_replace')!

    const startRes = await runDeckToolSafe(
      deckStart,
      {
        dir: deckDir,
        style: '# Style\nPalette: #0F172A, #2563EB, #FFFFFF\nFonts: Inter',
        outline: {
          core_hook: 'Local-first document automation for AI agents',
          pages: [
            { title: 'Cover', type: 'cover', layout: 'hero', brief: 'Title slide', image_queries: [] },
            { title: 'Metrics', type: 'data', layout: 'kpi', brief: 'Growth KPIs', image_queries: [] },
          ],
        },
      },
      ctx,
    )
    expect(startRes.ok?.status).toBe('ok')

    // Enforces strict sequential page order
    const outOfOrder = await runDeckToolSafe(
      deckPage,
      {
        dir: deckDir,
        index: 1,
        page: {
          title: 'Metrics',
          type: 'data',
          layout: 'kpi',
          elements: [{ kind: 'text', x: 64, y: 64, w: 600, h: 80, text: 'KPIs', color: '#0F172A' }],
        },
      },
      ctx,
    )
    expect(outOfOrder.error?.error).toBe('invalid_order')

    // Write page 0 then page 1 (page 1 intentionally has an out-of-bounds element)
    const p0 = await runDeckToolSafe(
      deckPage,
      {
        dir: deckDir,
        index: 0,
        page: {
          title: 'Cover',
          type: 'cover',
          layout: 'hero',
          background: '#FFFFFF',
          elements: [
            { kind: 'text', x: 80, y: 200, w: 1000, h: 120, text: 'NidoOffice MCP', fontSize: 44, bold: true, color: '#0F172A' },
          ],
        },
      },
      ctx,
    )
    expect(p0.ok?.status).toBe('ok')

    const p1 = await runDeckToolSafe(
      deckPage,
      {
        dir: deckDir,
        index: 1,
        page: {
          title: 'Metrics',
          type: 'data',
          layout: 'kpi',
          elements: [
            { kind: 'text', x: 900, y: 60, w: 600, h: 100, text: 'Overflow box', color: '#2563EB' },
          ],
        },
      },
      ctx,
    )
    expect(p1.ok?.status).toBe('ok')

    const built = await runDeckToolSafe(deckBuild, { dir: deckDir }, ctx)
    expect(built.ok?.output_path).toBe(join(deckDir, 'deck.pptx'))

    const auditBefore = await executeStandaloneTool('slides_audit', { file: join(deckDir, 'deck.pptx') }, ctx)
    expect((auditBefore.ok?.detail?.finding_count as number)).toBeGreaterThan(0)

    // Fix slide 1 with deck_replace
    const fixed = await runDeckToolSafe(
      deckReplace,
      {
        dir: deckDir,
        index: 1,
        page: {
          title: 'Metrics',
          type: 'data',
          layout: 'kpi',
          elements: [
            { kind: 'text', x: 80, y: 80, w: 800, h: 100, text: 'Clean Metrics Box', color: '#2563EB' },
          ],
        },
      },
      ctx,
    )
    expect(fixed.ok?.status).toBe('ok')

    const auditAfter = await executeStandaloneTool('slides_audit', { file: join(deckDir, 'deck.pptx') }, ctx)
    expect(auditAfter.ok?.detail?.finding_count).toBe(0)

    const readSlides = await executeStandaloneTool(
      'slides_read',
      { file: join(deckDir, 'deck.pptx'), units: 'px' },
      ctx,
    )
    const slides = readSlides.ok?.detail?.slides as Array<{ title: string }>
    expect(slides).toHaveLength(2)
    expect(slides[1]?.title).toBe('Clean Metrics Box')
  })

  it('returns an actionable cli_required error for native-only tools in standalone mode', async () => {
    const dummy = join(workDir, 'sample.md')
    writeFileSync(dummy, '# Hi', 'utf8')
    const res = await executeStandaloneTool('create_pdf', { from: dummy, out: join(workDir, 'out.pdf') }, ctx)
    expect(res.error?.error).toBe('cli_required')
    expect(res.error?.suggestion).toContain('NIDOOFFICE_CLI')
  })
})
