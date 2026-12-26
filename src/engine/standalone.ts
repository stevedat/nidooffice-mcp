import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { basename, dirname, extname, join } from 'node:path'
import { lookupEmbeddedGuide } from '../guides/embedded.js'
import { assertPathAllowed, PathBoundaryError } from '../security.js'
import {
  EXIT_CODES,
  type ExecutionContext,
  type JsonOk,
  type ToolOutcome,
} from '../types.js'
import { locateNidoOfficeCli } from './locator.js'
import { buildStandaloneSchemaOutcome } from './schema.js'
import { scrubOoxmlBuffer, type ScrubFormat } from './scrub.js'
import {
  buildDocxBuffer,
  buildPptxBuffer,
  buildXlsxBuffer,
  colIndexToLetter,
  formatCsv,
  mergeOoxmlTemplate,
  parseA1Range,
  parseCsv,
  readDocxBuffer,
  readPptxBuffer,
  readXlsxBuffer,
  replaceSlideInPptx,
  type PageSpec,
  type ScalarCell,
  type SheetSpec,
} from './ooxml.js'

export const STANDALONE_SUPPORTED_TOOLS = new Set([
  'capabilities',
  'guide',
  'schema',
  'info',
  'docs_read',
  'docs_check',
  'create_docx',
  'sheet_read',
  'sheet_check',
  'create_xlsx',
  'slides_read',
  'slides_audit',
  'slides_check',
  'create_pptx',
  'slides_replace',
  'merge',
  'scrub',
  'convert',
])

const INSTALL_URL = 'https://github.com/stevedat/nidooffice-releases/releases/latest'

function ok(command: string, summary: string, extra: Partial<JsonOk> = {}): ToolOutcome {
  return {
    ok: {
      status: 'ok',
      command,
      summary,
      engine: 'standalone',
      ...extra,
    },
  }
}

function fail(
  command: string,
  code: number,
  error: string,
  message: string,
  suggestion?: string,
  detail?: Record<string, unknown>,
): ToolOutcome {
  return {
    error: {
      status: 'error',
      command,
      code,
      error,
      message,
      ...(suggestion ? { suggestion } : {}),
      ...(detail ? { detail } : {}),
    },
  }
}

function writeOutputChecked(
  rawOut: string,
  content: Buffer | string,
  force: boolean,
  ctx: ExecutionContext,
): string {
  const outPath = assertPathAllowed(rawOut, ctx.cwd, ctx.env, 'write')
  if (existsSync(outPath) && !force) {
    throw new Error(`Output file already exists: ${outPath} (pass force=true to overwrite)`)
  }
  mkdirSync(dirname(outPath), { recursive: true })
  if (typeof content === 'string') {
    writeFileSync(outPath, content, 'utf8')
  } else {
    writeFileSync(outPath, content)
  }
  return outPath
}

function readInputChecked(rawPath: string, ctx: ExecutionContext): { path: string; buffer: Buffer } {
  const abs = assertPathAllowed(rawPath, ctx.cwd, ctx.env, 'read')
  if (!existsSync(abs)) {
    throw new Error(`File not found: ${abs}`)
  }
  return { path: abs, buffer: readFileSync(abs) }
}

/**
 * Executes a tool purely in TypeScript/Node.js using the built-in OOXML and
 * text engines without requiring external desktop binaries.
 */
export async function executeStandaloneTool(
  toolName: string,
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  try {
    switch (toolName) {
      case 'capabilities':
        return handleCapabilities(ctx)
      case 'guide':
        return handleGuide(args)
      case 'schema':
        return buildStandaloneSchemaOutcome(args, ctx)
      case 'info':
        return await handleInfo(args, ctx)
      case 'docs_read':
        return await handleDocsRead(args, ctx)
      case 'docs_check':
        return await handleDocsCheck(args, ctx)
      case 'create_docx':
        return await handleCreateDocx(args, ctx)
      case 'sheet_read':
        return await handleSheetRead(args, ctx)
      case 'sheet_check':
        return await handleSheetCheck(args, ctx)
      case 'create_xlsx':
        return await handleCreateXlsx(args, ctx)
      case 'slides_read':
        return await handleSlidesRead(args, ctx)
      case 'slides_audit':
        return await handleSlidesAudit(args, ctx)
      case 'slides_check':
        return handleSlidesCheck(args, ctx)
      case 'create_pptx':
        return await handleCreatePptx(args, ctx)
      case 'slides_replace':
        return await handleSlidesReplace(args, ctx)
      case 'merge':
        return await handleMerge(args, ctx)
      case 'scrub':
        return await handleScrub(args, ctx)
      case 'convert':
        return await handleConvert(args, ctx)
      default:
        return fail(
          toolName,
          EXIT_CODES.unavailable,
          'cli_required',
          `Tool "${toolName}" requires the local NidoOffice CLI engine (not found in this environment).`,
          `Install NidoOffice (free Standard Edition) from ${INSTALL_URL} or set NIDOOFFICE_CLI.`,
          { standalone_tools: [...STANDALONE_SUPPORTED_TOOLS] },
        )
    }
  } catch (err) {
    if (err instanceof PathBoundaryError) {
      return fail(toolName, EXIT_CODES.file, err.code, err.message)
    }
    const msg = err instanceof Error ? err.message : String(err)
    const isMissing = msg.startsWith('File not found:')
    return fail(
      toolName,
      isMissing ? EXIT_CODES.file : EXIT_CODES.conversion,
      isMissing ? 'file_not_found' : 'operation_failed',
      msg,
    )
  }
}

function handleCapabilities(ctx: ExecutionContext): ToolOutcome {
  const discovery = locateNidoOfficeCli(ctx.env, ctx.cliPath)
  return ok(
    'capabilities',
    discovery.available
      ? `NidoOffice CLI available (${discovery.path}); standalone OOXML engine also built-in.`
      : 'Running with built-in standalone OOXML/text engine (NidoOffice CLI not detected).',
    {
      detail: {
        engine_mode: ctx.engine,
        standalone: {
          available: true,
          tools: [...STANDALONE_SUPPORTED_TOOLS],
        },
        cli: {
          available: discovery.available,
          path: discovery.path,
          source: discovery.source,
          install_url: INSTALL_URL,
        },
        app: { available: discovery.available },
        search: { available: false, via: null },
        image_search: { available: false, via: null },
        image_generation: { available: false, via: null },
        media_analysis: { available: false, via: null },
      },
    },
  )
}

function handleGuide(args: Record<string, unknown>): ToolOutcome {
  const domain = String(args.domain ?? '').trim()
  const topic = args.topic ? String(args.topic).trim() : undefined
  const content = lookupEmbeddedGuide(domain, topic)
  if (!content) {
    return fail(
      'guide',
      EXIT_CODES.usage,
      'unknown_guide',
      `Unknown guide domain "${domain}"${topic ? ` / topic "${topic}"` : ''}.`,
      'Valid domains: docs, sheets, slides (with optional topics: design, spec).',
    )
  }
  return ok('guide', content, { detail: { domain, topic: topic ?? null } })
}

async function handleInfo(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const ext = extname(path).toLowerCase()
  const size = statSync(path).size

  if (ext === '.docx') {
    const parsed = await readDocxBuffer(buffer)
    const words = parsed.blocks
      .map((b) => b.text)
      .join(' ')
      .split(/\s+/)
      .filter(Boolean).length
    const headings = parsed.blocks.filter((b) => b.type === 'heading').length
    const tables = parsed.blocks.filter((b) => b.type === 'table').length
    return ok('info', `${basename(path)}: DOCX, ${parsed.blocks.length} blocks, ${words} words`, {
      detail: {
        file: path,
        format: 'docx',
        size_bytes: size,
        block_count: parsed.blocks.length,
        heading_count: headings,
        table_count: tables,
        word_count: words,
        comment_count: parsed.comments.length,
        properties: parsed.properties,
      },
    })
  }

  if (ext === '.xlsx') {
    const wb = await readXlsxBuffer(buffer)
    const sheets = wb.sheets.map((s) => ({
      name: s.name,
      rows: s.maxRow,
      cols: s.maxCol,
      non_empty_cells: s.cells.length,
    }))
    return ok('info', `${basename(path)}: XLSX, ${sheets.length} sheet(s)`, {
      detail: { file: path, format: 'xlsx', size_bytes: size, sheet_count: sheets.length, sheets },
    })
  }

  if (ext === '.pptx') {
    const deck = await readPptxBuffer(buffer, 'px')
    return ok('info', `${basename(path)}: PPTX, ${deck.slides.length} slide(s)`, {
      detail: {
        file: path,
        format: 'pptx',
        size_bytes: size,
        slide_count: deck.slides.length,
        width_px: deck.slideWidth,
        height_px: deck.slideHeight,
        slides: deck.slides.map((s) => ({
          id: s.id,
          index: s.index,
          title: s.title,
          elements: s.elements.length,
        })),
      },
    })
  }

  if (ext === '.pdf') {
    const latin1 = buffer.toString('latin1')
    const version = /^%PDF-(\d+\.\d+)/.exec(latin1)?.[1] ?? 'unknown'
    const pages = (latin1.match(/\/Type\s*\/Page\b(?!s)/g) ?? []).length
    const encrypted = /\/Encrypt\b/.test(latin1)
    return ok('info', `${basename(path)}: PDF ${version}, ~${pages} page(s)`, {
      detail: {
        file: path,
        format: 'pdf',
        size_bytes: size,
        pdf_version: version,
        page_count: pages,
        encrypted,
      },
    })
  }

  const text = buffer.toString('utf8')
  const lines = text.split(/\r?\n/)
  const words = text.split(/\s+/).filter(Boolean).length
  const format = ext.replace(/^\./, '') || 'text'
  return ok('info', `${basename(path)}: ${format.toUpperCase()}, ${lines.length} lines, ${words} words`, {
    detail: {
      file: path,
      format,
      size_bytes: size,
      line_count: lines.length,
      word_count: words,
      char_count: text.length,
    },
  })
}

async function handleDocsRead(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const parsed = await readDocxBuffer(buffer)

  let blocks = parsed.blocks
  if (typeof args.range === 'string' && args.range.trim()) {
    const m = /^(\d+)(?:\s*-\s*(\d+))?$/.exec(args.range.trim())
    if (m) {
      const start = parseInt(m[1]!, 10)
      const end = m[2] ? parseInt(m[2], 10) : start
      blocks = blocks.filter((b) => b.index >= start && b.index <= end)
    }
  }

  const full = args.full === true
  const maxChars = typeof args.max_chars === 'number' ? args.max_chars : 200
  const formattedBlocks = blocks.map((b) => {
    const clipped =
      !full && b.text.length > maxChars
        ? `${b.text.slice(0, maxChars)}…(+${b.text.length - maxChars} chars)`
        : b.text
    return {
      index: b.index,
      type: b.type,
      ...(b.level ? { level: b.level } : {}),
      text: clipped,
      ...(b.rows ? { row_count: b.rows.length, ...(full ? { rows: b.rows } : {}) } : {}),
    }
  })

  const detail: Record<string, unknown> = {
    file: path,
    total_blocks: parsed.blocks.length,
    blocks: formattedBlocks,
  }
  if (args.comments === true) detail.comments = parsed.comments
  if (args.properties === true) detail.properties = parsed.properties
  if (args.header_footer === true) detail.headers_footers = parsed.headersFooters

  return ok('docs', `${basename(path)}: read ${formattedBlocks.length} of ${parsed.blocks.length} blocks`, {
    detail,
  })
}

async function handleDocsCheck(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const parsed = await readDocxBuffer(buffer)
  const findings: Array<{ severity: string; code: string; block?: number; message: string }> = []

  for (const b of parsed.blocks) {
    if (b.type === 'heading' && b.text.trim() === '') {
      findings.push({
        severity: 'warning',
        code: 'empty_heading',
        block: b.index,
        message: `Heading block ${b.index} is empty.`,
      })
    }
  }
  for (const target of parsed.missingMediaTargets) {
    findings.push({
      severity: 'error',
      code: 'missing_image',
      message: `Referenced media part "${target}" is missing from the archive.`,
    })
  }

  return ok(
    'docs',
    findings.length === 0
      ? `${basename(path)}: no consistency issues found`
      : `${basename(path)}: ${findings.length} finding(s)`,
    { detail: { file: path, finding_count: findings.length, findings } },
  )
}

async function handleCreateDocx(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const outArg = String(args.out ?? '')
  if (!outArg) return fail('create', EXIT_CODES.usage, 'missing_argument', 'out is required')

  let markdown = typeof args.markdown === 'string' ? args.markdown : undefined
  let html = typeof args.html === 'string' ? args.html : undefined
  if (typeof args.from === 'string' && args.from.trim()) {
    const { path, buffer } = readInputChecked(args.from, ctx)
    const content = buffer.toString('utf8')
    if (extname(path).toLowerCase() === '.html' || extname(path).toLowerCase() === '.htm') {
      html = content
    } else {
      markdown = content
    }
  }

  if (markdown === undefined && html === undefined) {
    return fail(
      'create',
      EXIT_CODES.usage,
      'missing_argument',
      'Provide exactly one of markdown, html, or from.',
    )
  }

  const { buffer, blockCount } = await buildDocxBuffer({ markdown, html })
  const outPath = writeOutputChecked(outArg, buffer, args.force === true, ctx)
  return ok('create', `Created ${basename(outPath)} (${blockCount} blocks)`, {
    output_path: outPath,
    detail: { format: 'docx', block_count: blockCount, size_bytes: buffer.byteLength },
  })
}

async function handleSheetRead(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const wb = await readXlsxBuffer(buffer)
  if (wb.sheets.length === 0) {
    return fail('sheet', EXIT_CODES.file, 'empty_workbook', 'Workbook contains no worksheets.')
  }

  const targetName = typeof args.sheet === 'string' ? args.sheet : undefined
  const sheet = targetName
    ? wb.sheets.find((s) => s.name === targetName)
    : wb.sheets[0]
  if (!sheet) {
    return fail(
      'sheet',
      EXIT_CODES.usage,
      'sheet_not_found',
      `Worksheet "${targetName}" not found.`,
      `Available sheets: ${wb.sheets.map((s) => s.name).join(', ')}`,
    )
  }

  if (args.stats === true) {
    const counts = { non_empty: 0, formulas: 0, errors: 0, numbers: 0, text: 0, booleans: 0 }
    for (const c of sheet.cells) {
      counts.non_empty++
      if (c.formula) counts.formulas++
      if (c.type === 'error') counts.errors++
      else if (c.type === 'number') counts.numbers++
      else if (c.type === 'text') counts.text++
      else if (c.type === 'boolean') counts.booleans++
    }
    return ok('sheet', `${basename(path)} [${sheet.name}]: ${counts.non_empty} non-empty cells`, {
      detail: {
        file: path,
        sheet: sheet.name,
        sheets: wb.sheets.map((s) => s.name),
        used_range:
          sheet.maxRow > 0 && sheet.maxCol > 0
            ? `A1:${colIndexToLetter(sheet.maxCol - 1)}${sheet.maxRow}`
            : null,
        counts,
      },
    })
  }

  const rangeBounds =
    typeof args.range === 'string' && args.range.trim() ? parseA1Range(args.range) : null
  const maxRows = typeof args.max_rows === 'number' ? args.max_rows : 500
  const maxCols = typeof args.cols === 'number' ? args.cols : 100

  const filtered = sheet.cells.filter((c) => {
    if (rangeBounds) {
      return (
        c.row >= rangeBounds.startRow &&
        c.row <= rangeBounds.endRow &&
        c.col >= rangeBounds.startCol &&
        c.col <= rangeBounds.endCol
      )
    }
    return c.row < maxRows && c.col < maxCols
  })

  if (typeof args.where === 'string' && args.where.trim()) {
    const kind = args.where.trim().toLowerCase()
    const matching = filtered.filter((c) => {
      if (kind === 'formula') return Boolean(c.formula)
      return c.type === kind
    })
    return ok('sheet', `${basename(path)} [${sheet.name}]: ${matching.length} matching ${kind} cell(s)`, {
      detail: {
        file: path,
        sheet: sheet.name,
        sheets: wb.sheets.map((s) => s.name),
        where: kind,
        cells: matching.map((c) => ({
          ref: c.ref,
          value: c.value,
          ...(c.formula ? { formula: c.formula } : {}),
        })),
      },
    })
  }

  const startRow = rangeBounds?.startRow ?? 0
  const startCol = rangeBounds?.startCol ?? 0
  const endRow = Math.min(
    rangeBounds?.endRow ?? Math.max(sheet.maxRow - 1, 0),
    startRow + maxRows - 1,
  )
  const endCol = Math.min(
    rangeBounds?.endCol ?? Math.max(sheet.maxCol - 1, 0),
    startCol + maxCols - 1,
  )

  const grid: ScalarCell[][] = []
  const formulas: Record<string, string> = {}
  const cellMap = new Map(filtered.map((c) => [`${c.row}:${c.col}`, c]))

  for (let r = startRow; r <= endRow; r++) {
    const rowArr: ScalarCell[] = []
    for (let c = startCol; c <= endCol; c++) {
      const cell = cellMap.get(`${r}:${c}`)
      if (cell?.formula) formulas[cell.ref] = cell.formula
      rowArr.push(cell ? cell.value : null)
    }
    grid.push(rowArr)
  }

  return ok(
    'sheet',
    `${basename(path)} [${sheet.name}]: ${grid.length} row(s), ${Object.keys(formulas).length} formula(s)`,
    {
      detail: {
        file: path,
        sheet: sheet.name,
        sheets: wb.sheets.map((s) => s.name),
        total_rows: sheet.maxRow,
        total_cols: sheet.maxCol,
        truncated: sheet.maxRow > maxRows || sheet.maxCol > maxCols,
        rows: grid,
        formulas,
      },
    },
  )
}

async function handleSheetCheck(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const wb = await readXlsxBuffer(buffer)
  const sheetNames = new Set(wb.sheets.map((s) => s.name))
  const findings: Array<{ severity: string; code: string; sheet: string; cell: string; message: string }> = []
  const ERROR_TOKENS = new Set(['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!'])

  for (const sheet of wb.sheets) {
    for (const c of sheet.cells) {
      if (c.type === 'error' || (typeof c.value === 'string' && ERROR_TOKENS.has(c.value))) {
        findings.push({
          severity: 'error',
          code: 'formula_error',
          sheet: sheet.name,
          cell: c.ref,
          message: `Cell ${sheet.name}!${c.ref} evaluates to ${String(c.value)}.`,
        })
      }
      if (c.formula) {
        for (const m of c.formula.matchAll(/(?:'([^']+)'|([A-Za-z0-9_]+))![A-Za-z]+\d+/g)) {
          const refSheet = m[1] ?? m[2]
          if (refSheet && !sheetNames.has(refSheet)) {
            findings.push({
              severity: 'error',
              code: 'missing_sheet_ref',
              sheet: sheet.name,
              cell: c.ref,
              message: `Formula in ${sheet.name}!${c.ref} references missing sheet "${refSheet}".`,
            })
          }
        }
      }
    }
  }

  return ok(
    'sheet',
    findings.length === 0
      ? `${basename(path)}: no formula or reference issues found`
      : `${basename(path)}: ${findings.length} finding(s)`,
    { detail: { file: path, finding_count: findings.length, findings } },
  )
}

async function handleCreateXlsx(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const outArg = String(args.out ?? '')
  if (!outArg) return fail('create', EXIT_CODES.usage, 'missing_argument', 'out is required')

  let rawData: unknown = args.data
  if (typeof args.from === 'string' && args.from.trim()) {
    const { path, buffer } = readInputChecked(args.from, ctx)
    const text = buffer.toString('utf8')
    if (extname(path).toLowerCase() === '.csv') {
      const decimal = typeof args.decimal === 'string' ? args.decimal : '.'
      rawData = parseCsv(text, decimal)
    } else {
      rawData = JSON.parse(text)
    }
  }

  if (rawData === undefined) {
    return fail('create', EXIT_CODES.usage, 'missing_argument', 'Provide either data or from.')
  }

  const sheets: SheetSpec[] = Array.isArray(rawData)
    ? [{ name: 'Sheet1', rows: rawData as ScalarCell[][] }]
    : typeof rawData === 'object' && rawData !== null && Array.isArray((rawData as { sheets?: unknown }).sheets)
      ? ((rawData as { sheets: SheetSpec[] }).sheets)
      : []

  if (sheets.length === 0) {
    return fail(
      'create',
      EXIT_CODES.usage,
      'invalid_data',
      'data must be a 2-D array of rows or { "sheets": [{ "name", "rows" }] }.',
    )
  }

  const { buffer, sheetNames, cellCount } = await buildXlsxBuffer(sheets, {
    header: args.header === true,
  })
  const outPath = writeOutputChecked(outArg, buffer, args.force === true, ctx)
  return ok('create', `Created ${basename(outPath)} (${sheetNames.length} sheet(s), ${cellCount} cells)`, {
    output_path: outPath,
    detail: { format: 'xlsx', sheets: sheetNames, cell_count: cellCount, size_bytes: buffer.byteLength },
  })
}

async function handleSlidesRead(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const units = (['emu', 'pt', 'px', 'cm', 'in'].includes(String(args.units ?? ''))
    ? String(args.units)
    : 'emu') as 'emu' | 'pt' | 'px' | 'cm' | 'in'

  const deck = await readPptxBuffer(buffer, units)
  const full = args.full === true
  const maxChars = typeof args.max_chars === 'number' ? args.max_chars : 300
  const filterSlide = typeof args.slide === 'number' ? args.slide : undefined

  const selected =
    filterSlide !== undefined
      ? deck.slides.filter((s) => s.index === filterSlide)
      : deck.slides

  const slides = selected.map((s) => ({
    id: s.id,
    index: s.index,
    title: s.title,
    elements: s.elements.map((e) => ({
      ...e,
      text:
        !full && e.text.length > maxChars
          ? `${e.text.slice(0, maxChars)}…(+${e.text.length - maxChars} chars)`
          : e.text,
    })),
    ...(full && s.notes ? { notes: s.notes } : {}),
  }))

  return ok('slides', `${basename(path)}: ${slides.length} of ${deck.slides.length} slide(s)`, {
    detail: {
      file: path,
      units: deck.units,
      slide_width: deck.slideWidth,
      slide_height: deck.slideHeight,
      slide_count: deck.slides.length,
      slides,
    },
  })
}

async function handleSlidesAudit(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const deck = await readPptxBuffer(buffer, 'px')
  const filterSlide = typeof args.slide === 'number' ? args.slide : undefined
  const targets =
    filterSlide !== undefined
      ? deck.slides.filter((s) => s.index === filterSlide)
      : deck.slides

  const findings: Array<{ slide: number; element?: string; code: string; message: string }> = []

  for (const s of targets) {
    for (const el of s.elements) {
      if (el.x < 0 || el.y < 0 || el.x + el.w > deck.slideWidth + 1 || el.y + el.h > deck.slideHeight + 1) {
        findings.push({
          slide: s.index,
          element: el.id,
          code: 'out_of_bounds',
          message: `Element ${el.id} (${el.x},${el.y},${el.w}x${el.h}px) extends outside the ${deck.slideWidth}x${deck.slideHeight}px slide.`,
        })
      }
    }
    for (let i = 0; i < s.elements.length; i++) {
      for (let j = i + 1; j < s.elements.length; j++) {
        const a = s.elements[i]!
        const b = s.elements[j]!
        if (a.w <= 0 || a.h <= 0 || b.w <= 0 || b.h <= 0) continue
        const overlapX = Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x))
        const overlapY = Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y))
        if (overlapX > 8 && overlapY > 8 && a.text && b.text) {
          findings.push({
            slide: s.index,
            element: `${a.id}/${b.id}`,
            code: 'overlap',
            message: `Text elements ${a.id} and ${b.id} overlap by ${Math.round(overlapX)}x${Math.round(overlapY)}px.`,
          })
        }
      }
    }
  }

  return ok(
    'slides',
    findings.length === 0
      ? `${basename(path)}: layout audit passed (0 findings)`
      : `${basename(path)}: layout audit found ${findings.length} issue(s)`,
    { detail: { file: path, finding_count: findings.length, findings } },
  )
}

function handleSlidesCheck(args: Record<string, unknown>, ctx: ExecutionContext): ToolOutcome {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const parsed = JSON.parse(buffer.toString('utf8')) as Record<string, unknown>

  // Outline check
  if (Array.isArray(parsed.pages)) {
    const errors: string[] = []
    if (typeof parsed.core_hook !== 'string' || !parsed.core_hook.trim()) {
      errors.push('outline.core_hook must be a non-empty string')
    }
    if (parsed.pages.length === 0) {
      errors.push('outline.pages must include at least one page')
    }
    parsed.pages.forEach((rawPage, idx) => {
      const p = rawPage as Record<string, unknown>
      if (!p || typeof p.title !== 'string' || !p.title.trim()) {
        errors.push(`pages[${idx}].title is required`)
      }
      if (!p || typeof p.type !== 'string' || !p.type.trim()) {
        errors.push(`pages[${idx}].type is required`)
      }
    })
    if (errors.length > 0) {
      return fail('slides', EXIT_CODES.usage, 'outline_invalid', errors.join('; '), undefined, {
        errors,
      })
    }
    return ok('slides', `Outline valid (${parsed.pages.length} pages)`, {
      detail: { file: path, page_count: parsed.pages.length, errors: [] },
    })
  }

  // Single-page spec check
  const page = parsed as PageSpec
  const errors: string[] = []
  const offPalette: string[] = []
  const audit: string[] = []

  if (!page.title || !String(page.title).trim()) errors.push('page.title is required')
  if (!Array.isArray(page.elements) || page.elements.length === 0) {
    errors.push('page.elements must be a non-empty array')
  }

  const baseDir = dirname(path)
  const outlinePath =
    typeof args.outline === 'string'
      ? assertPathAllowed(args.outline, ctx.cwd, ctx.env, 'read')
      : existsSync(join(baseDir, 'outline.json'))
        ? join(baseDir, 'outline.json')
        : existsSync(join(baseDir, '..', 'outline.json'))
          ? join(baseDir, '..', 'outline.json')
          : null

  if (outlinePath && existsSync(outlinePath) && typeof args.page === 'number') {
    const outline = JSON.parse(readFileSync(outlinePath, 'utf8')) as {
      pages?: Array<{ title?: string; type?: string; layout?: string }>
    }
    const entry = outline.pages?.[args.page]
    if (!entry) {
      errors.push(`No outline entry at index ${args.page}`)
    } else if (entry.title && page.title && entry.title.trim() !== page.title.trim()) {
      errors.push(`page.title "${page.title}" does not match outline title "${entry.title}"`)
    }
  }

  const stylePath = existsSync(join(baseDir, 'style.md'))
    ? join(baseDir, 'style.md')
    : existsSync(join(baseDir, '..', 'style.md'))
      ? join(baseDir, '..', 'style.md')
      : null

  if (stylePath && existsSync(stylePath)) {
    const styleText = readFileSync(stylePath, 'utf8')
    const allowedHex = new Set(
      (styleText.match(/#[0-9a-fA-F]{6}\b/g) ?? []).map((h) => h.toUpperCase()),
    )
    if (allowedHex.size > 0) {
      for (const el of page.elements ?? []) {
        for (const color of [el.color, el.fill]) {
          if (color && /^#[0-9a-fA-F]{6}$/.test(color) && !allowedHex.has(color.toUpperCase())) {
            offPalette.push(color)
          }
        }
      }
    }
  }

  for (const el of page.elements ?? []) {
    const x = el.x ?? 0
    const y = el.y ?? 0
    const w = el.w ?? 0
    const h = el.h ?? 0
    if (x < 0 || y < 0 || x + w > 1280 || y + h > 720) {
      audit.push(`Element at (${x},${y},${w}x${h}) exceeds 1280x720 slide bounds`)
    }
  }

  if (errors.length > 0) {
    return fail('slides', EXIT_CODES.usage, 'page_invalid', errors.join('; '), undefined, {
      outline: errors,
      audit,
      off_palette: offPalette,
    })
  }

  return ok('slides', `Page spec valid (${page.elements?.length ?? 0} elements)`, {
    detail: { file: path, outline: [], audit, off_palette: offPalette },
  })
}

async function handleCreatePptx(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const outArg = String(args.out ?? '')
  if (!outArg) return fail('create', EXIT_CODES.usage, 'missing_argument', 'out is required')

  let pages: PageSpec[] = []
  if (args.spec && typeof args.spec === 'object') {
    const specObj = args.spec as { pages?: PageSpec[] }
    if (Array.isArray(specObj.pages)) pages = specObj.pages
  } else if (typeof args.spec_dir === 'string' && args.spec_dir.trim()) {
    const dir = assertPathAllowed(args.spec_dir, ctx.cwd, ctx.env, 'read')
    const files = readdirSync(dir)
      .filter((f) => f.endsWith('.json'))
      .sort()
    pages = files.map((f) => JSON.parse(readFileSync(join(dir, f), 'utf8')) as PageSpec)
  } else {
    return fail(
      'create',
      EXIT_CODES.unavailable,
      'cli_required',
      'Creating a .pptx from slides ops in standalone mode requires the local NidoOffice CLI; pass `spec` or `spec_dir` for standalone builds.',
      `Install NidoOffice from ${INSTALL_URL} for full slides_apply op support.`,
    )
  }

  const { buffer, slideCount } = await buildPptxBuffer(pages)
  const outPath = writeOutputChecked(outArg, buffer, args.force === true, ctx)
  const detail: Record<string, unknown> = {
    format: 'pptx',
    slide_count: slideCount,
    size_bytes: buffer.byteLength,
  }
  if (args.audit === true) {
    const auditOutcome = await handleSlidesAudit({ file: outPath }, ctx)
    if (auditOutcome.ok) detail.audit = auditOutcome.ok.detail
  }
  return ok('create', `Created ${basename(outPath)} (${slideCount} slide(s))`, {
    output_path: outPath,
    detail,
  })
}

async function handleSlidesReplace(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const specInput = readInputChecked(String(args.spec), ctx)
  const slideIdx = Number(args.slide)
  const page = JSON.parse(specInput.buffer.toString('utf8')) as PageSpec
  const updated = await replaceSlideInPptx(buffer, slideIdx, page)
  const outArg = typeof args.out === 'string' && args.out.trim() ? args.out : path
  const force = args.force === true || outArg === path
  const outPath = writeOutputChecked(outArg, updated, force, ctx)
  return ok('slides', `Rebuilt slide ${slideIdx} in ${basename(outPath)}`, {
    output_path: outPath,
    detail: { file: outPath, slide: slideIdx },
  })
}

async function handleMerge(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const ext = extname(path).toLowerCase()
  if (!['.docx', '.pptx', '.xlsx'].includes(ext)) {
    return fail('merge', EXIT_CODES.usage, 'unsupported_format', `Unsupported template format "${ext}".`)
  }
  const data = (args.data ?? {}) as Record<string, unknown>
  const outArg = String(args.out ?? '')
  if (!outArg) return fail('merge', EXIT_CODES.usage, 'missing_argument', 'out is required')

  const result = await mergeOoxmlTemplate(buffer, ext, data)
  if (args.strict === true && result.unresolvedPlaceholders.length > 0) {
    return fail(
      'merge',
      EXIT_CODES.usage,
      'unresolved_placeholders',
      `Strict mode rejected ${result.unresolvedPlaceholders.length} unresolved placeholder(s).`,
      undefined,
      {
        used_keys: result.usedKeys,
        unused_keys: result.unusedKeys,
        unresolved_placeholders: result.unresolvedPlaceholders,
      },
    )
  }

  const outPath = writeOutputChecked(outArg, result.buffer, args.force === true, ctx)
  return ok(
    'merge',
    `Merged ${result.usedKeys.length} key(s) into ${basename(outPath)} (${result.unresolvedPlaceholders.length} unresolved)`,
    {
      output_path: outPath,
      detail: {
        used_keys: result.usedKeys,
        unused_keys: result.unusedKeys,
        unresolved_placeholders: result.unresolvedPlaceholders,
      },
    },
  )
}

const SCRUB_FORMATS: readonly ScrubFormat[] = ['docx', 'pptx', 'xlsx']

async function handleScrub(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const format = extname(path).toLowerCase().replace(/^\./, '') as ScrubFormat
  if (!SCRUB_FORMATS.includes(format)) {
    return fail(
      'scrub',
      EXIT_CODES.usage,
      'unsupported',
      `Cannot scrub .${format} files; pass a .docx, .xlsx, or .pptx file.`,
      'Pass a .docx, .xlsx, or .pptx file.',
      { supported: [...SCRUB_FORMATS] },
    )
  }
  const outArg = typeof args.out === 'string' ? args.out : ''
  if (!outArg) return fail('scrub', EXIT_CODES.usage, 'missing_argument', 'out is required')

  const { buffer: scrubbed, stats } = await scrubOoxmlBuffer(buffer, format, {
    keepMetadata: args.keep_metadata === true,
  })
  const outPath = writeOutputChecked(outArg, scrubbed, args.force === true, ctx)
  return ok(
    'scrub',
    `Scrubbed ${stats.textNodesScrubbed} text node(s), ${stats.numericCellsScrubbed} numeric cell(s), and ${stats.metadataFieldsScrubbed} metadata field(s) -> ${basename(outPath)}`,
    {
      output_path: outPath,
      detail: { ...stats },
    },
  )
}

async function handleConvert(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome> {
  const { path, buffer } = readInputChecked(String(args.file), ctx)
  const srcExt = extname(path).toLowerCase()
  const rawTo = String(args.to ?? '').trim().toLowerCase().replace(/^\./, '')
  const outArg =
    typeof args.out === 'string' && args.out.trim()
      ? args.out
      : rawTo
        ? path.slice(0, path.length - srcExt.length) + `.${rawTo}`
        : ''
  const targetExt = rawTo || extname(outArg).toLowerCase().replace(/^\./, '')

  if (!targetExt || !outArg) {
    return fail('convert', EXIT_CODES.usage, 'missing_argument', 'Specify `to` or `out` with target extension.')
  }

  if (srcExt === '.csv' && targetExt === 'xlsx') {
    const rows = parseCsv(buffer.toString('utf8'))
    const built = await buildXlsxBuffer([{ name: 'Sheet1', rows }])
    const outPath = writeOutputChecked(outArg, built.buffer, args.force === true, ctx)
    return ok('convert', `Converted ${basename(path)} -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'csv', to: 'xlsx', row_count: rows.length },
    })
  }

  if (srcExt === '.xlsx' && targetExt === 'csv') {
    const wb = await readXlsxBuffer(buffer)
    const sheetName = typeof args.sheet === 'string' ? args.sheet : undefined
    const sheet = sheetName ? wb.sheets.find((s) => s.name === sheetName) : wb.sheets[0]
    if (!sheet) return fail('convert', EXIT_CODES.usage, 'sheet_not_found', 'Worksheet not found.')
    const cellMap = new Map(sheet.cells.map((c) => [`${c.row}:${c.col}`, c.value]))
    const rows: ScalarCell[][] = []
    for (let r = 0; r < sheet.maxRow; r++) {
      const row: ScalarCell[] = []
      for (let c = 0; c < sheet.maxCol; c++) row.push(cellMap.get(`${r}:${c}`) ?? '')
      rows.push(row)
    }
    const outPath = writeOutputChecked(outArg, formatCsv(rows), args.force === true, ctx)
    return ok('convert', `Converted ${basename(path)} [${sheet.name}] -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'xlsx', to: 'csv', sheet: sheet.name, row_count: rows.length },
    })
  }

  if (srcExt === '.docx' && (targetExt === 'md' || targetExt === 'html')) {
    const doc = await readDocxBuffer(buffer)
    const content =
      targetExt === 'md'
        ? doc.blocks
            .map((b) => {
              if (b.type === 'heading') return `${'#'.repeat(b.level ?? 1)} ${b.text}`
              if (b.type === 'listItem') return `- ${b.text}`
              if (b.type === 'table' && b.rows?.length) {
                const header = `| ${b.rows[0]!.join(' | ')} |`
                const sep = `| ${b.rows[0]!.map(() => '---').join(' | ')} |`
                const rest = b.rows.slice(1).map((r) => `| ${r.join(' | ')} |`)
                return [header, sep, ...rest].join('\n')
              }
              return b.text
            })
            .join('\n\n')
        : `<!doctype html><html><body>\n${doc.blocks
            .map((b) => {
              if (b.type === 'heading') return `<h${b.level ?? 1}>${escapeHtml(b.text)}</h${b.level ?? 1}>`
              if (b.type === 'listItem') return `<li>${escapeHtml(b.text)}</li>`
              return `<p>${escapeHtml(b.text)}</p>`
            })
            .join('\n')}\n</body></html>`
    const outPath = writeOutputChecked(outArg, content, args.force === true, ctx)
    return ok('convert', `Converted ${basename(path)} -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'docx', to: targetExt, block_count: doc.blocks.length },
    })
  }

  if (srcExt === '.md' && targetExt === 'docx') {
    const built = await buildDocxBuffer({ markdown: buffer.toString('utf8') })
    const outPath = writeOutputChecked(outArg, built.buffer, args.force === true, ctx)
    return ok('convert', `Converted ${basename(path)} -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'md', to: 'docx', block_count: built.blockCount },
    })
  }

  if (srcExt === '.md' && targetExt === 'html') {
    const lines = buffer.toString('utf8').split(/\r?\n/)
    const htmlBody = lines
      .map((line) => {
        const h = /^(#{1,6})\s+(.+)$/.exec(line.trim())
        if (h) return `<h${h[1]!.length}>${escapeHtml(h[2]!)}</h${h[1]!.length}>`
        return line.trim() ? `<p>${escapeHtml(line.trim())}</p>` : ''
      })
      .filter(Boolean)
      .join('\n')
    const outPath = writeOutputChecked(
      outArg,
      `<!doctype html><html><body>\n${htmlBody}\n</body></html>`,
      args.force === true,
      ctx,
    )
    return ok('convert', `Converted ${basename(path)} -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'md', to: 'html' },
    })
  }

  if (srcExt === '.pptx' && targetExt === 'md') {
    const deck = await readPptxBuffer(buffer, 'px')
    const md = deck.slides
      .map(
        (s) =>
          `## Slide ${s.index + 1}: ${s.title}\n\n${s.elements
            .map((e) => e.text.trim())
            .filter(Boolean)
            .join('\n\n')}`,
      )
      .join('\n\n---\n\n')
    const outPath = writeOutputChecked(outArg, md, args.force === true, ctx)
    return ok('convert', `Converted ${basename(path)} -> ${basename(outPath)}`, {
      output_path: outPath,
      detail: { from: 'pptx', to: 'md', slide_count: deck.slides.length },
    })
  }

  return fail(
    'convert',
    EXIT_CODES.unavailable,
    'cli_required',
    `Conversion route ${srcExt} -> .${targetExt} requires the local NidoOffice CLI engine.`,
    `Install NidoOffice from ${INSTALL_URL} or set NIDOOFFICE_CLI.`,
  )
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}
