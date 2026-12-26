import { z } from 'zod'
import type { InlineFile, TransportMode } from '../types.js'

export type ParamKind =
  | 'string'
  | 'boolean'
  | 'integer'
  | 'number'
  | 'inline-json-array'
  | 'inline-json-object'
  | 'inline-json-any'
  | 'inline-md'
  | 'inline-html'

export interface PositionalDef {
  key: string
  description: string
  optional?: boolean
  isPath?: 'read' | 'write'
}

export interface OptionParamDef {
  key: string
  option?: string
  kind: ParamKind
  description: string
  required?: boolean
  choices?: readonly [string, ...string[]]
  isPath?: 'read' | 'write'
}

export interface CatalogToolDef {
  name: string
  command: string
  verb?: string
  fixed?: string[]
  description: string
  positionals?: PositionalDef[]
  options?: OptionParamDef[]
  images?: boolean
  plainText?: boolean
  localOnly?: boolean
  annotations: {
    readOnlyHint: boolean
    destructiveHint: boolean
    idempotentHint: boolean
    openWorldHint: boolean
  }
}

export type ZodShape = Record<string, z.ZodTypeAny>

const REMOTE_URL_HINT =
  '; or an http(s) URL (such as one returned by PUT /files/<name>)'
const REMOTE_OUT_HINT =
  '; omit in HTTP mode to receive a download URL and inline resource'

const PATH_URL_OPTIONS = new Set(['file', 'from', 'outline'])

const SCALAR_SCHEMA = z.union([z.string(), z.number(), z.boolean(), z.null()])

const JSON_OBJECT_SCHEMA = z.record(z.string(), z.unknown())

const JSON_ARRAY_SCHEMA = z.array(z.unknown())

const XLSX_DATA_SCHEMA = z.union([
  z.array(z.array(SCALAR_SCHEMA)),
  z.object({
    sheets: z.array(
      z.object({
        name: z.string(),
        rows: z.array(z.array(SCALAR_SCHEMA)),
      }),
    ),
  }),
])

const CELL_PATCH_SCHEMA = z.array(
  z.object({
    cell: z.string().describe('A1 cell reference such as "B2"'),
    sheet: z.string().optional().describe('optional worksheet name'),
    value: SCALAR_SCHEMA.optional().describe('raw cell value'),
    formula: z.string().optional().describe('formula starting with "="'),
    style: JSON_OBJECT_SCHEMA.optional().describe('optional cell formatting properties'),
  }),
)

const OP_ARRAY_SCHEMA = z.array(
  z.object({ op: z.string().describe('operation name from guide') }).passthrough(),
)

export const CATALOG_TOOLS: readonly CatalogToolDef[] = [
  {
    name: 'info',
    command: 'info',
    description:
      'Inspect metadata and structure summary of a local document (docx, xlsx, pptx, pdf, md, html, csv): page/slide count, sheets, blocks, word count, and file size.',
    positionals: [{ key: 'file', description: 'path of the document to inspect', isPath: 'read' }],
    options: [
      { key: 'password', kind: 'string', description: 'password for an encrypted PDF' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'convert',
    command: 'convert',
    description:
      'Convert a document to another format (docx, xlsx, pptx, pdf, md, html, csv). Output defaults to the input path with the new extension.',
    positionals: [{ key: 'file', description: 'path of the source document', isPath: 'read' }],
    options: [
      {
        key: 'to',
        kind: 'string',
        description: 'target format extension (e.g. pdf, docx, xlsx, pptx, md, html, csv)',
      },
      { key: 'out', kind: 'string', description: 'output file path', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
      { key: 'password', kind: 'string', description: 'password for an encrypted PDF' },
      { key: 'sheet', kind: 'string', description: 'worksheet name when exporting xlsx to csv' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'create_docx',
    command: 'create',
    fixed: ['--type', 'docx'],
    description:
      'Create a new Word (.docx) document from Markdown (headings, lists, tables, inline emphasis), restricted HTML, or an existing .md/.html file. Provide exactly one of markdown, html, or from.',
    options: [
      {
        key: 'markdown',
        option: 'from',
        kind: 'inline-md',
        description: 'document content as Markdown text',
      },
      {
        key: 'html',
        option: 'from',
        kind: 'inline-html',
        description: 'document content as an HTML fragment',
      },
      {
        key: 'from',
        kind: 'string',
        description: 'path of an existing .md or .html file to build from',
        isPath: 'read',
      },
      {
        key: 'out',
        kind: 'string',
        description: 'output .docx path (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'create_xlsx',
    command: 'create',
    fixed: ['--type', 'xlsx'],
    description:
      'Create a new Excel (.xlsx) workbook from a 2-D array of values, { "sheets": [{ "name", "rows" }] }, or an existing .csv/.json file. Strings starting with "=" are written as formulas.',
    options: [
      {
        key: 'data',
        option: 'from',
        kind: 'inline-json-any',
        description: 'rows as a 2-D array, or { "sheets": [{ "name", "rows" }] }',
      },
      {
        key: 'from',
        kind: 'string',
        description: 'path of an existing .csv or .json file to build from',
        isPath: 'read',
      },
      {
        key: 'header',
        kind: 'boolean',
        description: 'treat row 1 of each sheet as a bold frozen header with AutoFilter',
      },
      {
        key: 'decimal',
        kind: 'string',
        description: 'decimal separator in CSV input (default "."); "," treats "." as thousands',
      },
      {
        key: 'out',
        kind: 'string',
        description: 'output .xlsx path (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'create_pdf',
    command: 'create',
    fixed: ['--type', 'pdf'],
    description:
      'Print a document (md, html, docx, xlsx, pptx) to a new PDF using the local NidoOffice layout renderer.',
    options: [
      {
        key: 'from',
        kind: 'string',
        description: 'path of the source document to print',
        required: true,
        isPath: 'read',
      },
      {
        key: 'out',
        kind: 'string',
        description: 'output .pdf path (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'create_pptx',
    command: 'create',
    fixed: ['--type', 'pptx'],
    images: true,
    description:
      'Create a PowerPoint (.pptx) presentation from a deck spec object ({ "pages": [...] }), a spec directory produced by deck_* tools, or a slides ops array.',
    options: [
      {
        key: 'ops',
        kind: 'inline-json-array',
        description: 'JSON array of slides ops (see guide slides)',
      },
      {
        key: 'spec',
        kind: 'inline-json-object',
        description: 'deck spec object { "pages": [...] } (see guide slides spec)',
      },
      {
        key: 'spec_dir',
        option: 'spec',
        kind: 'string',
        description: 'directory of ordered one-page JSON spec files',
        isPath: 'read',
      },
      {
        key: 'outline',
        kind: 'string',
        description: 'outline.json file to validate pages against',
        isPath: 'read',
      },
      {
        key: 'out',
        kind: 'string',
        description: 'output .pptx path (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
      {
        key: 'render',
        kind: 'boolean',
        description: 'render PNG slide previews and return them as image blocks',
      },
      {
        key: 'audit',
        kind: 'boolean',
        description: 'run geometry layout audit after creation and include findings',
      },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'docs_read',
    command: 'docs',
    verb: 'read',
    description:
      'Read structure and text of a Word (.docx) document as 0-based blocks (headings, paragraphs, list items, tables) with optional comments, revisions, styles, headers/footers, and properties.',
    positionals: [{ key: 'file', description: 'path of the .docx document', isPath: 'read' }],
    options: [
      { key: 'range', kind: 'string', description: '0-based block range (e.g. "0-20" or "5")' },
      { key: 'html', kind: 'boolean', description: 'include restricted HTML representation of blocks' },
      { key: 'full', kind: 'boolean', description: 'return complete block text instead of previews' },
      { key: 'max_chars', option: 'max-chars', kind: 'integer', description: 'maximum preview characters per block (default 200)' },
      { key: 'comments', kind: 'boolean', description: 'include document comments' },
      { key: 'revisions', kind: 'boolean', description: 'include tracked changes / revisions' },
      { key: 'styles', kind: 'boolean', description: 'include document style definitions' },
      { key: 'header_footer', option: 'header-footer', kind: 'boolean', description: 'include header and footer text' },
      { key: 'sections', kind: 'boolean', description: 'include section page setup metadata' },
      { key: 'fields', kind: 'boolean', description: 'include Word fields (TOC, SEQ, REF, PAGE)' },
      { key: 'notes', kind: 'boolean', description: 'include footnotes and endnotes' },
      { key: 'properties', kind: 'boolean', description: 'include core/app/custom document properties' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'docs_apply',
    command: 'docs',
    verb: 'apply',
    description:
      'Apply an atomic batch of structured edit ops to an existing Word (.docx) document (consult guide docs or nidooffice://guide/docs first). Supports tracked changes and dry_run validation.',
    positionals: [{ key: 'file', description: 'path of the .docx document', isPath: 'write' }],
    options: [
      {
        key: 'ops',
        kind: 'inline-json-array',
        description: 'JSON array of Word edit ops (every entry with "op" and "target")',
        required: true,
      },
      { key: 'track', kind: 'boolean', description: 'record edits as Word tracked changes' },
      { key: 'author', kind: 'string', description: 'author name for tracked changes' },
      { key: 'dry_run', option: 'dry-run', kind: 'boolean', description: 'validate ops without writing to disk' },
      { key: 'best_effort', option: 'best-effort', kind: 'boolean', description: 'apply all valid ops and report failed ops as partial' },
      { key: 'stop_on_error', option: 'stop-on-error', kind: 'boolean', description: 'stop at the first failing op and write earlier ops' },
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open in editor' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'docs_check',
    command: 'docs',
    verb: 'check',
    description:
      'Audit a Word (.docx) document for consistency issues: empty headings, missing images, stale TOCs, broken references, and unevaluated fields.',
    positionals: [{ key: 'file', description: 'path of the .docx document', isPath: 'read' }],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'docs_compare',
    command: 'docs',
    verb: 'compare',
    description:
      'Compare two Word (.docx) documents (original vs revised) and write a redline .docx with tracked insertions and deletions.',
    positionals: [
      { key: 'original', description: 'path of the baseline .docx document', isPath: 'read' },
      { key: 'revised', description: 'path of the revised .docx document', isPath: 'read' },
    ],
    options: [
      { key: 'out', kind: 'string', description: 'output path for the redline .docx (required)', required: true, isPath: 'write' },
      { key: 'author', kind: 'string', description: 'author name recorded on tracked changes' },
      { key: 'date', kind: 'string', description: 'ISO timestamp recorded on tracked changes' },
      {
        key: 'granularity',
        kind: 'string',
        choices: ['word', 'char'],
        description: 'diff granularity for changed paragraphs: word (default) or char',
      },
      { key: 'ignore', kind: 'string', description: 'comma-separated differences to ignore (formatting, case, whitespace)' },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'merge',
    command: 'merge',
    description:
      'Fill {{key}} placeholders in a .docx, .pptx, or .xlsx template with values from a JSON object (nested objects flatten to dotted keys) and report used, unused, and unresolved keys.',
    positionals: [{ key: 'file', description: 'path of the template (.docx, .pptx, or .xlsx)', isPath: 'read' }],
    options: [
      {
        key: 'data',
        kind: 'inline-json-object',
        description: 'JSON object of replacement values (e.g. { "client": { "name": "Ada" } })',
        required: true,
      },
      {
        key: 'out',
        kind: 'string',
        description: 'output file path (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
      { key: 'strict', kind: 'boolean', description: 'fail with an error if any placeholder remains unresolved' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'scrub',
    command: 'scrub',
    description:
      'Anonymize text, non-formula numbers, and personal docProps metadata in a .docx, .xlsx, or .pptx offline while preserving exact XML structure, formulas, styles, and character/Vietnamese diacritic height classes.',
    positionals: [{ key: 'file', description: 'path of the .docx, .xlsx, or .pptx to anonymize', isPath: 'read' }],
    options: [
      {
        key: 'out',
        kind: 'string',
        description: 'output scrubbed file path (required)',
        required: true,
        isPath: 'write',
      },
      {
        key: 'keep_metadata',
        option: 'keep-metadata',
        kind: 'boolean',
        description: 'keep document properties and comment/revision author names intact',
      },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'pdf_read',
    command: 'pdf',
    verb: 'read',
    description:
      'Extract page-by-page text, page dimensions, encryption flag, and metadata from a local PDF.',
    positionals: [{ key: 'file', description: 'path of the .pdf document', isPath: 'read' }],
    options: [
      { key: 'page', kind: 'integer', description: 'only extract this 1-based page number' },
      { key: 'range', kind: 'string', description: '1-based page range (default: pages 1-20)' },
      { key: 'password', kind: 'string', description: 'password for an encrypted PDF' },
      { key: 'full', kind: 'boolean', description: 'read all pages without truncation' },
      { key: 'max_chars', option: 'max-chars', kind: 'integer', description: 'maximum characters per page (default 4000)' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'pdf_compress',
    command: 'pdf',
    verb: 'compress',
    description:
      'Compress a PDF locally by downsampling oversized images, re-encoding JPEG streams, and re-deflating content streams.',
    positionals: [{ key: 'file', description: 'path of the .pdf document', isPath: 'read' }],
    options: [
      { key: 'out', kind: 'string', description: 'output .pdf path', isPath: 'write' },
      { key: 'max_mb', option: 'max-mb', kind: 'number', description: 'target file size ceiling in megabytes' },
      { key: 'quality', kind: 'integer', description: 'JPEG compression quality (1-100)' },
      { key: 'max_dim', option: 'max-dim', kind: 'integer', description: 'maximum pixel dimension for embedded images' },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'sheet_read',
    command: 'sheet',
    verb: 'read',
    description:
      'Read cells, raw values, formulas, sheet list, and optional formats or statistics from an Excel (.xlsx) worksheet.',
    positionals: [{ key: 'file', description: 'path of the .xlsx workbook', isPath: 'read' }],
    options: [
      { key: 'sheet', kind: 'string', description: 'worksheet name (defaults to the first/active sheet)' },
      { key: 'range', kind: 'string', description: 'A1 cell range such as "A1:F30"' },
      { key: 'cols', kind: 'integer', description: 'maximum columns to return (default 100)' },
      { key: 'max_rows', option: 'max-rows', kind: 'integer', description: 'maximum rows to return (default 500)' },
      {
        key: 'where',
        kind: 'string',
        choices: ['formula', 'error', 'empty', 'number', 'text'],
        description: 'list only cells of one kind instead of a 2-D row grid',
      },
      { key: 'stats', kind: 'boolean', description: 'return sheet counts, used range, and sheet list only' },
      { key: 'formats', kind: 'boolean', description: 'include cell formatting, column widths, and row heights' },
      { key: 'notes', kind: 'boolean', description: 'list cell notes and threaded comments (sheet, A1 address, author, text)' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'sheet_apply',
    command: 'sheet',
    verb: 'apply',
    description:
      'Edit an Excel (.xlsx) workbook via structured cell patches (`cells`) or workbook DSL operations (`ops`). Provide exactly one of cells or ops.',
    positionals: [{ key: 'file', description: 'path of the .xlsx workbook', isPath: 'write' }],
    options: [
      { key: 'sheet', kind: 'string', description: 'target worksheet name' },
      {
        key: 'cells',
        kind: 'inline-json-array',
        description: 'JSON array of { "cell": "B2", "sheet"?, "value"? | "formula"?, "style"? }',
      },
      {
        key: 'ops',
        kind: 'inline-json-array',
        description: 'JSON array of workbook DSL ops (see guide sheets)',
      },
      { key: 'dry_run', option: 'dry-run', kind: 'boolean', description: 'validate without writing to disk' },
      { key: 'best_effort', option: 'best-effort', kind: 'boolean', description: 'apply valid ops and return partial failures' },
      { key: 'stop_on_error', option: 'stop-on-error', kind: 'boolean', description: 'stop at the first failing op and write earlier ops' },
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'sheet_check',
    command: 'sheet',
    verb: 'check',
    description:
      'Audit an Excel (.xlsx) workbook for formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A), unevaluated formulas, broken sheet/name references, and column width overflow.',
    positionals: [{ key: 'file', description: 'path of the .xlsx workbook', isPath: 'read' }],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'sheet_recalc',
    command: 'sheet',
    verb: 'recalc',
    description:
      'Recalculate every formula in an Excel (.xlsx) workbook using the local engine and write updated cached <v> values without altering formula text.',
    positionals: [{ key: 'file', description: 'path of the .xlsx workbook', isPath: 'write' }],
    options: [
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'sheet_links',
    command: 'sheet',
    verb: 'links',
    description:
      'Inspect, refresh (update=true), or break (break="1,2") external [n] workbook links in an Excel (.xlsx) workbook; read-only when neither update nor break is set.',
    positionals: [{ key: 'file', description: 'path of the .xlsx workbook', isPath: 'read' }],
    options: [
      { key: 'update', kind: 'boolean', description: 're-read reachable external workbooks and update cached formula values' },
      { key: 'break', kind: 'string', description: 'comma-separated 1-based link indices to replace with cached literals' },
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'slides_read',
    command: 'slides',
    verb: 'read',
    description:
      'Inspect a PowerPoint (.pptx) deck: slides (s_0..), elements (e_*) with text previews and box geometry, optional full text, speaker notes, review comments, and master layouts.',
    positionals: [{ key: 'file', description: 'path of the .pptx presentation', isPath: 'read' }],
    options: [
      { key: 'slide', kind: 'integer', description: 'only read this 0-based slide index' },
      { key: 'full', kind: 'boolean', description: 'return full text, tables, and speaker notes' },
      { key: 'layouts', kind: 'boolean', description: 'include slide master layout metadata' },
      { key: 'comments', kind: 'boolean', description: 'include slide review comments (slide, slideId, authorId, idx, author, date, text)' },
      { key: 'max_chars', option: 'max-chars', kind: 'integer', description: 'maximum preview characters per text box (default 300)' },
      {
        key: 'units',
        kind: 'string',
        choices: ['emu', 'pt', 'px', 'cm', 'in'],
        description: 'unit for element and slide dimensions (default emu; px at 96 dpi)',
      },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'slides_apply',
    command: 'slides',
    verb: 'apply',
    description:
      'Apply an atomic batch of PowerPoint edit ops (setText, addElement, addPicture, deleteElement, setTransform, addSlide, etc.; see guide slides).',
    positionals: [{ key: 'file', description: 'path of the .pptx presentation', isPath: 'write' }],
    options: [
      {
        key: 'ops',
        kind: 'inline-json-array',
        description: 'JSON array of slides ops targeting { "slide": <index|"s_n">, "el"?: "e_*" }',
        required: true,
      },
      { key: 'dry_run', option: 'dry-run', kind: 'boolean', description: 'validate without writing to disk' },
      { key: 'best_effort', option: 'best-effort', kind: 'boolean', description: 'apply valid ops and report failed ops as partial' },
      { key: 'stop_on_error', option: 'stop-on-error', kind: 'boolean', description: 'stop at the first failing op and write earlier ops' },
      {
        key: 'isolation',
        kind: 'string',
        choices: ['atomic', 'per_op'],
        description: 'batch isolation mode: atomic (default) or per_op',
      },
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'slides_audit',
    command: 'slides',
    verb: 'audit',
    description:
      'Run a geometric layout audit on a PowerPoint (.pptx) deck to detect out-of-bounds elements, overlapping text boxes, overflow, and distorted images.',
    positionals: [{ key: 'file', description: 'path of the .pptx presentation', isPath: 'read' }],
    options: [
      { key: 'slide', kind: 'integer', description: 'only audit this 0-based slide index' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'slides_render',
    command: 'slides',
    verb: 'render',
    images: true,
    description:
      'Render PowerPoint slides to PNG images in a directory and attach previews directly in the MCP response.',
    positionals: [{ key: 'file', description: 'path of the .pptx presentation', isPath: 'read' }],
    options: [
      {
        key: 'out',
        kind: 'string',
        description: 'output directory for PNG files (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'slide', kind: 'integer', description: 'only render this 0-based slide index' },
      { key: 'scale', kind: 'number', description: 'render scale factor (default 1 = 960x540 for 16:9)' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'slides_check',
    command: 'slides',
    verb: 'check',
    description:
      'Validate an outline.json file or a single-page spec JSON file against outline.json and style.md palette rules.',
    positionals: [{ key: 'file', description: 'path of outline.json or a page spec .json file', isPath: 'read' }],
    options: [
      { key: 'outline', kind: 'string', description: 'path to outline.json', isPath: 'read' },
      { key: 'page', kind: 'integer', description: '0-based outline page index to validate against' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'slides_replace',
    command: 'slides',
    verb: 'replace',
    description:
      'Rebuild one 0-based slide inside an existing .pptx presentation from a one-page spec JSON file while preserving all other slides.',
    positionals: [{ key: 'file', description: 'path of the .pptx presentation', isPath: 'write' }],
    options: [
      { key: 'slide', kind: 'integer', description: '0-based slide index to replace', required: true },
      { key: 'spec', kind: 'string', description: 'path to the one-page JSON spec file', required: true, isPath: 'read' },
      { key: 'outline', kind: 'string', description: 'optional outline.json path', isPath: 'read' },
      { key: 'out', kind: 'string', description: 'write to a new output path instead of editing in place', isPath: 'write' },
      { key: 'force', kind: 'boolean', description: 'overwrite existing output or write while file is open' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  {
    name: 'render',
    command: 'render',
    images: true,
    description:
      'Render pages of any document (docx, xlsx, pptx, pdf, md, html) to PNG images and attach visual previews in the MCP response.',
    positionals: [{ key: 'file', description: 'path of the document to render', isPath: 'read' }],
    options: [
      {
        key: 'out',
        kind: 'string',
        description: 'output directory for rendered PNGs (required)',
        required: true,
        isPath: 'write',
      },
      { key: 'page', kind: 'integer', description: 'only render this 1-based page number' },
      { key: 'scale', kind: 'number', description: 'pixels per PDF point (0 < scale <= 4, default 1)' },
      { key: 'el', kind: 'string', description: 'comma-separated element ids to crop separately' },
      { key: 'pad', kind: 'integer', description: 'crop padding in px around --el elements (default 16)' },
      { key: 'grid', kind: 'boolean', description: 'also generate a single contact sheet PNG' },
      { key: 'cols', kind: 'integer', description: 'columns per row in --grid contact sheet (default 4)' },
      { key: 'tile', kind: 'integer', description: 'tile width in px for --grid (default 320)' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'guide',
    command: 'guide',
    plainText: true,
    description:
      'Return the structured op reference and design workflow guide for docs, sheets, or slides (also exposed as nidooffice://guide/* MCP resources).',
    positionals: [
      { key: 'domain', description: 'target domain: docs | sheets | slides' },
      {
        key: 'topic',
        description: 'optional topic or op name (e.g. "design" or "spec" for slides)',
        optional: true,
      },
    ],
    options: [
      { key: 'index', kind: 'boolean', description: 'return compact op index listing only' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'schema',
    command: 'schema',
    description:
      'Return machine-readable JSON Schemas and SHA-256 fingerprints across op catalogs and MCP tools (docs, sheets, slides, pdf, space, mcp), compacted without $ref/const/type[]. Also available as nidooffice://schema/* resources.',
    positionals: [
      {
        key: 'domain',
        description: 'optional domain: docs | sheets | slides | pdf | space | mcp',
        optional: true,
      },
      {
        key: 'item',
        description: 'optional op or tool name within the selected domain',
        optional: true,
      },
    ],
    options: [
      { key: 'fingerprint', kind: 'boolean', description: 'return schema fingerprint(s) only' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'capabilities',
    command: 'capabilities',
    description:
      'Inspect runtime capabilities: standalone pure-TypeScript engine availability, local NidoOffice CLI detection, and configured optional cloud helpers.',
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'search',
    command: 'search',
    description:
      'Optional cloud helper: web search (or image search with images=true) via the provider configured in NidoOffice.',
    positionals: [{ key: 'query', description: 'search query string' }],
    options: [
      { key: 'images', kind: 'boolean', description: 'search images instead of web pages' },
      { key: 'max', kind: 'integer', description: 'maximum number of results (1-20)' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: true },
  },
  {
    name: 'image',
    command: 'image',
    description:
      'Optional cloud helper: generate or edit an image via the provider configured in NidoOffice and save it to disk.',
    positionals: [{ key: 'prompt', description: 'image generation prompt' }],
    options: [
      { key: 'out', kind: 'string', description: 'output image file path', isPath: 'write' },
      { key: 'aspect', kind: 'string', description: 'aspect ratio such as "16:9" or "1:1"' },
      { key: 'size', kind: 'string', description: 'target resolution such as "1024x1024"' },
      { key: 'ref', kind: 'string', description: 'reference image path for guided edits', isPath: 'read' },
      { key: 'model', kind: 'string', description: 'provider model identifier override' },
      { key: 'force', kind: 'boolean', description: 'overwrite an existing output file' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
  },
  {
    name: 'media',
    command: 'media',
    description:
      'Optional cloud helper: describe or answer questions about an image, audio, or video file via the provider configured in NidoOffice.',
    positionals: [{ key: 'source', description: 'local file path or URL of the media asset' }],
    options: [
      { key: 'ask', kind: 'string', description: 'specific question or extraction instruction' },
    ],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: true },
  },
  {
    name: 'open',
    command: 'open',
    localOnly: true,
    description:
      'Open a document in the local NidoOffice desktop application, optionally jumping to a specific slide, element, block, sheet range, or PDF page.',
    positionals: [{ key: 'file', description: 'path of the document to open', isPath: 'read' }],
    options: [
      { key: 'slide', kind: 'integer', description: '0-based slide index to navigate to' },
      { key: 'el', kind: 'string', description: 'element id (e_*) to highlight' },
      { key: 'block', kind: 'integer', description: '0-based Word block index' },
      { key: 'range', kind: 'string', description: 'Excel A1 range to select' },
      { key: 'sheet', kind: 'string', description: 'Excel worksheet name' },
      { key: 'page', kind: 'integer', description: '1-based PDF page number' },
    ],
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  {
    name: 'selection',
    command: 'selection',
    localOnly: true,
    description:
      'Inspect the user’s active GUI selection in an open NidoOffice editor tab (selected slide/element ids, Word block range, Excel range, or PDF page).',
    positionals: [{ key: 'file', description: 'path of the document currently open in NidoOffice', isPath: 'read' }],
    annotations: { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
]

export function buildZodShape(tool: CatalogToolDef, mode: TransportMode): ZodShape {
  const remote = mode === 'http'
  const shape: ZodShape = {}

  for (const pos of tool.positionals ?? []) {
    const desc =
      remote && PATH_URL_OPTIONS.has(pos.key)
        ? `${pos.description}${REMOTE_URL_HINT}`
        : pos.description
    const schema = z.string().describe(desc)
    shape[pos.key] = pos.optional ? schema.optional() : schema
  }

  for (const opt of tool.options ?? []) {
    let description = opt.description
    let required = opt.required === true

    if (remote && opt.key === 'out') {
      description = description.replace(/ \(required\)$/, '') + REMOTE_OUT_HINT
      required = false
    } else if (remote && opt.kind === 'string' && PATH_URL_OPTIONS.has(opt.option ?? opt.key)) {
      description += REMOTE_URL_HINT
    }

    const base = schemaForOption(tool.name, opt)
    const described = base.describe(description)
    shape[opt.key] = required ? described : described.optional()
  }

  return shape
}

function schemaForOption(toolName: string, opt: OptionParamDef): z.ZodTypeAny {
  if (opt.choices) return z.enum(opt.choices)
  if (toolName === 'create_xlsx' && opt.key === 'data') return XLSX_DATA_SCHEMA
  if (toolName === 'sheet_apply' && opt.key === 'cells') return CELL_PATCH_SCHEMA
  if (opt.key === 'ops') return OP_ARRAY_SCHEMA

  switch (opt.kind) {
    case 'boolean':
      return z.boolean()
    case 'integer':
      return z.number().int().nonnegative()
    case 'number':
      return z.number()
    case 'inline-json-array':
      return JSON_ARRAY_SCHEMA
    case 'inline-json-object':
      return JSON_OBJECT_SCHEMA
    case 'inline-json-any':
      return z.union([JSON_ARRAY_SCHEMA, JSON_OBJECT_SCHEMA])
    default:
      return z.string()
  }
}

export interface CompiledCliInvocation {
  argv: string[]
  inline: InlineFile[]
  readPaths: string[]
  writePaths: string[]
}

/**
 * Translates validated MCP tool arguments into a single `nidooffice <cmd>` CLI
 * invocation, plus inline scratch files and read/write path lists for security checks.
 */
export function compileCliInvocation(
  tool: CatalogToolDef,
  args: Record<string, unknown>,
): CompiledCliInvocation {
  const argv: string[] = [
    tool.command,
    ...(tool.verb ? [tool.verb] : []),
    ...(tool.fixed ?? []),
  ]
  const inline: InlineFile[] = []
  const readPaths: string[] = []
  const writePaths: string[] = []

  for (const pos of tool.positionals ?? []) {
    const val = args[pos.key]
    if (val === undefined || val === null || val === '') {
      if (!pos.optional) throw new Error(`Missing required argument "${pos.key}"`)
      continue
    }
    const str = String(val)
    argv.push(str)
    if (pos.isPath === 'read') readPaths.push(str)
    else if (pos.isPath === 'write') writePaths.push(str)
  }

  for (const opt of tool.options ?? []) {
    const val = args[opt.key]
    if (val === undefined || val === null) continue
    const flagName = opt.option ?? opt.key.replace(/_/g, '-')

    if (opt.kind === 'boolean') {
      if (val === true) argv.push(`--${flagName}`)
      continue
    }
    if (
      opt.kind === 'inline-json-array' ||
      opt.kind === 'inline-json-object' ||
      opt.kind === 'inline-json-any'
    ) {
      inline.push({ option: flagName, ext: '.json', text: JSON.stringify(val) })
      continue
    }
    if (opt.kind === 'inline-md' || opt.kind === 'inline-html') {
      inline.push({
        option: flagName,
        ext: opt.kind === 'inline-md' ? '.md' : '.html',
        text: String(val),
      })
      continue
    }

    const str = String(val)
    if (str.startsWith('--')) argv.push(`--${flagName}=${str}`)
    else argv.push(`--${flagName}`, str)

    if (opt.isPath === 'read') readPaths.push(str)
    else if (opt.isPath === 'write') writePaths.push(str)
  }

  return { argv, inline, readPaths, writePaths }
}
