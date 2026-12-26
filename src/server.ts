import { isAbsolute, resolve } from 'node:path'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import { z } from 'zod'
import {
  createExecutionContext,
  dispatchSubcommand,
  dispatchTool,
  disposeExecutionContext,
} from './engine/dispatcher.js'
import { buildStandaloneSchemaOutcome, SCHEMA_RESOURCE_DOMAINS } from './engine/schema.js'
import { GUIDE_RESOURCES } from './guides/embedded.js'
import {
  buildZodShape,
  CATALOG_TOOLS,
  compileCliInvocation,
  type CatalogToolDef,
} from './tools/catalog.js'
import { DECK_TOOLS, runDeckToolSafe } from './tools/deck.js'
import { formatToolResult } from './tools/result.js'
import { runSpaceTool, SPACE_TOOLS } from './tools/space.js'
import {
  assignDefaultHttpOutput,
  materializeHttpInputs,
  remoteInputError,
} from './transport/remote.js'
import {
  PREVIEW_APP_HTML,
  PREVIEW_APP_MIME,
  PREVIEW_APP_URI,
  PREVIEW_UI_TOOLS,
} from './ui/preview-app.js'
import {
  SERVER_NAME,
  SERVER_VERSION,
  type ExecutionContext,
  type ServerOptions,
  type ToolOutcome,
} from './types.js'

const MUTATING_REVISION_TOOLS = new Set([
  'docs_apply',
  'sheet_apply',
  'sheet_recalc',
  'slides_apply',
  'slides_replace',
  'pdf_compress',
])

const CORE_ABOUT =
  'NidoOffice MCP Server: local-first creation, inspection, auditing, mail-merge, conversion, editing, and rendering for Office documents (docx, xlsx, pptx, pdf, md, html, csv). Runs directly in pure Node.js for core OOXML/text operations and unlocks full native editing, Rust spreadsheet evaluation, PDFium, layout rendering, and desktop integration when the local NidoOffice CLI is installed.'

const WORKFLOW_NOTES = [
  'Editing workflow: inspect the target file with *_read first (noting detail.revision), consult guide (or nidooffice://guide/* resources) for op syntax, then call *_apply (optionally passing expected_revision to prevent overwriting concurrent edits). Always verify results with *_check / slides_audit and render / slides_render when visual inspection is available.',
  'Local Spaces: inside a .nido/ Space, source/archive/template/.nido paths are write-protected at the server boundary; inspect roles, SHA-256 lineage freshness, and checklist status with space_inspect, space_lineage, and space_checklist. Use scrub to anonymize sensitive Office files offline.',
  'Presentations: use create_pptx for concise decks (<= 5 slides); use the staged pipeline (deck_start -> deck_page per slide -> deck_build -> slides_audit / slides_render -> deck_replace) for longer or design-sensitive decks.',
]

export function buildServerInstructions(ctx: ExecutionContext): string {
  if (ctx.mode === 'http') {
    const base = (ctx.baseUrl ?? '').replace(/\/$/, '')
    return [
      CORE_ABOUT,
      `HTTP mode: upload files with PUT ${base}/files/<name> and pass the returned URL wherever a tool takes a file path. Omit \`out\` to receive download URLs and embedded resources in tool results.`,
      ...WORKFLOW_NOTES,
    ].join('\n')
  }
  return [
    CORE_ABOUT,
    'Paths may be absolute or relative to the server working directory. All document tools execute locally; only the optional search, image, and media tools contact external providers.',
    ...WORKFLOW_NOTES,
  ].join('\n')
}

async function executeCatalogTool(
  tool: CatalogToolDef,
  rawArgs: Record<string, unknown>,
  ctx: ExecutionContext,
): Promise<{ outcome: ToolOutcome; filePath?: string }> {
  const args = { ...rawArgs }
  const expectedRevision =
    typeof args.expected_revision === 'string' ? args.expected_revision : undefined
  delete args.expected_revision

  if (ctx.mode === 'http') {
    try {
      await materializeHttpInputs(tool, args, ctx)
    } catch (err) {
      return { outcome: remoteInputError(tool, err) }
    }
    assignDefaultHttpOutput(tool, args, ctx)
  }

  const compiled = compileCliInvocation(tool, args)
  const targetFile = typeof args.file === 'string' ? args.file : undefined
  const outcome = await dispatchTool(
    {
      toolName: tool.name,
      args,
      argv: compiled.argv,
      inline: compiled.inline,
      readPaths: compiled.readPaths,
      writePaths: args.dry_run === true ? [] : compiled.writePaths,
      targetFile,
      expectedRevision: MUTATING_REVISION_TOOLS.has(tool.name) ? expectedRevision : undefined,
    },
    ctx,
  )
  const rawDisplayPath =
    (outcome.ok && typeof outcome.ok.output_path === 'string' ? outcome.ok.output_path : undefined) ??
    targetFile
  const filePath = rawDisplayPath
    ? isAbsolute(rawDisplayPath)
      ? rawDisplayPath
      : resolve(ctx.cwd, rawDisplayPath)
    : undefined
  return { outcome, filePath }
}

/**
 * Instantiates the complete NidoOffice MCP server with all 41 tools
 * (39 in HTTP mode), 11 resources (5 guide resources, 5 JSON Schema resources,
 * and 1 offline MCP App preview at `ui://nidooffice/preview.html`), and
 * 3 workflow prompts.
 */
export function createNidoOfficeMcpServer(ctx: ExecutionContext): McpServer {
  const server = new McpServer(
    { name: SERVER_NAME, version: SERVER_VERSION },
    { instructions: buildServerInstructions(ctx) },
  )

  for (const tool of CATALOG_TOOLS) {
    if (ctx.mode === 'http' && tool.localOnly) continue
    const shape = buildZodShape(tool, ctx.mode)
    if (MUTATING_REVISION_TOOLS.has(tool.name)) {
      shape.expected_revision = z
        .string()
        .optional()
        .describe('SHA-256 revision from prior read; aborts with revision_conflict if changed')
    }
    const uiMeta = PREVIEW_UI_TOOLS.has(tool.name)
      ? { _meta: { ui: { resourceUri: PREVIEW_APP_URI } } }
      : {}
    server.registerTool(
      tool.name,
      {
        description: tool.description,
        inputSchema: shape,
        annotations: tool.annotations,
        ...uiMeta,
      },
      async (args) => {
        const { outcome, filePath } = await executeCatalogTool(
          tool,
          args as Record<string, unknown>,
          ctx,
        )
        return formatToolResult(outcome, {
          toolName: tool.name,
          filePath,
          images: tool.images,
          plainText: tool.plainText,
          ctx,
        })
      },
    )
  }

  for (const deckTool of DECK_TOOLS) {
    server.registerTool(
      deckTool.name,
      {
        description: deckTool.description,
        inputSchema: deckTool.shape,
        annotations: deckTool.annotations,
      },
      async (args) => {
        const outcome = await runDeckToolSafe(deckTool, args as Record<string, unknown>, ctx)
        return formatToolResult(outcome, { toolName: deckTool.name, ctx })
      },
    )
  }

  for (const spaceTool of SPACE_TOOLS) {
    server.registerTool(
      spaceTool.name,
      {
        description: spaceTool.description,
        inputSchema: spaceTool.shape,
        annotations: spaceTool.annotations,
        _meta: { ui: { resourceUri: PREVIEW_APP_URI } },
      },
      async (args) => {
        const outcome = runSpaceTool(spaceTool, args as Record<string, unknown>, ctx)
        const folderPath =
          outcome.ok && typeof outcome.ok.detail?.folder === 'string'
            ? outcome.ok.detail.folder
            : undefined
        return formatToolResult(outcome, {
          toolName: spaceTool.name,
          filePath: folderPath,
          ctx,
        })
      },
    )
  }

  server.registerResource(
    'NidoOffice Preview App',
    PREVIEW_APP_URI,
    {
      description: 'Offline interactive preview card for NidoOffice document and Space inspection results',
      mimeType: PREVIEW_APP_MIME,
      _meta: { ui: { prefersBorder: false } },
    },
    async (uri) => ({
      contents: [{ uri: uri.href, mimeType: PREVIEW_APP_MIME, text: PREVIEW_APP_HTML }],
    }),
  )

  for (const resource of GUIDE_RESOURCES) {
    server.registerResource(
      resource.name,
      resource.uri,
      { description: resource.description, mimeType: 'text/markdown' },
      async (uri) => {
        const argv = resource.topic
          ? ['guide', resource.domain, resource.topic]
          : ['guide', resource.domain]
        const outcome = await dispatchSubcommand(
          'guide',
          { domain: resource.domain, ...(resource.topic ? { topic: resource.topic } : {}) },
          argv,
          ctx,
        )
        const text = outcome.ok ? outcome.ok.summary : resource.content
        return {
          contents: [{ uri: uri.href, mimeType: 'text/markdown', text }],
        }
      },
    )
  }

  for (const domain of SCHEMA_RESOURCE_DOMAINS) {
    server.registerResource(
      `${domain} JSON Schema`,
      `nidooffice://schema/${domain}`,
      {
        description: `Machine-readable compact JSON Schema for ${domain} ops and MCP tools`,
        mimeType: 'application/json',
      },
      async (uri) => {
        const outcome = await dispatchSubcommand('schema', { domain }, ['schema', domain], ctx)
        const resolved = outcome.ok ? outcome : buildStandaloneSchemaOutcome({ domain }, ctx)
        const text = resolved.ok
          ? JSON.stringify(resolved.ok.detail ?? {}, null, 2)
          : JSON.stringify({ error: resolved.error.message })
        return {
          contents: [{ uri: uri.href, mimeType: 'application/json', text }],
        }
      },
    )
  }

  server.registerPrompt(
    'create-presentation',
    {
      description: 'Guide an AI agent through building a clean, audited multi-slide presentation using the staged deck workflow.',
      argsSchema: {
        topic: z.string().describe('presentation topic and audience'),
        slideCount: z.string().optional().describe('target slide count (e.g. "6")'),
        outputDir: z.string().optional().describe('working directory for deck files'),
      },
    },
    ({ topic, slideCount, outputDir }) => ({
      messages: [
        {
          role: 'user',
          content: {
            type: 'text',
            text: [
              `Build a structured presentation about: ${topic}`,
              slideCount ? `Target slide count: ${slideCount}` : '',
              outputDir ? `Working deck directory: ${outputDir}` : '',
              'Follow the staged NidoOffice MCP workflow:',
              '1. Read `nidooffice://guide/slides/design` and `nidooffice://guide/slides/spec`.',
              '2. Call `deck_start` with a cohesive #RRGGBB style sheet and outline.',
              '3. Author each slide in order using `deck_page` until all checks pass.',
              '4. Compile with `deck_build`, then inspect geometry with `slides_audit` (and `slides_render` if available).',
              '5. Fix any layout issue with `deck_replace`.',
            ]
              .filter(Boolean)
              .join('\n'),
          },
        },
      ],
    }),
  )

  server.registerPrompt(
    'audit-document',
    {
      description: 'Inspect and audit an Office document (.docx, .xlsx, or .pptx) for structural, formula, or layout defects.',
      argsSchema: {
        file: z.string().describe('path to the Office document to audit'),
      },
    },
    ({ file }) => ({
      messages: [
        {
          role: 'user',
          content: {
            type: 'text',
            text: [
              `Inspect and audit the document at: ${file}`,
              '1. Call `info` to verify document format and dimensions.',
              '2. Read structure with `docs_read`, `sheet_read`, or `slides_read`.',
              '3. Run the matching consistency auditor (`docs_check`, `sheet_check`, or `slides_audit`).',
              '4. Summarize every defect with exact block index, cell ref, or slide/element id and concrete fixes.',
            ].join('\n'),
          },
        },
      ],
    }),
  )

  server.registerPrompt(
    'fill-template',
    {
      description: 'Populate {{key}} placeholders in a DOCX, XLSX, or PPTX template safely with strict verification.',
      argsSchema: {
        template: z.string().describe('path to the template file'),
        out: z.string().describe('path for the merged output file'),
        dataJson: z.string().describe('JSON object of key/value replacements'),
      },
    },
    ({ template, out, dataJson }) => ({
      messages: [
        {
          role: 'user',
          content: {
            type: 'text',
            text: [
              `Fill template "${template}" -> "${out}" using the JSON data below:`,
              dataJson,
              '1. Call `info` on the template first.',
              '2. Call `merge` with `strict: true` to guarantee no placeholder is missed.',
              '3. Verify the resulting file with `info` and the matching `*_read` tool.',
            ].join('\n'),
          },
        },
      ],
    }),
  )

  return server
}

/**
 * Starts the NidoOffice MCP server over stdio and keeps running until the
 * client closes stdin/stdout.
 */
export async function serveStdio(opts: ServerOptions = {}): Promise<void> {
  const ctx = createExecutionContext({
    cwd: opts.cwd ?? process.cwd(),
    env: opts.env ?? process.env,
    log: opts.log ?? ((msg: string) => console.error(msg)),
    mode: 'stdio',
    engine: opts.engine,
    cliPath: opts.cliPath,
  })

  const transport = new StdioServerTransport()
  try {
    const server = createNidoOfficeMcpServer(ctx)
    await new Promise<void>((resolve, reject) => {
      server.server.onclose = () => resolve()
      server.connect(transport).catch(reject)
    })
  } finally {
    disposeExecutionContext(ctx)
  }
}
