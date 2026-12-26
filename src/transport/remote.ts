import { randomBytes } from 'node:crypto'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { basename, extname, join } from 'node:path'
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js'
import type { CatalogToolDef } from '../tools/catalog.js'
import { EXIT_CODES, type ExecutionContext, type JsonOk, type ToolOutcome } from '../types.js'
import { downloadRemoteInput, isHttpUrl, mimeTypeForPath } from './file-store.js'

const INLINE_BLOB_LIMIT_BYTES = 2 * 1024 * 1024
const REMOTE_URL_KEYS = new Set(['file', 'from', 'outline', 'original', 'revised'])

export async function materializeHttpInputs(
  tool: CatalogToolDef,
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): Promise<void> {
  const keys = [
    ...(tool.positionals ?? []).filter((p) => REMOTE_URL_KEYS.has(p.key)).map((p) => p.key),
    ...(tool.options ?? [])
      .filter((o) => o.kind === 'string' && REMOTE_URL_KEYS.has(o.option ?? o.key))
      .map((o) => o.key),
  ]

  for (const key of keys) {
    const val = args[key]
    if (!isHttpUrl(val)) continue
    args[key] =
      ctx.files?.resolveOwnUrl(val) ?? (await downloadRemoteInput(val, ctx.scratchDir))
  }
}

export function assignDefaultHttpOutput(
  tool: CatalogToolDef,
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): void {
  const hasOut = (tool.options ?? []).some((o) => o.key === 'out')
  if (!hasOut) return
  if (args.out !== undefined && args.out !== null && args.out !== '') return

  const suffix = randomBytes(4).toString('hex')
  if (tool.command === 'render' || tool.verb === 'render') {
    args.out = join(ctx.scratchDir, `render-${suffix}`)
    return
  }
  if (tool.command === 'create') {
    const typeIdx = tool.fixed?.indexOf('--type') ?? -1
    const ext = typeIdx >= 0 ? tool.fixed?.[typeIdx + 1] ?? 'docx' : 'docx'
    const stem =
      typeof args.from === 'string' ? basename(args.from, extname(args.from)) : 'document'
    args.out = join(ctx.scratchDir, `out-${suffix}`, `${stem || 'document'}.${ext}`)
    return
  }
  if ((tool.name === 'merge' || tool.name === 'scrub') && typeof args.file === 'string') {
    const ext = extname(args.file) || '.docx'
    args.out = join(
      ctx.scratchDir,
      `${tool.name === 'scrub' ? 'scrubbed' : 'merged'}-${suffix}${ext}`,
    )
    return
  }
  if (tool.name === 'docs_compare') {
    args.out = join(ctx.scratchDir, `redline-${suffix}.docx`)
  }
}

export function remoteInputError(tool: CatalogToolDef, err: unknown): ToolOutcome {
  return {
    error: {
      status: 'error',
      command: tool.command,
      code: EXIT_CODES.file,
      error: 'remote_input_error',
      message: err instanceof Error ? err.message : String(err),
      suggestion: 'Upload the file via PUT /files/<name> and pass the returned URL.',
    },
  }
}

export function attachHttpOutputs(
  ok: JsonOk,
  ctx: ExecutionContext,
): CallToolResult['content'] {
  if (!ctx.files || !ctx.baseUrl) return []
  const content: CallToolResult['content'] = []

  const previews = [
    ...((ok.detail?.files as unknown[] | undefined) ?? []),
    ...((ok.detail?.previews as unknown[] | undefined) ?? []),
  ].filter((item): item is { path?: string; url?: string } => Boolean(item) && typeof item === 'object')

  for (const item of previews) {
    if (item.path && isRegularFile(item.path)) {
      item.url = ctx.files.urlFor(ctx.files.expose(item.path), ctx.baseUrl)
    }
  }

  const outPath = ok.output_path
  if (!outPath || !isRegularFile(outPath)) return content

  const stored = ctx.files.expose(outPath)
  const url = ctx.files.urlFor(stored, ctx.baseUrl)
  ok.output_url = url

  const size = statSync(outPath).size
  const mimeType = mimeTypeForPath(outPath)
  if (size <= INLINE_BLOB_LIMIT_BYTES) {
    content.push({
      type: 'resource',
      resource: {
        uri: url,
        mimeType,
        blob: readFileSync(outPath).toString('base64'),
      },
    })
  } else {
    content.push({
      type: 'resource_link',
      uri: url,
      name: stored.name,
      mimeType,
    })
  }
  return content
}

function isRegularFile(filePath: string): boolean {
  return existsSync(filePath) && statSync(filePath).isFile()
}
