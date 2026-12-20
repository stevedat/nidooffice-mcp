import { existsSync, readFileSync } from 'node:fs'
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js'
import { attachHttpOutputs } from '../transport/remote.js'
import { buildPreviewStructuredContent, PREVIEW_UI_TOOLS } from '../ui/preview-app.js'
import type { ExecutionContext, JsonOk, ToolOutcome } from '../types.js'

const MAX_ATTACHED_IMAGES = 12
const MAX_IMAGE_TOTAL_BYTES = 6 * 1024 * 1024

interface ImageBlock {
  type: 'image'
  data: string
  mimeType: 'image/png'
}

export function formatToolResult(
  outcome: ToolOutcome,
  opts: {
    toolName?: string
    filePath?: string
    images?: boolean
    plainText?: boolean
    ctx: ExecutionContext
  },
): CallToolResult {
  if (outcome.error) {
    return {
      isError: true,
      content: [{ type: 'text', text: JSON.stringify(outcome.error) }],
    }
  }

  const ok = outcome.ok
  const remoteBlocks = opts.ctx.mode === 'http' ? attachHttpOutputs(ok, opts.ctx) : []
  const content: CallToolResult['content'] = []

  if (ok.status === 'partial') {
    content.push({ type: 'text', text: formatPartialHeader(ok) })
  }

  content.push({
    type: 'text',
    text: opts.plainText ? ok.summary : JSON.stringify(ok),
  })

  content.push(...remoteBlocks)

  let collectedImages: ImageBlock[] | undefined
  if (opts.images) {
    const { images, omitted } = collectPreviewImages(ok)
    collectedImages = images
    content.push(...images)
    if (omitted > 0) {
      content.push({
        type: 'text',
        text: `${omitted} additional rendered PNG(s) saved to disk were omitted to stay within the response size budget; render individual pages to inspect them.`,
      })
    }
  }

  const structuredContent =
    opts.toolName && PREVIEW_UI_TOOLS.has(opts.toolName)
      ? buildPreviewStructuredContent({
          toolName: opts.toolName,
          filePath: opts.filePath,
          revision: typeof ok.detail?.revision === 'string' ? ok.detail.revision : null,
          spaceRole: typeof ok.detail?.space_role === 'string' ? ok.detail.space_role : null,
          ok,
          images: collectedImages,
          canOpenDesktop: opts.ctx.mode === 'stdio',
        })
      : undefined

  return structuredContent ? { content, structuredContent } : { content }
}

function formatPartialHeader(ok: JsonOk): string {
  const batch = ok.detail?.batch as
    | { applied?: number; total?: number; failed?: number; skipped?: number }
    | undefined
  const failures = (ok.detail?.failures as Array<{ index?: number; op?: string; error?: string }> | undefined) ?? []
  const headline = batch
    ? `partial: ${batch.applied ?? 0} of ${batch.total ?? 0} ops applied, ${batch.failed ?? 0} failed${batch.skipped ? `, ${batch.skipped} skipped` : ''}`
    : `partial: ${ok.summary}`
  const details = failures.map((f) => `  op ${f.index ?? '?'} (${f.op ?? 'unknown'}): ${f.error ?? 'failed'}`)
  return [headline, ...details].join('\n')
}

function collectPreviewImages(ok: JsonOk): { images: ImageBlock[]; omitted: number } {
  const entries = [
    ...((ok.detail?.files as unknown[] | undefined) ?? []),
    ...((ok.detail?.previews as unknown[] | undefined) ?? []),
  ].filter(
    (item): item is { path: string } =>
      Boolean(item) && typeof item === 'object' && typeof (item as { path?: unknown }).path === 'string',
  )

  const images: ImageBlock[] = []
  let bytes = 0
  let omitted = 0

  for (const entry of entries) {
    if (!entry.path || !existsSync(entry.path)) continue
    if (images.length >= MAX_ATTACHED_IMAGES) {
      omitted++
      continue
    }
    const buf = readFileSync(entry.path)
    if (bytes + buf.byteLength > MAX_IMAGE_TOTAL_BYTES) {
      omitted++
      continue
    }
    bytes += buf.byteLength
    images.push({
      type: 'image',
      data: buf.toString('base64'),
      mimeType: 'image/png',
    })
  }

  return { images, omitted }
}
