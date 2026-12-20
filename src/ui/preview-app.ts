import { basename, extname } from 'node:path'
import type { JsonOk } from '../types.js'
import { PREVIEW_APP_HTML } from './preview-app.generated.js'

export const PREVIEW_APP_URI = 'ui://nidooffice/preview.html'
export const PREVIEW_APP_MIME = 'text/html;profile=mcp-app'
export { PREVIEW_APP_HTML }

/** Tools whose results render in the inline NidoOffice Preview MCP App. */
export const PREVIEW_UI_TOOLS = new Set([
  'info',
  'docs_read',
  'sheet_read',
  'slides_read',
  'pdf_read',
  'render',
  'slides_render',
  'space_inspect',
  'space_lineage',
  'space_checklist',
])

const MAX_EXCERPT_CHARS = 6000
const MAX_INLINE_PREVIEW_IMAGES = 4
const MAX_INLINE_IMAGE_BYTES = 450 * 1024

export interface PreviewImageInput {
  mimeType: string
  data: string
}

export interface PreviewStructuredContent extends Record<string, unknown> {
  tool: string
  title: string
  filePath?: string
  format?: string
  revision?: string | null
  spaceRole?: string | null
  summary: string
  metrics?: Array<{ label: string; value: string }>
  images?: Array<{ label: string; mimeType: string; data: string }>
  table?: { headers: string[]; rows: string[][] }
  excerpt?: string
  canOpenDesktop: boolean
}

export function buildPreviewStructuredContent(input: {
  toolName: string
  filePath?: string
  revision?: string | null
  spaceRole?: string | null
  ok: JsonOk
  images?: PreviewImageInput[]
  canOpenDesktop: boolean
}): PreviewStructuredContent {
  const { toolName, filePath, revision, spaceRole, ok, images, canOpenDesktop } = input
  const detail = ok.detail ?? {}
  const title = filePath
    ? basename(filePath)
    : typeof detail.name === 'string'
      ? detail.name
      : toolName
  const format = filePath ? extname(filePath).slice(1).toLowerCase() || undefined : undefined

  const payload: PreviewStructuredContent = {
    tool: toolName,
    title,
    ...(filePath ? { filePath } : {}),
    ...(format ? { format } : {}),
    ...(revision ? { revision } : {}),
    ...(spaceRole ? { spaceRole } : {}),
    summary: ok.summary,
    canOpenDesktop,
  }

  if (toolName === 'space_inspect') {
    const counts = detail.role_counts as Record<string, number> | undefined
    if (counts) {
      payload.metrics = [
        { label: 'Source (RO)', value: String(counts.source ?? 0) },
        { label: 'Template', value: String(counts.template ?? 0) },
        { label: 'Output', value: String(counts.output ?? 0) },
        { label: 'Archive (RO)', value: String(counts.archive ?? 0) },
      ]
    }
    const files = Array.isArray(detail.files)
      ? (detail.files as Array<{ rel_path: string; role: string; enabled: boolean }>)
      : []
    if (files.length > 0) {
      payload.table = {
        headers: ['Path', 'Role', 'AI Scope'],
        rows: files
          .slice(0, 40)
          .map((f) => [f.rel_path, f.role, f.enabled ? 'included' : 'excluded']),
      }
    }
    return payload
  }

  if (toolName === 'space_lineage') {
    const sum = detail.summary as Record<string, number> | undefined
    if (sum) {
      payload.metrics = [
        { label: 'Fresh', value: String(sum.fresh ?? 0) },
        { label: 'Modified', value: String(sum.modified ?? 0) },
        { label: 'Missing', value: String(sum.missing ?? 0) },
      ]
    }
    const entries = Array.isArray(detail.entries)
      ? (detail.entries as Array<{ rel_path: string; state: string; recorded_sha256: string }>)
      : []
    if (entries.length > 0) {
      payload.table = {
        headers: ['Path', 'State', 'SHA-256'],
        rows: entries
          .slice(0, 40)
          .map((e) => [e.rel_path, e.state, e.recorded_sha256.slice(0, 12)]),
      }
    }
    return payload
  }

  if (toolName === 'space_checklist') {
    payload.metrics = [
      { label: 'Total', value: String(detail.total ?? 0) },
      { label: 'OK', value: String(detail.ok_count ?? 0) },
      { label: 'Blocking', value: String(detail.blocking_count ?? 0) },
    ]
    const items = Array.isArray(detail.items)
      ? (detail.items as Array<{ requirement: string; status: string; blocking: boolean }>)
      : []
    if (items.length > 0) {
      payload.table = {
        headers: ['Requirement', 'Status', 'Blocking'],
        rows: items
          .slice(0, 40)
          .map((it) => [it.requirement, it.status, it.blocking ? 'yes' : 'no']),
      }
    }
    return payload
  }

  if (images && images.length > 0) {
    const attached: Array<{ label: string; mimeType: string; data: string }> = []
    let bytes = 0
    for (let i = 0; i < images.length && attached.length < MAX_INLINE_PREVIEW_IMAGES; i++) {
      const img = images[i]
      if (!img) continue
      const approxBytes = Math.ceil((img.data.length * 3) / 4)
      if (bytes + approxBytes > MAX_INLINE_IMAGE_BYTES) break
      bytes += approxBytes
      attached.push({ label: `Page ${i + 1}`, mimeType: img.mimeType, data: img.data })
    }
    if (attached.length > 0) payload.images = attached
  }

  const metrics: Array<{ label: string; value: string }> = []
  if (typeof detail.pages === 'number') metrics.push({ label: 'Pages', value: String(detail.pages) })
  if (typeof detail.slides === 'number') metrics.push({ label: 'Slides', value: String(detail.slides) })
  if (typeof detail.blocks === 'number') metrics.push({ label: 'Blocks', value: String(detail.blocks) })
  if (Array.isArray(detail.sheets)) {
    metrics.push({ label: 'Sheets', value: String(detail.sheets.length) })
  }
  if (metrics.length > 0) payload.metrics = metrics

  if (!payload.images) {
    const serialized = JSON.stringify(detail, null, 2)
    if (serialized && serialized !== '{}') {
      payload.excerpt =
        serialized.length > MAX_EXCERPT_CHARS
          ? `${serialized.slice(0, MAX_EXCERPT_CHARS)}\n... (truncated)`
          : serialized
    }
  }

  return payload
}
