import { createHash } from 'node:crypto'
import { z } from 'zod'
import { buildZodShape, CATALOG_TOOLS } from '../tools/catalog.js'
import { DECK_TOOLS } from '../tools/deck.js'
import { SPACE_TOOLS } from '../tools/space.js'
import { EXIT_CODES, type ExecutionContext, type ToolOutcome } from '../types.js'

export type SchemaDomain = 'docs' | 'sheets' | 'slides' | 'pdf' | 'space' | 'mcp'

export const SCHEMA_DOMAINS: readonly SchemaDomain[] = [
  'docs',
  'sheets',
  'slides',
  'pdf',
  'space',
  'mcp',
]

export const SCHEMA_RESOURCE_DOMAINS: readonly Exclude<SchemaDomain, 'mcp'>[] = [
  'docs',
  'sheets',
  'slides',
  'pdf',
  'space',
]

const DOMAIN_TOOL_FILTER: Record<Exclude<SchemaDomain, 'mcp'>, (name: string) => boolean> = {
  docs: (n) => n.startsWith('docs_') || n === 'create_docx',
  sheets: (n) => n.startsWith('sheet_') || n === 'create_xlsx',
  slides: (n) => n.startsWith('slides_') || n.startsWith('deck_') || n === 'create_pptx',
  pdf: (n) => n.startsWith('pdf_') || n === 'create_pdf' || n === 'render',
  space: (n) => n.startsWith('space_'),
}

interface ToolSchemaSummary {
  name: string
  description: string
  readOnly: boolean
  inputSchema: Record<string, unknown>
}

function canonical(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(canonical).join(',')}]`
  if (value && typeof value === 'object') {
    const entries = Object.entries(value as Record<string, unknown>).sort(([a], [b]) =>
      a.localeCompare(b),
    )
    return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`).join(',')}}`
  }
  return JSON.stringify(value) ?? 'null'
}

function fingerprint(value: unknown): string {
  return createHash('sha256').update(canonical(value)).digest('hex').slice(0, 12)
}

function sanitizeJsonSchema(node: unknown): Record<string, unknown> {
  if (!node || typeof node !== 'object' || Array.isArray(node)) return { type: 'object' }
  const out: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(node as Record<string, unknown>)) {
    if (k === '$schema' || k === 'additionalProperties' || v === undefined) continue
    if (k === 'const') {
      out.enum = [v]
      continue
    }
    if (k === 'properties' && v && typeof v === 'object' && !Array.isArray(v)) {
      out.properties = Object.fromEntries(
        Object.entries(v as Record<string, unknown>).map(([pk, pv]) => [pk, sanitizeJsonSchema(pv)]),
      )
      continue
    }
    if (k === 'items' && v && typeof v === 'object') {
      out.items = sanitizeJsonSchema(v)
      continue
    }
    if ((k === 'anyOf' || k === 'oneOf') && Array.isArray(v)) {
      out.anyOf = v.map((branch) => sanitizeJsonSchema(branch))
      continue
    }
    out[k] = v
  }
  if (out.enum) delete out.type
  return out
}

function shapeToJsonSchema(shape: Record<string, z.ZodTypeAny>): Record<string, unknown> {
  const raw = z.toJSONSchema(z.object(shape), {
    target: 'draft-2020-12',
    unrepresentable: 'any',
  })
  return sanitizeJsonSchema(raw)
}

function allToolSchemas(mode: 'stdio' | 'http'): ToolSchemaSummary[] {
  const catalog = CATALOG_TOOLS.filter((t) => !(mode === 'http' && t.localOnly)).map((t) => ({
    name: t.name,
    description: t.description,
    readOnly: t.annotations.readOnlyHint,
    inputSchema: shapeToJsonSchema(buildZodShape(t, mode)),
  }))
  const deck = DECK_TOOLS.map((t) => ({
    name: t.name,
    description: t.description,
    readOnly: t.annotations.readOnlyHint,
    inputSchema: shapeToJsonSchema(t.shape),
  }))
  const space = SPACE_TOOLS.map((t) => ({
    name: t.name,
    description: t.description,
    readOnly: t.annotations.readOnlyHint,
    inputSchema: shapeToJsonSchema(t.shape),
  }))
  return [...catalog, ...deck, ...space]
}

export function buildStandaloneSchemaOutcome(
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): ToolOutcome {
  const rawDomain = typeof args.domain === 'string' && args.domain.trim() ? args.domain.trim() : undefined
  const item = typeof args.item === 'string' && args.item.trim() ? args.item.trim() : undefined
  const fpOnly = args.fingerprint === true

  if (rawDomain && !(SCHEMA_DOMAINS as readonly string[]).includes(rawDomain)) {
    return {
      error: {
        status: 'error',
        command: 'schema',
        code: EXIT_CODES.usage,
        error: 'invalid_argument',
        message: `Unknown schema domain "${rawDomain}".`,
        suggestion: `Valid domains: ${SCHEMA_DOMAINS.join(', ')}.`,
      },
    }
  }

  const tools = allToolSchemas(ctx.mode)

  if (!rawDomain) {
    const domains = SCHEMA_DOMAINS.map((domain) => {
      const subset =
        domain === 'mcp' ? tools : tools.filter((t) => DOMAIN_TOOL_FILTER[domain](t.name))
      return {
        domain,
        fingerprint: fingerprint(subset),
        tool_count: subset.length,
        tools: subset.map((t) => t.name),
      }
    })
    if (fpOnly) {
      const fingerprints = Object.fromEntries(domains.map((d) => [d.domain, d.fingerprint]))
      return {
        ok: {
          status: 'ok',
          command: 'schema',
          engine: 'standalone',
          summary: domains.map((d) => `${d.domain} ${d.fingerprint}`).join('\n'),
          detail: { fingerprints },
        },
      }
    }
    return {
      ok: {
        status: 'ok',
        command: 'schema',
        engine: 'standalone',
        summary: `Available schema domains: ${SCHEMA_DOMAINS.join(', ')} (${tools.length} tools total)`,
        detail: { domains },
      },
    }
  }

  const domain = rawDomain as SchemaDomain
  const subset = domain === 'mcp' ? tools : tools.filter((t) => DOMAIN_TOOL_FILTER[domain](t.name))
  const fp = fingerprint(subset)

  if (fpOnly) {
    return {
      ok: {
        status: 'ok',
        command: 'schema',
        engine: 'standalone',
        summary: `${domain} ${fp}`,
        detail: { fingerprints: { [domain]: fp } },
      },
    }
  }

  if (!item) {
    return {
      ok: {
        status: 'ok',
        command: 'schema',
        engine: 'standalone',
        summary: `${domain} schema (${subset.length} tools, fingerprint ${fp})`,
        detail: {
          domain,
          fingerprint: fp,
          tool_count: subset.length,
          tools: subset,
        },
      },
    }
  }

  const found = subset.find((t) => t.name === item)
  if (!found) {
    return {
      error: {
        status: 'error',
        command: 'schema',
        code: EXIT_CODES.usage,
        error: 'invalid_argument',
        message: `Unknown tool "${item}" in schema domain "${domain}".`,
        suggestion: `Available tools in ${domain}: ${subset.map((t) => t.name).join(', ')}.`,
        detail: { tools: subset.map((t) => t.name) },
      },
    }
  }

  return {
    ok: {
      status: 'ok',
      command: 'schema',
      engine: 'standalone',
      summary: `${domain}.${found.name}`,
      detail: {
        domain,
        kind: 'tool',
        fingerprint: fp,
        tool: found.name,
        description: found.description,
        readOnly: found.readOnly,
        inputSchema: found.inputSchema,
      },
    },
  }
}
