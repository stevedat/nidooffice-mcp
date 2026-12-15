import {
  existsSync,
  mkdirSync,
  readFileSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { join } from 'node:path'
import { z } from 'zod'
import { dispatchSubcommand } from '../engine/dispatcher.js'
import { assertPathAllowed, PathBoundaryError } from '../security.js'
import { EXIT_CODES, type ExecutionContext, type ToolOutcome } from '../types.js'
import type { ZodShape } from './catalog.js'

export interface DeckToolDef {
  name: string
  description: string
  shape: ZodShape
  annotations: {
    readOnlyHint: boolean
    destructiveHint: boolean
    idempotentHint: boolean
    openWorldHint: boolean
  }
  run(args: Record<string, unknown>, ctx: ExecutionContext): Promise<ToolOutcome>
}

const JSON_OBJECT = z.record(z.string(), z.unknown())
const DIR_PARAM = z
  .string()
  .describe('deck working directory (created if missing); holds style.md, outline.json, pages/, and deck.pptx')

function deckError(
  error: string,
  message: string,
  code: number = EXIT_CODES.usage,
  detail?: Record<string, unknown>,
  suggestion?: string,
): ToolOutcome {
  return {
    error: {
      status: 'error',
      command: 'deck',
      code,
      error,
      message,
      ...(detail ? { detail } : {}),
      ...(suggestion ? { suggestion } : {}),
    },
  }
}

function pageFilePath(dir: string, index: number): string {
  return join(dir, 'pages', `${String(index + 1).padStart(2, '0')}.json`)
}

function readOutlineTitles(dir: string): string[] {
  try {
    const parsed = JSON.parse(readFileSync(join(dir, 'outline.json'), 'utf8')) as {
      pages?: Array<{ title?: string }>
    }
    return Array.isArray(parsed.pages)
      ? parsed.pages.map((p, i) => String(p?.title ?? `Slide ${i + 1}`))
      : []
  } catch {
    return []
  }
}

function findMissingPages(dir: string, total: number): number[] {
  const missing: number[] = []
  for (let i = 0; i < total; i++) {
    if (!existsSync(pageFilePath(dir, i))) missing.push(i)
  }
  return missing
}

async function validateAndCommitPage(
  dir: string,
  index: number,
  page: unknown,
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  const target = pageFilePath(dir, index)
  const pending = `${target}.pending`
  writeFileSync(pending, JSON.stringify(page, null, 2), 'utf8')
  try {
    const check = await dispatchSubcommand(
      'slides_check',
      { file: pending, page: index },
      ['slides', 'check', pending, '--page', String(index)],
      ctx,
    )
    if (check.ok) {
      renameSync(pending, target)
    }
    return check
  } finally {
    rmSync(pending, { force: true })
  }
}

export const DECK_TOOLS: readonly DeckToolDef[] = [
  {
    name: 'deck_start',
    description:
      'Stage 1 of the staged presentation workflow: write style.md and outline.json in `dir`, validate the outline, and return the design/spec guides plus capabilities in one call.',
    shape: {
      dir: DIR_PARAM,
      style: z
        .string()
        .describe('style.md content naming #RRGGBB hex palette colors, typography, and layout variants'),
      outline: JSON_OBJECT.describe(
        'outline object: { "core_hook", "pages": [{ "title", "type", "layout", "brief", "image_queries": [] }] }',
      ),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    async run(args, ctx) {
      const dir = assertPathAllowed(String(args.dir), ctx.cwd, ctx.env, 'write')
      mkdirSync(join(dir, 'pages'), { recursive: true })
      writeFileSync(join(dir, 'style.md'), String(args.style), 'utf8')
      const outlinePath = join(dir, 'outline.json')
      writeFileSync(outlinePath, JSON.stringify(args.outline, null, 2), 'utf8')

      const check = await dispatchSubcommand(
        'slides_check',
        { file: outlinePath },
        ['slides', 'check', outlinePath],
        ctx,
      )
      if (check.error) return check

      const [design, spec, caps] = await Promise.all([
        dispatchSubcommand('guide', { domain: 'slides', topic: 'design' }, ['guide', 'slides', 'design'], ctx),
        dispatchSubcommand('guide', { domain: 'slides', topic: 'spec' }, ['guide', 'slides', 'spec'], ctx),
        dispatchSubcommand('capabilities', {}, ['capabilities'], ctx),
      ])

      const titles = readOutlineTitles(dir)
      return {
        ok: {
          ...check.ok,
          detail: {
            ...check.ok.detail,
            deck: dir,
            pages: titles.map((title, index) => ({
              index,
              title,
              file: pageFilePath(dir, index),
            })),
            guides: {
              design: design.ok?.summary ?? null,
              spec: spec.ok?.summary ?? null,
            },
            capabilities: caps.ok?.detail ?? caps.error?.message ?? null,
            next: `Write page 0 ("${titles[0] ?? ''}") with deck_page, proceeding in outline order.`,
          },
        },
      }
    },
  },
  {
    name: 'deck_page',
    description:
      'Stage 2 of the staged presentation workflow: validate one page spec at 0-based `index` against outline.json and style.md before saving it to pages/NN.json. Enforces sequential outline order.',
    shape: {
      dir: DIR_PARAM,
      index: z.number().int().nonnegative().describe('0-based outline page index'),
      page: JSON_OBJECT.describe('one-page spec object { "title", "type", "layout", "elements": [...] }'),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    async run(args, ctx) {
      const dir = assertPathAllowed(String(args.dir), ctx.cwd, ctx.env, 'write')
      if (!existsSync(join(dir, 'outline.json'))) {
        return deckError('not_started', `No outline.json found in ${dir}`, EXIT_CODES.file, undefined, 'Call deck_start first.')
      }

      const titles = readOutlineTitles(dir)
      const index = Number(args.index)
      if (index < 0 || index >= titles.length) {
        return deckError('out_of_range', `Page index ${index} out of range (outline has ${titles.length} pages)`, EXIT_CODES.usage, {
          valid_range: [0, Math.max(0, titles.length - 1)],
        })
      }

      const missingBefore = findMissingPages(dir, titles.length)
      const nextRequired = missingBefore[0]
      if (nextRequired !== undefined && index > nextRequired) {
        return deckError(
          'invalid_order',
          `Page ${index} comes after missing page ${nextRequired}; pages must be written in outline order.`,
          EXIT_CODES.usage,
          { missing_pages: missingBefore },
          `Write page ${nextRequired} ("${titles[nextRequired] ?? ''}") first.`,
        )
      }

      const check = await validateAndCommitPage(dir, index, args.page, ctx)
      const missingAfter = findMissingPages(dir, titles.length)
      const progress = {
        deck: dir,
        page: index,
        file: pageFilePath(dir, index),
        missing_pages: missingAfter,
      }

      if (check.error) {
        return {
          error: {
            ...check.error,
            detail: { ...check.error.detail, ...progress, kept: false },
            suggestion:
              check.error.suggestion ?? 'Fix the reported issues and call deck_page again with the same index.',
          },
        }
      }

      const next = missingAfter.length
        ? `Write page ${missingAfter[0]} ("${titles[missingAfter[0]!] ?? ''}") with deck_page.`
        : 'All outline pages are written: compile the presentation with deck_build.'

      return {
        ok: {
          ...check.ok,
          detail: { ...check.ok.detail, ...progress, next },
        },
      }
    },
  },
  {
    name: 'deck_build',
    description:
      'Stage 3 of the staged presentation workflow: compile all validated pages in `dir` into a .pptx presentation (defaults to <dir>/deck.pptx).',
    shape: {
      dir: DIR_PARAM,
      out: z.string().optional().describe('output .pptx path (default: <dir>/deck.pptx)'),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    async run(args, ctx) {
      const dir = assertPathAllowed(String(args.dir), ctx.cwd, ctx.env, 'write')
      if (!existsSync(join(dir, 'outline.json'))) {
        return deckError('not_started', `No outline.json found in ${dir}`, EXIT_CODES.file, undefined, 'Call deck_start first.')
      }

      const titles = readOutlineTitles(dir)
      const missing = findMissingPages(dir, titles.length)
      if (missing.length > 0) {
        return deckError(
          'missing_pages',
          `Cannot build deck: pages [${missing.join(', ')}] have not been written yet.`,
          EXIT_CODES.usage,
          { missing_pages: missing },
          'Write missing pages with deck_page before calling deck_build.',
        )
      }

      const out = args.out
        ? assertPathAllowed(String(args.out), ctx.cwd, ctx.env, 'write')
        : join(dir, 'deck.pptx')
      const pagesDir = join(dir, 'pages')
      const outlinePath = join(dir, 'outline.json')
      const argv = [
        'create',
        '--type',
        'pptx',
        '--spec',
        pagesDir,
        '--outline',
        outlinePath,
        '--out',
        out,
      ]
      if (!args.out) argv.push('--force')

      const built = await dispatchSubcommand(
        'create_pptx',
        { spec_dir: pagesDir, outline: outlinePath, out, force: !args.out },
        argv,
        ctx,
      )
      if (built.error) return built

      return {
        ok: {
          ...built.ok,
          detail: {
            ...built.ok.detail,
            deck: dir,
            next: `Run slides_audit and slides_render on ${out} to verify layout; fix individual slides with deck_replace.`,
          },
        },
      }
    },
  },
  {
    name: 'deck_replace',
    description:
      'Fix round for the staged presentation workflow: validate a rewritten one-page spec and replace only that 0-based slide in the built .pptx deck.',
    shape: {
      dir: DIR_PARAM,
      index: z.number().int().nonnegative().describe('0-based slide index to rebuild'),
      page: JSON_OBJECT.describe('corrected one-page spec object'),
      pptx: z.string().optional().describe('path to built deck (default: <dir>/deck.pptx)'),
    },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    async run(args, ctx) {
      const dir = assertPathAllowed(String(args.dir), ctx.cwd, ctx.env, 'write')
      if (!existsSync(join(dir, 'outline.json'))) {
        return deckError('not_started', `No outline.json found in ${dir}`, EXIT_CODES.file, undefined, 'Call deck_start first.')
      }

      const titles = readOutlineTitles(dir)
      const index = Number(args.index)
      if (index < 0 || index >= titles.length) {
        return deckError('out_of_range', `Slide index ${index} out of range (outline has ${titles.length} pages).`)
      }

      const pptxPath = args.pptx
        ? assertPathAllowed(String(args.pptx), ctx.cwd, ctx.env, 'write')
        : join(dir, 'deck.pptx')
      if (!existsSync(pptxPath)) {
        return deckError('file_not_found', `No built presentation found at ${pptxPath}`, EXIT_CODES.file, undefined, 'Run deck_build first.')
      }

      const check = await validateAndCommitPage(dir, index, args.page, ctx)
      if (check.error) {
        return {
          error: {
            ...check.error,
            detail: { ...check.error.detail, kept: false },
          },
        }
      }

      const specPath = pageFilePath(dir, index)
      const replaced = await dispatchSubcommand(
        'slides_replace',
        { file: pptxPath, slide: index, spec: specPath, force: true },
        ['slides', 'replace', pptxPath, '--slide', String(index), '--spec', specPath, '--force'],
        ctx,
      )
      if (replaced.error) return replaced

      return {
        ok: {
          ...replaced.ok,
          detail: {
            ...replaced.ok.detail,
            check: check.ok.detail,
            next: `Run slides_audit or slides_render on ${pptxPath} (slide ${index}) to confirm.`,
          },
        },
      }
    },
  },
]

export async function runDeckToolSafe(
  tool: DeckToolDef,
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  try {
    return await tool.run(args, ctx)
  } catch (err) {
    if (err instanceof PathBoundaryError) {
      return deckError(err.code, err.message, EXIT_CODES.file)
    }
    return deckError(
      'deck_failed',
      err instanceof Error ? err.message : String(err),
      EXIT_CODES.conversion,
    )
  }
}
