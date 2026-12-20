import { existsSync, statSync } from 'node:fs'
import { z } from 'zod'
import { inspectLocalSpace, inspectSpaceLineage, readSpaceChecklist } from '@nido/space'
import {
  assertPathAllowed,
  canonicalPath,
  parseAllowedRoots,
  PathBoundaryError,
} from '../security.js'
import { EXIT_CODES, type ExecutionContext, type JsonError, type ToolOutcome } from '../types.js'

export interface SpaceToolDef {
  name: string
  description: string
  shape: Record<string, z.ZodTypeAny>
  annotations: {
    readOnlyHint: true
    destructiveHint: false
    idempotentHint: true
    openWorldHint: false
  }
  run: (args: Record<string, unknown>, ctx: ExecutionContext) => ToolOutcome
}

function resolveSpaceFolder(
  raw: unknown,
  ctx: ExecutionContext,
): { folder: string; approvedRoots: string[] } {
  const input = typeof raw === 'string' && raw.trim() ? raw.trim() : ctx.cwd
  const abs = assertPathAllowed(input, ctx.cwd, ctx.env, 'read')
  if (!existsSync(abs) || !statSync(abs).isDirectory()) {
    throw new Error(`Space folder not found: ${abs}`)
  }
  const roots = parseAllowedRoots(ctx.env)
  const realFolder = canonicalPath(abs)
  return {
    folder: realFolder,
    approvedRoots: roots && roots.length > 0 ? roots : [realFolder],
  }
}

function spaceError(toolName: string, err: unknown): JsonError {
  if (err instanceof PathBoundaryError) {
    return {
      status: 'error',
      command: toolName,
      code: EXIT_CODES.file,
      error: err.code,
      message: err.message,
    }
  }
  return {
    status: 'error',
    command: toolName,
    code: EXIT_CODES.file,
    error: 'file_not_found',
    message: err instanceof Error ? err.message : String(err),
  }
}

export const SPACE_TOOLS: SpaceToolDef[] = [
  {
    name: 'space_inspect',
    description:
      'Inspect a .nido/ Local Space folder (roles, folder rules, guide, checklist counts, write boundaries). Read-only.',
    shape: {
      folder: z.string().optional().describe('Space folder path (default: working directory)'),
    },
    annotations: {
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: false,
    },
    run: (args, ctx) => {
      try {
        const { folder, approvedRoots } = resolveSpaceFolder(args.folder, ctx)
        const snap = inspectLocalSpace(folder, approvedRoots)
        const roleCounts = { source: 0, template: 0, output: 0, archive: 0 }
        for (const f of snap.files) roleCounts[f.role]++
        return {
          ok: {
            status: 'ok',
            command: 'space_inspect',
            engine: 'standalone',
            summary: snap.hasManifest
              ? `Space "${snap.name}" (${snap.preset ?? 'custom'}): ${snap.files.length} files (${roleCounts.source} source, ${roleCounts.template} template, ${roleCounts.output} output, ${roleCounts.archive} archive)`
              : `Folder "${snap.name}" is not initialized as a .nido/ Space (${snap.files.length} files)`,
            detail: {
              folder: snap.folderPath,
              initialized: snap.hasManifest,
              name: snap.name,
              preset: snap.preset ?? null,
              role_counts: roleCounts,
              folder_rules: snap.folderRules,
              default_skills: snap.defaultSkills,
              has_guide: Boolean(snap.guideText),
              guide_preview: snap.guideText ? snap.guideText.slice(0, 1200) : null,
              checklist_count: snap.checklistCount,
              blocking_count: snap.blockingCount,
              ...(snap.manifestWarning ? { warning: snap.manifestWarning } : {}),
              files: snap.files.slice(0, 200).map((f) => ({
                rel_path: f.relPath,
                role: f.role,
                enabled: f.enabled,
                size_bytes: f.sizeBytes,
              })),
            },
          },
        }
      } catch (err) {
        return { error: spaceError('space_inspect', err) }
      }
    },
  },
  {
    name: 'space_lineage',
    description:
      'Verify SHA-256 freshness of source and template files in a .nido/ Local Space (fresh, modified, missing). Read-only.',
    shape: {
      folder: z.string().optional().describe('Space folder path (default: working directory)'),
    },
    annotations: {
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: false,
    },
    run: (args, ctx) => {
      try {
        const { folder, approvedRoots } = resolveSpaceFolder(args.folder, ctx)
        const report = inspectSpaceLineage(folder, approvedRoots)
        return {
          ok: {
            status: 'ok',
            command: 'space_lineage',
            engine: 'standalone',
            summary: report.hasLineage
              ? `Lineage: ${report.summary.fresh} fresh, ${report.summary.modified} modified, ${report.summary.missing} missing`
              : 'No .nido/lineage.json snapshot recorded yet for this Space',
            detail: {
              folder,
              recorded: report.hasLineage,
              recorded_at: report.updatedAt || null,
              ...(report.warning ? { warning: report.warning } : {}),
              summary: report.summary,
              entries: report.entries.slice(0, 200).map((e) => ({
                rel_path: e.relPath,
                state: e.state,
                recorded_sha256: e.sha256,
                current_sha256: e.currentSha256 ?? null,
                size_bytes: e.sizeBytes,
              })),
            },
          },
        }
      } catch (err) {
        return { error: spaceError('space_lineage', err) }
      }
    },
  },
  {
    name: 'space_checklist',
    description:
      'Read .nido/checklist.json verification items and open blocking counts for a .nido/ Local Space. Read-only.',
    shape: {
      folder: z.string().optional().describe('Space folder path (default: working directory)'),
    },
    annotations: {
      readOnlyHint: true,
      destructiveHint: false,
      idempotentHint: true,
      openWorldHint: false,
    },
    run: (args, ctx) => {
      try {
        const { folder } = resolveSpaceFolder(args.folder, ctx)
        const { checklist, hasChecklist, warning } = readSpaceChecklist(folder)
        const blockingCount = checklist.items.filter((i) => i.blocking && i.status !== 'ok').length
        const okCount = checklist.items.filter((i) => i.status === 'ok').length
        return {
          ok: {
            status: 'ok',
            command: 'space_checklist',
            engine: 'standalone',
            summary: hasChecklist
              ? `Checklist: ${checklist.items.length} item(s) (${okCount} ok, ${blockingCount} blocking)`
              : 'No .nido/checklist.json recorded yet for this Space',
            detail: {
              folder,
              recorded: hasChecklist,
              title: checklist.title ?? null,
              updated_at: checklist.updatedAt || null,
              ...(warning ? { warning } : {}),
              total: checklist.items.length,
              ok_count: okCount,
              blocking_count: blockingCount,
              items: checklist.items.slice(0, 200).map((it) => ({
                id: it.id,
                requirement: it.requirement,
                status: it.status,
                blocking: it.blocking,
                evidence_refs: it.evidenceRefs,
                draft_refs: it.draftRefs,
                note: it.note,
              })),
            },
          },
        }
      } catch (err) {
        return { error: spaceError('space_checklist', err) }
      }
    },
  },
]

export function runSpaceTool(
  tool: SpaceToolDef,
  args: Record<string, unknown>,
  ctx: ExecutionContext,
): ToolOutcome {
  return tool.run(args, ctx)
}
