import { randomBytes } from 'node:crypto'
import { mkdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { isAbsolute, join, resolve } from 'node:path'
import {
  assertExpectedRevision,
  assertPathAllowed,
  computeFileRevision,
  detectSpaceRole,
  PathBoundaryError,
  RevisionConflictError,
  SpaceWriteProtectedError,
} from '../security.js'
import {
  EXIT_CODES,
  type EngineMode,
  type ExecutionContext,
  type InlineFile,
  type ToolOutcome,
  type TransportMode,
} from '../types.js'
import { executeCliCommand, executeCliWithInline } from './cli-executor.js'
import { locateNidoOfficeCli } from './locator.js'
import { executeStandaloneTool } from './standalone.js'
import type { FileStore } from '../transport/file-store.js'

export function createExecutionContext(init: {
  cwd: string
  env: NodeJS.ProcessEnv
  log: (message: string) => void
  mode?: TransportMode
  engine?: EngineMode
  cliPath?: string
  files?: FileStore
  baseUrl?: string
  scratchDir?: string
}): ExecutionContext {
  const scratchDir =
    init.scratchDir ??
    join(tmpdir(), `nidooffice-mcp-${process.pid}-${randomBytes(4).toString('hex')}`)
  mkdirSync(scratchDir, { recursive: true })

  const envEngine = init.env.NIDOOFFICE_ENGINE?.trim().toLowerCase()
  const engine: EngineMode =
    init.engine ??
    (envEngine === 'cli' || envEngine === 'standalone' || envEngine === 'auto'
      ? envEngine
      : 'auto')

  return {
    cwd: init.cwd,
    env: init.env,
    log: init.log,
    scratchDir,
    mode: init.mode ?? 'stdio',
    engine,
    cliPath: init.cliPath,
    files: init.files,
    baseUrl: init.baseUrl,
  }
}

export function disposeExecutionContext(ctx: ExecutionContext): void {
  rmSync(ctx.scratchDir, { recursive: true, force: true })
}

export interface DispatchRequest {
  toolName: string
  args: Record<string, unknown>
  argv: string[]
  inline: InlineFile[]
  readPaths?: string[]
  writePaths?: string[]
  targetFile?: string
  expectedRevision?: string
}

function resolveMaybePath(raw: unknown, cwd: string): string | undefined {
  if (typeof raw !== 'string' || !raw.trim()) return undefined
  return isAbsolute(raw) ? raw : resolve(cwd, raw)
}

/**
 * Dispatches a tool invocation across the dual engine:
 * - Enforces path boundaries, `.nido/` Space write-protection, and optional `expected_revision`
 *   optimistic locking before touching disk or invoking the CLI.
 * - Uses the local `nidooffice` CLI engine when available (unless `engine === 'standalone'`).
 * - Falls back cleanly to the built-in pure-TypeScript engine when the CLI is absent.
 * - Attaches SHA-256 `revision` and `space_role` to successful results.
 */
export async function dispatchTool(
  req: DispatchRequest,
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  try {
    for (const p of req.readPaths ?? []) {
      assertPathAllowed(p, ctx.cwd, ctx.env, 'read')
    }
    for (const p of req.writePaths ?? []) {
      assertPathAllowed(p, ctx.cwd, ctx.env, 'write')
    }
    if (req.expectedRevision && req.targetFile) {
      const targetAbs = resolveMaybePath(req.targetFile, ctx.cwd)
      if (targetAbs) assertExpectedRevision(targetAbs, req.expectedRevision)
    }
  } catch (err) {
    if (err instanceof PathBoundaryError) {
      return {
        error: {
          status: 'error',
          command: req.toolName,
          code: EXIT_CODES.file,
          error: err.code,
          message: err.message,
        },
      }
    }
    if (err instanceof SpaceWriteProtectedError) {
      return {
        error: {
          status: 'error',
          command: req.toolName,
          code: EXIT_CODES.file,
          error: err.code,
          message: err.message,
          detail: err.detail,
          suggestion:
            'Write outputs into an allowed output folder inside the Space instead of modifying read-only source, archive, template, or .nido metadata files.',
        },
      }
    }
    if (err instanceof RevisionConflictError) {
      return {
        error: {
          status: 'error',
          command: req.toolName,
          code: EXIT_CODES.file,
          error: err.code,
          message: err.message,
          detail: err.detail,
          suggestion:
            'Re-read the document with the matching *_read or info tool to get the latest revision, then re-apply.',
        },
      }
    }
    throw err
  }

  let outcome: ToolOutcome
  if (ctx.engine === 'standalone') {
    outcome = await executeStandaloneTool(req.toolName, req.args, ctx)
  } else {
    const cli = locateNidoOfficeCli(ctx.env, ctx.cliPath)
    if (cli.available && cli.path) {
      outcome =
        req.inline.length > 0
          ? await executeCliWithInline(cli.path, req.argv, req.inline, ctx)
          : await executeCliCommand(cli.path, req.argv, ctx)
    } else if (ctx.engine === 'cli') {
      return {
        error: {
          status: 'error',
          command: req.toolName,
          code: EXIT_CODES.unavailable,
          error: 'cli_not_found',
          message: 'NidoOffice CLI executable not found while engine mode is set to "cli".',
          suggestion:
            'Install NidoOffice (https://github.com/stevedat/nidooffice-releases/releases/latest), set NIDOOFFICE_CLI, or run with --engine auto.',
        },
      }
    } else {
      outcome = await executeStandaloneTool(req.toolName, req.args, ctx)
    }
  }

  if (outcome.ok) {
    const effectivePath =
      resolveMaybePath(outcome.ok.output_path, ctx.cwd) ??
      resolveMaybePath(req.targetFile, ctx.cwd)
    if (effectivePath) {
      const revision = computeFileRevision(effectivePath)
      const spaceRole = detectSpaceRole(effectivePath, ctx.cwd, ctx.env)
      if (revision || spaceRole) {
        outcome.ok.detail = {
          ...(outcome.ok.detail ?? {}),
          ...(revision ? { revision } : {}),
          ...(spaceRole ? { space_role: spaceRole } : {}),
        }
      }
    }
  }

  return outcome
}

/**
 * Runs a raw subcommand (used by deck workflow and MCP guide resources) with
 * automatic fallback to the standalone engine.
 */
export async function dispatchSubcommand(
  toolName: string,
  args: Record<string, unknown>,
  argv: string[],
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  return dispatchTool({ toolName, args, argv, inline: [] }, ctx)
}
