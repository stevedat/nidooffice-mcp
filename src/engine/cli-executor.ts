import { spawn } from 'node:child_process'
import { randomBytes } from 'node:crypto'
import { rmSync, writeFileSync } from 'node:fs'
import { delimiter, join } from 'node:path'
import { EXIT_CODES, type ExecutionContext, type InlineFile, type JsonError, type JsonOk, type ToolOutcome } from '../types.js'

const DEFAULT_TIMEOUT_MS = 120_000

/**
 * Invokes a single document command on the local `nidooffice` CLI binary
 * (`nidooffice <argv...> --json`) and parses its structured JSON envelope.
 * Never invokes `nidooffice mcp` — MCP protocol lifecycle lives in this server.
 */
export async function executeCliCommand(
  cliPath: string,
  argv: string[],
  ctx: ExecutionContext,
  timeoutMs = DEFAULT_TIMEOUT_MS,
): Promise<ToolOutcome> {
  if (argv[0] === 'mcp') {
    return {
      error: {
        status: 'error',
        command: 'mcp',
        code: EXIT_CODES.usage,
        error: 'forbidden_subcommand',
        message: 'Refused to recurse into `nidooffice mcp`; MCP transport is handled directly by nidooffice-mcp.',
      },
    }
  }

  const fullArgv = [...argv, '--json']
  const env = withScratchAllowed(ctx.env, ctx.scratchDir)

  return new Promise<ToolOutcome>((resolve) => {
    let stdout = ''
    let stderr = ''
    let settled = false

    const child = spawn(cliPath, fullArgv, {
      cwd: ctx.cwd,
      env,
      shell: process.platform === 'win32',
      stdio: ['ignore', 'pipe', 'pipe'],
    })

    const timer = setTimeout(() => {
      if (settled) return
      settled = true
      child.kill('SIGTERM')
      resolve({
        error: {
          status: 'error',
          command: argv[0] ?? null,
          code: EXIT_CODES.conversion,
          error: 'timeout',
          message: `nidooffice CLI timed out after ${timeoutMs}ms while running: ${argv.join(' ')}`,
        },
      })
    }, timeoutMs)

    child.stdout?.on('data', (chunk: Buffer) => {
      stdout += chunk.toString('utf8')
    })

    child.stderr?.on('data', (chunk: Buffer) => {
      const text = chunk.toString('utf8')
      stderr += text
      if (text.trim()) ctx.log(`[nidooffice-cli] ${text.trim()}`)
    })

    child.on('error', (err) => {
      clearTimeout(timer)
      if (settled) return
      settled = true
      resolve({
        error: {
          status: 'error',
          command: argv[0] ?? null,
          code: EXIT_CODES.unavailable,
          error: 'cli_exec_failed',
          message: `Failed to execute "${cliPath}": ${err.message}`,
          suggestion:
            'Verify NidoOffice is installed or set NIDOOFFICE_CLI to the path of the nidooffice executable.',
        },
      })
    })

    child.on('close', (code) => {
      clearTimeout(timer)
      if (settled) return
      settled = true

      const parsed = parseJsonEnvelope(stdout)
      if (!parsed) {
        resolve({
          error: {
            status: 'error',
            command: argv[0] ?? null,
            code: code ?? EXIT_CODES.conversion,
            error: 'invalid_cli_output',
            message: `nidooffice CLI exited (${code ?? 'signal'}) without valid JSON output: ${(stderr || stdout).trim().slice(0, 300)}`,
          },
        })
        return
      }

      if (parsed.status === 'error') {
        resolve({ error: parsed })
      } else {
        resolve({ ok: { ...parsed, engine: 'nidooffice-cli' } })
      }
    })
  })
}

/**
 * Writes inline JSON/Markdown/HTML tool parameters to ephemeral scratch files,
 * runs the CLI command with `--<option> <path>`, and cleans up afterwards.
 */
export async function executeCliWithInline(
  cliPath: string,
  argv: string[],
  inlineFiles: InlineFile[],
  ctx: ExecutionContext,
): Promise<ToolOutcome> {
  const tempPaths: string[] = []
  const fullArgv = [...argv]

  for (const item of inlineFiles) {
    const filePath = join(
      ctx.scratchDir,
      `${item.option}-${randomBytes(4).toString('hex')}${item.ext}`,
    )
    writeFileSync(filePath, item.text, 'utf8')
    tempPaths.push(filePath)
    fullArgv.push(`--${item.option}`, filePath)
  }

  try {
    return await executeCliCommand(cliPath, fullArgv, ctx)
  } finally {
    for (const p of tempPaths) {
      rmSync(p, { force: true })
    }
  }
}

function withScratchAllowed(
  env: NodeJS.ProcessEnv,
  scratchDir: string,
): NodeJS.ProcessEnv {
  const roots = env.NIDOOFFICE_ALLOWED_ROOTS ?? env.GENOFFICE_ALLOWED_ROOTS
  if (roots === undefined || roots.trim() === '') return env
  const updated = `${roots}${delimiter}${scratchDir}`
  return {
    ...env,
    NIDOOFFICE_ALLOWED_ROOTS: updated,
    GENOFFICE_ALLOWED_ROOTS: updated,
  }
}

function parseJsonEnvelope(raw: string): JsonOk | JsonError | null {
  const trimmed = raw.trim()
  if (!trimmed) return null
  try {
    return JSON.parse(trimmed) as JsonOk | JsonError
  } catch {
    // Some commands may emit diagnostic lines before the final JSON line.
    const lines = trimmed.split(/\r?\n/).reverse()
    for (const line of lines) {
      const candidate = line.trim()
      if (!candidate.startsWith('{')) continue
      try {
        return JSON.parse(candidate) as JsonOk | JsonError
      } catch {
        continue
      }
    }
    return null
  }
}
