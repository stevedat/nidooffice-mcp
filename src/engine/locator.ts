import { execFileSync } from 'node:child_process'
import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { join } from 'node:path'

export interface CliDiscovery {
  available: boolean
  path: string | null
  source: 'env' | 'launcher-file' | 'install-dir' | 'path' | null
  searched: string[]
}

/**
 * Discovers the local `nidooffice` CLI binary without shelling out to `nidooffice mcp`.
 * Search order:
 * 1. Explicit override (`cliPath` option or `NIDOOFFICE_CLI` environment variable)
 * 2. `~/.nidooffice/launcher` pointer file written by the desktop installer
 * 3. Standard OS installation paths
 * 4. System `PATH`
 */
export function locateNidoOfficeCli(
  env: NodeJS.ProcessEnv = process.env,
  explicitPath?: string,
): CliDiscovery {
  const isWin = process.platform === 'win32'
  const exe = isWin ? 'nidooffice.cmd' : 'nidooffice'
  const searched: string[] = []

  const override = explicitPath?.trim() || env.NIDOOFFICE_CLI?.trim()
  if (override) {
    searched.push(override)
    if (existsSync(override)) {
      return { available: true, path: override, source: 'env', searched }
    }
  }

  const pointerFile = join(homedir(), '.nidooffice', 'launcher')
  if (existsSync(pointerFile)) {
    try {
      const dir = readFileSync(pointerFile, 'utf8').trim().split(/\r?\n/)[0]?.trim()
      if (dir) {
        const candidate = join(dir, exe)
        searched.push(candidate)
        if (existsSync(candidate)) {
          return { available: true, path: candidate, source: 'launcher-file', searched }
        }
      }
    } catch {
      // Ignore unreadable pointer file and fall through to standard locations.
    }
  }

  const standardPaths = isWin
    ? [
        join(env.LOCALAPPDATA || '', 'Programs', 'NidoOffice', 'resources', 'cli', exe),
        join(env.PROGRAMFILES || '', 'NidoOffice', 'resources', 'cli', exe),
      ]
    : process.platform === 'darwin'
      ? [
          '/Applications/NidoOffice.app/Contents/Resources/cli/nidooffice',
          join(homedir(), '.local', 'bin', 'nidooffice'),
          '/opt/homebrew/bin/nidooffice',
          '/usr/local/bin/nidooffice',
        ]
      : [
          '/opt/NidoOffice/resources/cli/nidooffice',
          join(homedir(), '.local', 'bin', 'nidooffice'),
          '/usr/local/bin/nidooffice',
          '/usr/bin/nidooffice',
        ]

  for (const candidate of standardPaths) {
    if (!candidate) continue
    searched.push(candidate)
    if (existsSync(candidate)) {
      return { available: true, path: candidate, source: 'install-dir', searched }
    }
  }

  const fromPath = resolveOnPath(exe, env)
  if (fromPath) {
    searched.push(fromPath)
    return { available: true, path: fromPath, source: 'path', searched }
  }

  return { available: false, path: null, source: null, searched }
}

function resolveOnPath(exe: string, env: NodeJS.ProcessEnv): string | null {
  try {
    const cmd = process.platform === 'win32' ? 'where' : 'which'
    const out = execFileSync(cmd, [exe], {
      env,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
      timeout: 3_000,
    })
    const first = out.trim().split(/\r?\n/)[0]?.trim()
    return first && existsSync(first) ? first : null
  } catch {
    return null
  }
}
