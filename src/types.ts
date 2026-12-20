import type { FileStore } from './transport/file-store.js'

export const SERVER_NAME = 'nidooffice-mcp'
export const SERVER_VERSION = '1.2.0'

export type TransportMode = 'stdio' | 'http'

/**
 * Execution engine selection:
 * - `auto` (default): uses the local `nidooffice` CLI engine when installed,
 *   and seamlessly falls back to the built-in pure-TypeScript OOXML engine.
 * - `cli`: requires the local `nidooffice` CLI binary.
 * - `standalone`: forces the built-in pure-TypeScript OOXML/text engine.
 */
export type EngineMode = 'auto' | 'cli' | 'standalone'

export interface JsonOk {
  status: 'ok' | 'partial'
  command: string | null
  summary: string
  engine?: 'nidooffice-cli' | 'standalone'
  output_path?: string
  output_url?: string
  detail?: Record<string, unknown>
  warnings?: Array<{ code?: string; message: string }>
}

export interface JsonError {
  status: 'error'
  command: string | null
  code: number
  error: string
  message: string
  suggestion?: string
  detail?: Record<string, unknown>
}

export type ToolOutcome =
  | { ok: JsonOk; error?: undefined }
  | { ok?: undefined; error: JsonError }

export interface InlineFile {
  option: string
  ext: string
  text: string
}

export interface ExecutionContext {
  cwd: string
  env: NodeJS.ProcessEnv
  log: (message: string) => void
  scratchDir: string
  mode: TransportMode
  engine: EngineMode
  cliPath?: string
  files?: FileStore
  baseUrl?: string
}

export interface ServerOptions {
  cwd?: string
  env?: NodeJS.ProcessEnv
  log?: (message: string) => void
  engine?: EngineMode
  cliPath?: string
}

export const EXIT_CODES = {
  ok: 0,
  usage: 1,
  file: 2,
  conversion: 3,
  unavailable: 4,
} as const
