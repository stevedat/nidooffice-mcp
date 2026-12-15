#!/usr/bin/env node
import { serveStdio } from './server.js'
import { startHttpServer } from './transport/http.js'
import { SERVER_NAME, SERVER_VERSION, type EngineMode } from './types.js'

interface CliArgs {
  help: boolean
  version: boolean
  httpPort?: number
  host?: string
  token?: string
  engine?: EngineMode
  cliPath?: string
}

function parseCliArgs(argv: string[]): CliArgs {
  const out: CliArgs = { help: false, version: false }
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]!
    if (arg === '--help' || arg === '-h') {
      out.help = true
    } else if (arg === '--version' || arg === '-v') {
      out.version = true
    } else if (arg === '--http') {
      const next = argv[++i]
      const port = Number(next)
      if (!next || !Number.isInteger(port) || port < 0 || port > 65535) {
        throw new Error(`--http requires a valid port number (received "${next ?? ''}")`)
      }
      out.httpPort = port
    } else if (arg === '--host') {
      out.host = argv[++i]
    } else if (arg === '--token') {
      out.token = argv[++i]
    } else if (arg === '--engine') {
      const val = argv[++i]?.toLowerCase()
      if (val !== 'auto' && val !== 'cli' && val !== 'standalone') {
        throw new Error(`--engine must be one of: auto, cli, standalone (received "${val ?? ''}")`)
      }
      out.engine = val
    } else if (arg === '--cli') {
      out.cliPath = argv[++i]
    } else {
      throw new Error(`Unknown option: ${arg}`)
    }
  }
  return out
}

function printHelp(): void {
  console.log(`${SERVER_NAME} v${SERVER_VERSION}

Local-first Model Context Protocol (MCP) server for DOCX, XLSX, PPTX, PDF,
Markdown, HTML, and CSV document automation.

Usage:
  nidooffice-mcp [options]

Options:
  --http <port>       Serve over Streamable HTTP instead of stdio
  --host <addr>       Bind host for --http (default: 127.0.0.1)
  --token <secret>    Require Authorization: Bearer <secret> on HTTP routes
  --engine <mode>     Execution backend: auto (default) | cli | standalone
  --cli <path>        Explicit path to the local nidooffice CLI executable
  -v, --version       Print version and exit
  -h, --help          Show this help text

Environment Variables:
  NIDOOFFICE_CLI                  Explicit path to local nidooffice CLI
  NIDOOFFICE_ENGINE               Default engine mode (auto | cli | standalone)
  NIDOOFFICE_ALLOWED_ROOTS        Path-delimited allowlist restricting file I/O
  NIDOOFFICE_TRUST_PROXY_HEADERS  Set to "1" behind a trusted reverse proxy
`)
}

async function main(): Promise<void> {
  const parsed = parseCliArgs(process.argv.slice(2))
  if (parsed.help) {
    printHelp()
    return
  }
  if (parsed.version) {
    console.log(`${SERVER_NAME} ${SERVER_VERSION}`)
    return
  }

  if (parsed.httpPort !== undefined) {
    const handle = await startHttpServer({
      port: parsed.httpPort,
      host: parsed.host,
      token: parsed.token,
      engine: parsed.engine,
      cliPath: parsed.cliPath,
    })
    const shutdown = async (): Promise<void> => {
      await handle.close()
      process.exit(0)
    }
    process.once('SIGINT', () => void shutdown())
    process.once('SIGTERM', () => void shutdown())
    return
  }

  await serveStdio({
    engine: parsed.engine,
    cliPath: parsed.cliPath,
  })
}

main().catch((err) => {
  console.error(`[${SERVER_NAME}] Fatal error: ${err instanceof Error ? err.message : String(err)}`)
  process.exit(1)
})
