import { describe, expect, it } from 'vitest'
import {
  CATALOG_TOOLS,
  compileCliInvocation,
  createExecutionContext,
  disposeExecutionContext,
  locateNidoOfficeCli,
} from '../src/index.js'
import { executeCliCommand } from '../src/engine/cli-executor.js'

describe('CLI invocation compiler & bridge safety', () => {
  it('compiles inline payloads and kebab-case flags accurately', () => {
    const docsApply = CATALOG_TOOLS.find((t) => t.name === 'docs_apply')!
    const compiled = compileCliInvocation(docsApply, {
      file: '/tmp/report.docx',
      ops: [{ op: 'find_replace', find: 'foo', replace: 'bar' }],
      dry_run: true,
      track: true,
      author: 'Reviewer',
      out: '/tmp/report-out.docx',
    })

    expect(compiled.argv).toEqual([
      'docs',
      'apply',
      '/tmp/report.docx',
      '--track',
      '--author',
      'Reviewer',
      '--dry-run',
      '--out',
      '/tmp/report-out.docx',
    ])
    expect(compiled.inline).toHaveLength(1)
    expect(compiled.inline[0]?.option).toBe('ops')
    expect(compiled.inline[0]?.ext).toBe('.json')
    expect(compiled.writePaths).toContain('/tmp/report.docx')
    expect(compiled.writePaths).toContain('/tmp/report-out.docx')
  })

  it('refuses to recurse into `nidooffice mcp`', async () => {
    const ctx = createExecutionContext({
      cwd: process.cwd(),
      env: process.env,
      log: () => {},
      engine: 'cli',
    })
    try {
      const res = await executeCliCommand('/nonexistent/nidooffice', ['mcp'], ctx)
      expect(res.error?.error).toBe('forbidden_subcommand')
    } finally {
      disposeExecutionContext(ctx)
    }
  })

  it('returns structured discovery info when CLI is absent', () => {
    const res = locateNidoOfficeCli({ PATH: '' }, '/definitely/missing/nidooffice')
    expect(res.searched).toContain('/definitely/missing/nidooffice')
  })
})
