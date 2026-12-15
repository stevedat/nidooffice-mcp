import { mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  assertPathAllowed,
  assertSafeRemoteUrl,
  isBlockedIp,
  PathBoundaryError,
  SsrfBlockedError,
} from '../src/index.js'

describe('Security guards (filesystem allowlist & SSRF protection)', () => {
  let rootA: string
  let rootB: string

  beforeEach(() => {
    rootA = mkdtempSync(join(tmpdir(), 'nidooffice-sec-a-'))
    rootB = mkdtempSync(join(tmpdir(), 'nidooffice-sec-b-'))
  })

  afterEach(() => {
    rmSync(rootA, { recursive: true, force: true })
    rmSync(rootB, { recursive: true, force: true })
  })

  it('allows paths inside NIDOOFFICE_ALLOWED_ROOTS and blocks traversal or symlink escapes', () => {
    const env = { NIDOOFFICE_ALLOWED_ROOTS: rootA }
    const valid = join(rootA, 'nested', 'doc.docx')
    expect(assertPathAllowed(valid, rootA, env, 'write')).toBe(valid)

    expect(() => assertPathAllowed('../outside.docx', rootA, env, 'write')).toThrow(PathBoundaryError)

    const outsideSecret = join(rootB, 'secret.txt')
    writeFileSync(outsideSecret, 'secret', 'utf8')
    const linkPath = join(rootA, 'escape-link')
    symlinkSync(rootB, linkPath)

    expect(() =>
      assertPathAllowed(join(linkPath, 'secret.txt'), rootA, env, 'read'),
    ).toThrow(PathBoundaryError)
  })

  it('blocks private, loopback, link-local, and cloud metadata IPs', async () => {
    expect(isBlockedIp('127.0.0.1')).toBe(true)
    expect(isBlockedIp('169.254.169.254')).toBe(true)
    expect(isBlockedIp('10.0.0.5')).toBe(true)
    expect(isBlockedIp('192.168.1.1')).toBe(true)
    expect(isBlockedIp('::1')).toBe(true)
    expect(isBlockedIp('::ffff:127.0.0.1')).toBe(true)
    expect(isBlockedIp('fd00:ec2::254')).toBe(true)
    expect(isBlockedIp('8.8.8.8')).toBe(false)

    await expect(assertSafeRemoteUrl('http://127.0.0.1:8080/a.docx')).rejects.toThrow(SsrfBlockedError)
    await expect(assertSafeRemoteUrl('http://169.254.169.254/latest/meta-data')).rejects.toThrow(SsrfBlockedError)
    await expect(assertSafeRemoteUrl('http://localhost/test.docx')).rejects.toThrow(SsrfBlockedError)
    await expect(assertSafeRemoteUrl('file:///etc/passwd')).rejects.toThrow(SsrfBlockedError)
  })
})
