import { createHash } from 'node:crypto'
import { lookup } from 'node:dns/promises'
import { existsSync, readFileSync, realpathSync, statSync } from 'node:fs'
import { BlockList, isIP } from 'node:net'
import { delimiter, dirname, isAbsolute, normalize, parse, relative, resolve } from 'node:path'
import { evaluateSpaceWriteBoundary } from '@nido/space'

export class PathBoundaryError extends Error {
  readonly code = 'path_outside_allowed_roots'
  constructor(message: string) {
    super(message)
    this.name = 'PathBoundaryError'
  }
}

export class SpaceWriteProtectedError extends Error {
  readonly code = 'space_write_protected'
  readonly detail: Record<string, unknown>
  constructor(message: string, detail: Record<string, unknown>) {
    super(message)
    this.name = 'SpaceWriteProtectedError'
    this.detail = detail
  }
}

export class RevisionConflictError extends Error {
  readonly code = 'revision_conflict'
  readonly detail: Record<string, unknown>
  constructor(message: string, detail: Record<string, unknown>) {
    super(message)
    this.name = 'RevisionConflictError'
    this.detail = detail
  }
}

export class SsrfBlockedError extends Error {
  readonly code = 'ssrf_blocked'
  constructor(message: string) {
    super(message)
    this.name = 'SsrfBlockedError'
  }
}

/**
 * Parses allowed filesystem roots from `NIDOOFFICE_ALLOWED_ROOTS` (or legacy
 * `GENOFFICE_ALLOWED_ROOTS`). Returns null when unrestricted.
 */
export function parseAllowedRoots(env: NodeJS.ProcessEnv): string[] | null {
  const raw = env.NIDOOFFICE_ALLOWED_ROOTS ?? env.GENOFFICE_ALLOWED_ROOTS
  if (raw === undefined || raw.trim() === '') return null
  const roots = raw
    .split(delimiter)
    .map((entry) => entry.trim())
    .filter(Boolean)
    .map((entry) => canonicalPath(resolve(entry)))
  return roots.length > 0 ? roots : null
}

/**
 * Resolves symlinks on the nearest existing ancestor so new output paths cannot
 * escape an allowed root via a parent symlink.
 */
export function canonicalPath(targetPath: string): string {
  const abs = normalize(resolve(targetPath))
  if (existsSync(abs)) {
    try {
      return realpathSync(abs)
    } catch {
      return abs
    }
  }
  const missingSegments: string[] = []
  let current = abs
  while (!existsSync(current)) {
    const parent = dirname(current)
    if (parent === current) return abs
    missingSegments.unshift(current.slice(parent.length).replace(/^[/\\]+/, ''))
    current = parent
  }
  try {
    return resolve(realpathSync(current), ...missingSegments)
  } catch {
    return abs
  }
}

/**
 * Resolves a caller-supplied path relative to `cwd` and verifies it stays
 * inside `NIDOOFFICE_ALLOWED_ROOTS` when configured.
 */
export function assertPathAllowed(
  rawPath: string,
  cwd: string,
  env: NodeJS.ProcessEnv,
  access: 'read' | 'write' = 'read',
): string {
  const resolved = isAbsolute(rawPath) ? normalize(rawPath) : resolve(cwd, rawPath)
  const roots = parseAllowedRoots(env)
  const canonicalTarget = canonicalPath(resolved)
  if (roots) {
    const inside = roots.some((root) => {
      const rel = relative(root, canonicalTarget)
      return rel === '' || (!rel.startsWith('..') && !isAbsolute(rel))
    })

    if (!inside) {
      throw new PathBoundaryError(
        `Refused to ${access} "${resolved}": path is outside allowed roots (${roots.join(delimiter)})`,
      )
    }
  }

  if (access === 'write') {
    const spaceRoots = roots ?? [parse(canonicalTarget).root]
    const decision = evaluateSpaceWriteBoundary(resolved, spaceRoots, {
      requireApprovedRoot: false,
      allowTemplates: env.NIDOOFFICE_ALLOW_TEMPLATE_WRITE === '1',
    })
    if (!decision.allowed) {
      throw new SpaceWriteProtectedError(
        `Refused to write protected Nido Space path (${decision.reason ?? 'protected'}): ${decision.relPath ?? resolved}`,
        {
          space_root: decision.spaceFolderPath,
          rel_path: decision.relPath,
          role: decision.role,
          space_reason: decision.reason,
        },
      )
    }
  }

  return resolved
}

/**
 * Resolve the effective `.nido/` Local Space role (`source` | `template` | `output` | `archive`)
 * for a file path, or null when the file is outside any initialized Space.
 */
export function detectSpaceRole(
  rawPath: string,
  cwd: string,
  env: NodeJS.ProcessEnv,
): string | null {
  try {
    const resolved = isAbsolute(rawPath) ? normalize(rawPath) : resolve(cwd, rawPath)
    const roots = parseAllowedRoots(env)
    const spaceRoots = roots ?? [parse(canonicalPath(resolved)).root]
    const decision = evaluateSpaceWriteBoundary(resolved, spaceRoots, {
      requireApprovedRoot: false,
      allowTemplates: false,
    })
    if (!decision.spaceFolderPath) return null
    return decision.role ?? (decision.reason === 'nido-metadata-protected' ? 'metadata' : null)
  } catch {
    return null
  }
}

/**
 * Compute a deterministic 16-hex-char SHA-256 content revision for an existing regular file.
 */
export function computeFileRevision(absPath: string): string | null {
  try {
    if (!existsSync(absPath) || !statSync(absPath).isFile()) return null
    return createHash('sha256').update(readFileSync(absPath)).digest('hex').slice(0, 16)
  } catch {
    return null
  }
}

/**
 * Optimistic concurrency guard: verifies an existing file still matches `expectedRevision`
 * before any mutating operation touches disk.
 */
export function assertExpectedRevision(
  absPath: string,
  expectedRevision: string | undefined,
): void {
  if (expectedRevision === undefined || expectedRevision.trim() === '') return
  const expected = expectedRevision.trim().toLowerCase()
  const actual = computeFileRevision(absPath)
  if (!actual) {
    throw new RevisionConflictError(
      `Cannot verify expected_revision: file not found at ${absPath}`,
      { expected_revision: expected, actual_revision: null },
    )
  }
  if (actual !== expected) {
    throw new RevisionConflictError(
      `Revision conflict on ${absPath}: file changed since revision ${expected} (current: ${actual})`,
      { expected_revision: expected, actual_revision: actual },
    )
  }
}

/**
 * Blocks link-local, loopback, private LAN, and cloud metadata IP ranges for
 * server-side URL fetches in HTTP mode.
 */
const BLOCKED_IP_RANGES = new BlockList()
BLOCKED_IP_RANGES.addSubnet('0.0.0.0', 8, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('10.0.0.0', 8, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('100.64.0.0', 10, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('127.0.0.0', 8, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('169.254.0.0', 16, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('172.16.0.0', 12, 'ipv4')
BLOCKED_IP_RANGES.addSubnet('192.168.0.0', 16, 'ipv4')
BLOCKED_IP_RANGES.addAddress('::1', 'ipv6')
BLOCKED_IP_RANGES.addAddress('::', 'ipv6')
BLOCKED_IP_RANGES.addSubnet('fc00::', 7, 'ipv6')
BLOCKED_IP_RANGES.addSubnet('fe80::', 10, 'ipv6')
BLOCKED_IP_RANGES.addAddress('fd00:ec2::254', 'ipv6')

export function isBlockedIp(ip: string): boolean {
  const clean = ip.replace(/^\[|\]$/g, '').split('%')[0] ?? ''
  if (clean.startsWith('::ffff:')) {
    const mapped = clean.slice('::ffff:'.length)
    if (isIP(mapped) === 4) return BLOCKED_IP_RANGES.check(mapped, 'ipv4')
  }
  const family = isIP(clean)
  if (family === 4) return BLOCKED_IP_RANGES.check(clean, 'ipv4')
  if (family === 6) return BLOCKED_IP_RANGES.check(clean, 'ipv6')
  return true
}

export async function assertSafeRemoteUrl(rawUrl: string): Promise<URL> {
  let parsed: URL
  try {
    parsed = new URL(rawUrl)
  } catch {
    throw new SsrfBlockedError(`Invalid URL: "${rawUrl}"`)
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new SsrfBlockedError(`Unsupported URL protocol "${parsed.protocol}"; only http and https are allowed`)
  }
  const host = parsed.hostname.replace(/^\[|\]$/g, '').toLowerCase()
  if (!host || host === 'localhost' || host.endsWith('.localhost') || host.endsWith('.local')) {
    throw new SsrfBlockedError(`Refused to fetch local hostname "${host}"`)
  }
  if (isIP(host)) {
    if (isBlockedIp(host)) {
      throw new SsrfBlockedError(`Refused to fetch restricted IP address "${host}"`)
    }
    return parsed
  }
  const records = await lookup(host, { all: true })
  if (records.length === 0) {
    throw new SsrfBlockedError(`Could not resolve hostname "${host}"`)
  }
  for (const rec of records) {
    if (isBlockedIp(rec.address)) {
      throw new SsrfBlockedError(
        `Refused to fetch "${host}": resolves to restricted IP "${rec.address}"`,
      )
    }
  }
  return parsed
}
