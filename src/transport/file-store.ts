import { randomBytes } from 'node:crypto'
import { createWriteStream, existsSync, mkdirSync, rmSync } from 'node:fs'
import { request as httpRequest, type IncomingMessage } from 'node:http'
import { request as httpsRequest } from 'node:https'
import { basename, extname, join } from 'node:path'
import { Transform } from 'node:stream'
import { pipeline } from 'node:stream/promises'
import { assertSafeRemoteUrl } from '../security.js'

export interface StoredFile {
  id: string
  name: string
  path: string
}

export const MAX_TRANSFER_BYTES = 128 * 1024 * 1024
const DEFAULT_TTL_MS = 60 * 60 * 1000
const MAX_REDIRECTS = 3

const MIME_BY_EXT: Record<string, string> = {
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.pdf': 'application/pdf',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
  '.md': 'text/markdown',
  '.html': 'text/html',
  '.csv': 'text/csv',
  '.json': 'application/json',
  '.txt': 'text/plain',
}

export function mimeTypeForPath(filePath: string): string {
  return MIME_BY_EXT[extname(filePath).toLowerCase()] ?? 'application/octet-stream'
}

export function sanitizeFilename(raw: string | undefined, fallback = 'file'): string {
  const leaf = basename((raw ?? '').trim().replace(/\\/g, '/'))
  let clean = leaf.replace(/[^\p{L}\p{N}\p{M}._\- ()]/gu, '_').replace(/^\.+/, '')
  if (!clean) return fallback
  if (clean.length > 128) {
    const ext = extname(clean).slice(0, 16)
    clean = clean.slice(0, 128 - ext.length) + ext
  }
  return clean
}

export function isHttpUrl(value: unknown): value is string {
  return typeof value === 'string' && /^https?:\/\//i.test(value)
}

export class FileStore {
  private readonly items = new Map<string, StoredFile & { touchedAt: number }>()
  private readonly pathIndex = new Map<string, string>()
  private readonly sweeper: NodeJS.Timeout

  constructor(
    readonly root: string,
    private readonly ttlMs = DEFAULT_TTL_MS,
  ) {
    mkdirSync(join(root, 'uploads'), { recursive: true })
    this.sweeper = setInterval(() => this.sweep(), Math.min(ttlMs, 5 * 60_000))
    this.sweeper.unref()
  }

  allocateUploadPath(name: string): string {
    const dir = join(this.root, 'uploads', randomBytes(8).toString('hex'))
    mkdirSync(dir, { recursive: true })
    return join(dir, sanitizeFilename(name, 'upload.bin'))
  }

  expose(filePath: string): StoredFile {
    const existingId = this.pathIndex.get(filePath)
    if (existingId) {
      const found = this.get(existingId)
      if (found) return found
    }
    const entry = {
      id: randomBytes(8).toString('hex'),
      name: basename(filePath),
      path: filePath,
      touchedAt: Date.now(),
    }
    this.items.set(entry.id, entry)
    this.pathIndex.set(filePath, entry.id)
    return entry
  }

  get(id: string): StoredFile | undefined {
    const entry = this.items.get(id)
    if (!entry) return undefined
    if (!existsSync(entry.path)) {
      this.evict(entry.id)
      return undefined
    }
    entry.touchedAt = Date.now()
    return entry
  }

  resolveOwnUrl(url: string): string | undefined {
    try {
      const { pathname } = new URL(url)
      const match = /^\/files\/([a-f0-9]{16})\/[^/]+$/.exec(pathname)
      return match ? this.get(match[1]!)?.path : undefined
    } catch {
      return undefined
    }
  }

  urlFor(file: StoredFile, baseUrl: string): string {
    return `${baseUrl.replace(/\/$/, '')}/files/${file.id}/${encodeURIComponent(file.name)}`
  }

  sweep(now = Date.now()): void {
    for (const entry of [...this.items.values()]) {
      if (now - entry.touchedAt > this.ttlMs) this.evict(entry.id)
    }
  }

  dispose(): void {
    clearInterval(this.sweeper)
    rmSync(this.root, { recursive: true, force: true })
  }

  private evict(id: string): void {
    const entry = this.items.get(id)
    if (!entry) return
    this.items.delete(id)
    this.pathIndex.delete(entry.path)
    if (entry.path.startsWith(join(this.root, 'uploads'))) {
      rmSync(join(entry.path, '..'), { recursive: true, force: true })
    }
  }
}

export async function downloadRemoteInput(
  rawUrl: string,
  targetDir: string,
  redirectsLeft = MAX_REDIRECTS,
): Promise<string> {
  const parsed = await assertSafeRemoteUrl(rawUrl)
  const reqFn = parsed.protocol === 'https:' ? httpsRequest : httpRequest

  const res = await new Promise<IncomingMessage>((resolve, reject) => {
    const req = reqFn(parsed, { method: 'GET', timeout: 30_000 }, resolve)
    req.on('error', reject)
    req.on('timeout', () => req.destroy(new Error('Remote download timed out')))
    req.end()
  })

  const status = res.statusCode ?? 0
  if (status >= 300 && status < 400 && res.headers.location) {
    res.resume()
    if (redirectsLeft <= 0) throw new Error('Too many redirects while downloading input URL')
    const nextUrl = new URL(res.headers.location, parsed).toString()
    return downloadRemoteInput(nextUrl, targetDir, redirectsLeft - 1)
  }

  if (status < 200 || status >= 300) {
    res.resume()
    throw new Error(`Remote download failed with HTTP ${status}`)
  }

  const name = sanitizeFilename(decodeURIComponent(basename(parsed.pathname) || 'input.bin'))
  const dest = join(targetDir, `${randomBytes(4).toString('hex')}-${name}`)
  let downloaded = 0

  const limiter = new Transform({
    transform(chunk: Buffer, _enc, cb) {
      downloaded += chunk.byteLength
      if (downloaded > MAX_TRANSFER_BYTES) cb(new Error('Remote input exceeds transfer size limit'))
      else cb(null, chunk)
    },
  })

  try {
    await pipeline(res, limiter, createWriteStream(dest))
    return dest
  } catch (err) {
    rmSync(dest, { force: true })
    throw err
  }
}
