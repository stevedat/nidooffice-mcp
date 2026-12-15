import JSZip from 'jszip'

export type ScalarCell = string | number | boolean | null

export interface SheetSpec {
  name: string
  rows: ScalarCell[][]
}

export interface DocxBlock {
  index: number
  type: 'heading' | 'paragraph' | 'table' | 'listItem'
  level?: number
  text: string
  rows?: string[][]
}

export interface SlideElementSummary {
  id: string
  kind: 'text' | 'shape' | 'picture' | 'table' | 'group'
  text: string
  x: number
  y: number
  w: number
  h: number
}

export interface SlideSummary {
  id: string
  index: number
  title: string
  elements: SlideElementSummary[]
  notes?: string
}

export interface PageSpecElement {
  kind?: string
  type?: string
  x?: number
  y?: number
  w?: number
  h?: number
  text?: string
  fontSize?: number
  bold?: boolean
  color?: string
  fill?: string
}

export interface PageSpec {
  title?: string
  type?: string
  layout?: string
  background?: string
  notes?: string
  elements?: PageSpecElement[]
}

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
}

export function unescapeXml(value: string): string {
  return value
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) =>
      String.fromCodePoint(parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_, dec: string) =>
      String.fromCodePoint(parseInt(dec, 10)),
    )
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&')
}

export function stripXmlTags(xml: string): string {
  return unescapeXml(xml.replace(/<[^>]+>/g, ''))
}

export function colIndexToLetter(index: number): string {
  let n = index + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

export function colLetterToIndex(letters: string): number {
  let result = 0
  for (const ch of letters.toUpperCase()) {
    result = result * 26 + (ch.charCodeAt(0) - 64)
  }
  return result - 1
}

export function parseCellRef(ref: string): { col: number; row: number } | null {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(ref.trim())
  if (!m) return null
  return {
    col: colLetterToIndex(m[1]!),
    row: parseInt(m[2]!, 10) - 1,
  }
}

export function parseA1Range(
  range: string,
): { startCol: number; startRow: number; endCol: number; endRow: number } | null {
  const parts = range.split(':').map((s) => s.trim())
  const start = parseCellRef(parts[0] ?? '')
  if (!start) return null
  const end = parts[1] ? parseCellRef(parts[1]) : start
  if (!end) return null
  return {
    startCol: Math.min(start.col, end.col),
    startRow: Math.min(start.row, end.row),
    endCol: Math.max(start.col, end.col),
    endRow: Math.max(start.row, end.row),
  }
}

export function parseCsv(text: string, decimal = '.'): ScalarCell[][] {
  const rows: ScalarCell[][] = []
  let row: ScalarCell[] = []
  let field = ''
  let inQuotes = false

  const pushField = (): void => {
    const raw = field
    field = ''
    if (raw === '') {
      row.push('')
      return
    }
    if (raw.startsWith('=')) {
      row.push(raw)
      return
    }
    const normalized =
      decimal === ',' ? raw.replace(/\./g, '').replace(',', '.') : raw
    if (/^-?\d+(\.\d+)?$/.test(normalized)) {
      row.push(Number(normalized))
    } else if (/^(true|false)$/i.test(raw)) {
      row.push(raw.toLowerCase() === 'true')
    } else {
      row.push(raw)
    }
  }

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"'
          i++
        } else {
          inQuotes = false
        }
      } else {
        field += ch
      }
    } else if (ch === '"') {
      inQuotes = true
    } else if (ch === ',') {
      pushField()
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++
      pushField()
      rows.push(row)
      row = []
    } else if (ch === '\n') {
      pushField()
      rows.push(row)
      row = []
    } else {
      field += ch
    }
  }

  if (field.length > 0 || row.length > 0) {
    pushField()
    rows.push(row)
  }
  return rows
}

export function formatCsv(rows: ScalarCell[][]): string {
  return rows
    .map((r) =>
      r
        .map((cell) => {
          if (cell === null || cell === undefined) return ''
          const s = String(cell)
          if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`
          return s
        })
        .join(','),
    )
    .join('\n')
}

/**
 * Generates a spec-compliant `.docx` OOXML archive from Markdown or HTML text.
 */
export async function buildDocxBuffer(input: {
  markdown?: string
  html?: string
}): Promise<{ buffer: Buffer; blockCount: number }> {
  const blocks = input.html
    ? parseHtmlToBlocks(input.html)
    : parseMarkdownToBlocks(input.markdown ?? '')

  const bodyParts: string[] = []
  for (const b of blocks) {
    if (b.type === 'heading') {
      const level = Math.min(Math.max(b.level ?? 1, 1), 6)
      bodyParts.push(
        `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr>${renderInlineRuns(b.text)}</w:p>`,
      )
    } else if (b.type === 'listItem') {
      bodyParts.push(
        `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/></w:pPr><w:r><w:t xml:space="preserve">• </w:t></w:r>${renderInlineRuns(b.text)}</w:p>`,
      )
    } else if (b.type === 'table' && b.rows && b.rows.length > 0) {
      const trXml = b.rows
        .map((cells, rowIdx) => {
          const tcXml = cells
            .map((cell) => {
              const run =
                rowIdx === 0
                  ? `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${escapeXml(cell)}</w:t></w:r>`
                  : renderInlineRuns(cell)
              return `<w:tc><w:p>${run}</w:p></w:tc>`
            })
            .join('')
          return `<w:tr>${tcXml}</w:tr>`
        })
        .join('')
      bodyParts.push(
        `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${trXml}</w:tbl>`,
      )
    } else {
      bodyParts.push(`<w:p>${renderInlineRuns(b.text)}</w:p>`)
    }
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyParts.join('\n    ')}
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>`

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="30"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:pPr><w:ind w:left="360"/></w:pPr></w:style>
</w:styles>`

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`

  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:creator>nidooffice-mcp</dc:creator>
</cp:coreProperties>`

  const zip = new JSZip()
  zip.file('[Content_Types].xml', contentTypes)
  zip.file('_rels/.rels', rootRels)
  zip.file('word/document.xml', documentXml)
  zip.file('word/styles.xml', stylesXml)
  zip.file('word/_rels/document.xml.rels', docRels)
  zip.file('docProps/core.xml', coreXml)

  const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  return { buffer, blockCount: blocks.length }
}

function renderInlineRuns(text: string): string {
  const tokens: Array<{ text: string; bold?: boolean; italic?: boolean; code?: boolean }> = []
  const regex = /(\*\*([^*]+)\*\*|\*([^*]+)\*|`([^`]+)`)/g
  let last = 0
  for (const match of text.matchAll(regex)) {
    const idx = match.index ?? 0
    if (idx > last) tokens.push({ text: text.slice(last, idx) })
    if (match[2] !== undefined) tokens.push({ text: match[2], bold: true })
    else if (match[3] !== undefined) tokens.push({ text: match[3], italic: true })
    else if (match[4] !== undefined) tokens.push({ text: match[4], code: true })
    last = idx + match[0].length
  }
  if (last < text.length) tokens.push({ text: text.slice(last) })
  if (tokens.length === 0) tokens.push({ text: '' })

  return tokens
    .map((t) => {
      const rPr: string[] = []
      if (t.bold) rPr.push('<w:b/>')
      if (t.italic) rPr.push('<w:i/>')
      if (t.code) rPr.push('<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>')
      const props = rPr.length ? `<w:rPr>${rPr.join('')}</w:rPr>` : ''
      return `<w:r>${props}<w:t xml:space="preserve">${escapeXml(t.text)}</w:t></w:r>`
    })
    .join('')
}

function parseMarkdownToBlocks(md: string): DocxBlock[] {
  const lines = md.replace(/\r\n/g, '\n').split('\n')
  const blocks: DocxBlock[] = []
  let i = 0
  let index = 0

  while (i < lines.length) {
    const raw = lines[i]!
    const trimmed = raw.trim()
    if (!trimmed) {
      i++
      continue
    }

    const heading = /^(#{1,6})\s+(.+)$/.exec(trimmed)
    if (heading) {
      blocks.push({
        index: index++,
        type: 'heading',
        level: heading[1]!.length,
        text: heading[2]!.trim(),
      })
      i++
      continue
    }

    // GFM pipe table
    if (trimmed.startsWith('|') && i + 1 < lines.length && /^\|?\s*[-:| ]+\|?$/.test(lines[i + 1]!.trim())) {
      const tableRows: string[][] = []
      const parsePipeRow = (line: string): string[] =>
        line
          .trim()
          .replace(/^\|/, '')
          .replace(/\|$/, '')
          .split('|')
          .map((c) => c.trim())
      tableRows.push(parsePipeRow(trimmed))
      i += 2
      while (i < lines.length && lines[i]!.trim().startsWith('|')) {
        tableRows.push(parsePipeRow(lines[i]!))
        i++
      }
      blocks.push({
        index: index++,
        type: 'table',
        text: tableRows.map((r) => r.join(' | ')).join('\n'),
        rows: tableRows,
      })
      continue
    }

    const bullet = /^[-*+]\s+(.+)$/.exec(trimmed) ?? /^\d+\.\s+(.+)$/.exec(trimmed)
    if (bullet) {
      blocks.push({
        index: index++,
        type: 'listItem',
        text: bullet[1]!.trim(),
      })
      i++
      continue
    }

    const paraLines: string[] = [trimmed]
    i++
    while (
      i < lines.length &&
      lines[i]!.trim() !== '' &&
      !/^(#{1,6}\s|[-*+]\s|\d+\.\s|\|)/.test(lines[i]!.trim())
    ) {
      paraLines.push(lines[i]!.trim())
      i++
    }
    blocks.push({
      index: index++,
      type: 'paragraph',
      text: paraLines.join(' '),
    })
  }

  return blocks
}

function parseHtmlToBlocks(html: string): DocxBlock[] {
  const blocks: DocxBlock[] = []
  let index = 0
  const pattern = /<(h[1-6]|p|li|table)[^>]*>([\s\S]*?)<\/\1>/gi
  for (const match of html.matchAll(pattern)) {
    const tag = match[1]!.toLowerCase()
    const inner = match[2]!
    if (tag.startsWith('h')) {
      blocks.push({
        index: index++,
        type: 'heading',
        level: parseInt(tag[1]!, 10),
        text: stripXmlTags(inner).trim(),
      })
    } else if (tag === 'li') {
      blocks.push({
        index: index++,
        type: 'listItem',
        text: stripXmlTags(inner).trim(),
      })
    } else if (tag === 'table') {
      const rows: string[][] = []
      for (const tr of inner.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/gi)) {
        const cells: string[] = []
        for (const td of tr[1]!.matchAll(/<t[hd][^>]*>([\s\S]*?)<\/t[hd]>/gi)) {
          cells.push(stripXmlTags(td[1]!).trim())
        }
        if (cells.length) rows.push(cells)
      }
      if (rows.length) {
        blocks.push({
          index: index++,
          type: 'table',
          text: rows.map((r) => r.join(' | ')).join('\n'),
          rows,
        })
      }
    } else {
      const text = stripXmlTags(inner).trim()
      if (text) blocks.push({ index: index++, type: 'paragraph', text })
    }
  }
  if (blocks.length === 0) {
    const plain = stripXmlTags(html).trim()
    if (plain) blocks.push({ index: 0, type: 'paragraph', text: plain })
  }
  return blocks
}

/**
 * Extracts structured blocks from an existing `.docx` archive.
 */
export async function readDocxBuffer(buffer: Buffer): Promise<{
  blocks: DocxBlock[]
  comments: Array<{ id: string; author: string; date?: string; text: string }>
  properties: Record<string, string>
  headersFooters: Array<{ part: string; text: string }>
  missingMediaTargets: string[]
}> {
  const zip = await JSZip.loadAsync(buffer)
  const docXml = await zip.file('word/document.xml')?.async('string')
  if (!docXml) throw new Error('Invalid .docx archive: missing word/document.xml')

  const bodyMatch = /<w:body[^>]*>([\s\S]*)<\/w:body>/.exec(docXml)
  const body = bodyMatch ? bodyMatch[1]! : docXml
  const blocks: DocxBlock[] = []
  let idx = 0

  const topNodes = extractTopLevelBodyNodes(body)
  for (const node of topNodes) {
    if (node.tag === 'w:tbl') {
      const rows: string[][] = []
      for (const tr of node.xml.matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)) {
        const cells: string[] = []
        for (const tc of tr[1]!.matchAll(/<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g)) {
          cells.push(extractWordText(tc[1]!))
        }
        rows.push(cells)
      }
      blocks.push({
        index: idx++,
        type: 'table',
        text: rows.map((r) => r.join(' | ')).join('\n'),
        rows,
      })
    } else if (node.tag === 'w:p') {
      const styleMatch = /<w:pStyle\b[^>]*w:val="([^"]+)"/.exec(node.xml)
      const style = styleMatch?.[1] ?? ''
      const text = extractWordText(node.xml)
      const headingMatch = /^Heading(\d)$/i.exec(style)
      if (headingMatch) {
        blocks.push({
          index: idx++,
          type: 'heading',
          level: parseInt(headingMatch[1]!, 10),
          text,
        })
      } else if (/List/i.test(style) || /<w:numPr\b/.test(node.xml)) {
        blocks.push({ index: idx++, type: 'listItem', text })
      } else {
        blocks.push({ index: idx++, type: 'paragraph', text })
      }
    }
  }

  const comments: Array<{ id: string; author: string; date?: string; text: string }> = []
  const commentsXml = await zip.file('word/comments.xml')?.async('string')
  if (commentsXml) {
    for (const m of commentsXml.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
      const attrs = m[1]!
      const id = /w:id="([^"]*)"/.exec(attrs)?.[1] ?? ''
      const author = /w:author="([^"]*)"/.exec(attrs)?.[1] ?? ''
      const date = /w:date="([^"]*)"/.exec(attrs)?.[1]
      comments.push({ id, author, ...(date ? { date } : {}), text: extractWordText(m[2]!) })
    }
  }

  const properties: Record<string, string> = {}
  const coreXml = await zip.file('docProps/core.xml')?.async('string')
  if (coreXml) {
    for (const field of ['title', 'subject', 'creator', 'description', 'lastModifiedBy', 'created', 'modified']) {
      const m = new RegExp(`<(?:dc|cp|dcterms):${field}[^>]*>([\\s\\S]*?)<\\/(?:dc|cp|dcterms):${field}>`).exec(coreXml)
      if (m?.[1]?.trim()) properties[field] = unescapeXml(m[1].trim())
    }
  }

  const headersFooters: Array<{ part: string; text: string }> = []
  for (const name of Object.keys(zip.files)) {
    if (/^word\/(header|footer)\d+\.xml$/i.test(name)) {
      const partXml = await zip.file(name)!.async('string')
      const text = extractWordText(partXml).trim()
      if (text) headersFooters.push({ part: name, text })
    }
  }

  const missingMediaTargets: string[] = []
  const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('string')
  if (relsXml) {
    for (const rel of relsXml.matchAll(/<Relationship\b([^>]+)\/>/g)) {
      const attrs = rel[1]!
      const target = /Target="([^"]+)"/.exec(attrs)?.[1]
      const targetMode = /TargetMode="([^"]+)"/.exec(attrs)?.[1]
      if (!target || targetMode === 'External' || /^https?:\/\//i.test(target)) continue
      const normalizedTarget = target.startsWith('/')
        ? target.slice(1)
        : `word/${target.replace(/^\.\//, '')}`
      if (normalizedTarget.startsWith('word/media/') && !zip.file(normalizedTarget)) {
        missingMediaTargets.push(normalizedTarget)
      }
    }
  }

  return { blocks, comments, properties, headersFooters, missingMediaTargets }
}

function extractTopLevelBodyNodes(body: string): Array<{ tag: 'w:p' | 'w:tbl'; xml: string }> {
  const nodes: Array<{ tag: 'w:p' | 'w:tbl'; xml: string }> = []
  let pos = 0
  while (pos < body.length) {
    const nextP = body.indexOf('<w:p', pos)
    const nextTbl = body.indexOf('<w:tbl', pos)
    if (nextP === -1 && nextTbl === -1) break
    const isTbl = nextTbl !== -1 && (nextP === -1 || nextTbl < nextP)
    const start = isTbl ? nextTbl : nextP
    const tag: 'w:p' | 'w:tbl' = isTbl ? 'w:tbl' : 'w:p'
    const afterTag = body[start + tag.length + 1]
    if (afterTag !== '>' && afterTag !== ' ' && afterTag !== '/' && afterTag !== '\n' && afterTag !== '\r') {
      pos = start + tag.length + 1
      continue
    }
    const closeToken = `</${tag}>`
    const openRe = new RegExp(`<${tag}(?=[\\s>/])`, 'g')
    const closeRe = new RegExp(`</${tag}>`, 'g')
    let depth = 0
    let cursor = start
    let end = -1
    while (cursor < body.length) {
      openRe.lastIndex = cursor
      closeRe.lastIndex = cursor
      const o = openRe.exec(body)
      const c = closeRe.exec(body)
      if (!c) break
      if (o && o.index < c.index) {
        const tagEnd = body.indexOf('>', o.index)
        if (tagEnd !== -1 && body[tagEnd - 1] === '/') {
          cursor = tagEnd + 1
          if (depth === 0) {
            end = tagEnd + 1
            break
          }
          continue
        }
        depth++
        cursor = (tagEnd === -1 ? o.index : tagEnd) + 1
      } else {
        depth--
        cursor = c.index + closeToken.length
        if (depth <= 0) {
          end = cursor
          break
        }
      }
    }
    if (end === -1) break
    nodes.push({ tag, xml: body.slice(start, end) })
    pos = end
  }
  return nodes
}

function extractWordText(xml: string): string {
  const parts: string[] = []
  for (const m of xml.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>/g)) {
    if (m[1] !== undefined) parts.push(unescapeXml(m[1]))
    else if (m[0].startsWith('<w:tab')) parts.push('\t')
    else parts.push('\n')
  }
  return parts.join('')
}

/**
 * Generates a spec-compliant `.xlsx` workbook archive from sheet specs.
 */
export async function buildXlsxBuffer(
  sheets: SheetSpec[],
  opts: { header?: boolean } = {},
): Promise<{ buffer: Buffer; sheetNames: string[]; cellCount: number }> {
  const normalizedSheets = sheets.length > 0 ? sheets : [{ name: 'Sheet1', rows: [] }]
  const sharedStrings: string[] = []
  const stringMap = new Map<string, number>()

  const intern = (value: string): number => {
    const existing = stringMap.get(value)
    if (existing !== undefined) return existing
    const idx = sharedStrings.length
    sharedStrings.push(value)
    stringMap.set(value, idx)
    return idx
  }

  let totalCells = 0
  const zip = new JSZip()

  const sheetXmlEntries: Array<{ idx: number; name: string; xml: string }> = []
  for (let sIdx = 0; sIdx < normalizedSheets.length; sIdx++) {
    const sheet = normalizedSheets[sIdx]!
    const safeSheetName = (sheet.name || `Sheet${sIdx + 1}`)
      .replace(/[\\/*?:[\]]/g, '_')
      .slice(0, 31)
    let maxCol = 0
    const rowXmls: string[] = []

    for (let rIdx = 0; rIdx < sheet.rows.length; rIdx++) {
      const row = sheet.rows[rIdx]!
      if (row.length > maxCol) maxCol = row.length
      const cellXmls: string[] = []
      for (let cIdx = 0; cIdx < row.length; cIdx++) {
        const val = row[cIdx]
        if (val === null || val === undefined || val === '') continue
        totalCells++
        const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`
        const styleAttr = opts.header && rIdx === 0 ? ' s="1"' : ''
        if (typeof val === 'number' && Number.isFinite(val)) {
          cellXmls.push(`<c r="${ref}"${styleAttr}><v>${val}</v></c>`)
        } else if (typeof val === 'boolean') {
          cellXmls.push(`<c r="${ref}" t="b"${styleAttr}><v>${val ? 1 : 0}</v></c>`)
        } else {
          const text = String(val)
          if (text.startsWith('=')) {
            cellXmls.push(`<c r="${ref}"${styleAttr}><f>${escapeXml(text.slice(1))}</f></c>`)
          } else {
            const sst = intern(text)
            cellXmls.push(`<c r="${ref}" t="s"${styleAttr}><v>${sst}</v></c>`)
          }
        }
      }
      if (cellXmls.length > 0) {
        rowXmls.push(`<row r="${rIdx + 1}">${cellXmls.join('')}</row>`)
      }
    }

    const rowCount = Math.max(sheet.rows.length, 1)
    const colCount = Math.max(maxCol, 1)
    const usedRange = `A1:${colIndexToLetter(colCount - 1)}${rowCount}`
    const sheetViews = opts.header
      ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
      : `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`
    const autoFilter =
      opts.header && sheet.rows.length > 0 && maxCol > 0
        ? `<autoFilter ref="${usedRange}"/>`
        : ''

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="${usedRange}"/>
  ${sheetViews}
  <sheetData>${rowXmls.join('')}</sheetData>
  ${autoFilter}
</worksheet>`

    sheetXmlEntries.push({ idx: sIdx + 1, name: safeSheetName, xml: sheetXml })
    zip.file(`xl/worksheets/sheet${sIdx + 1}.xml`, sheetXml)
  }

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">
  ${sharedStrings.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('')}
</sst>`

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
</styleSheet>`

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetXmlEntries.map((s) => `<sheet name="${escapeXml(s.name)}" sheetId="${s.idx}" r:id="rId${s.idx}"/>`).join('\n    ')}
  </sheets>
</workbook>`

  const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetXmlEntries.map((s) => `<Relationship Id="rId${s.idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.idx}.xml"/>`).join('\n  ')}
  <Relationship Id="rId${sheetXmlEntries.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId${sheetXmlEntries.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${sheetXmlEntries.map((s) => `<Override PartName="/xl/worksheets/sheet${s.idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('\n  ')}
</Types>`

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`

  zip.file('[Content_Types].xml', contentTypes)
  zip.file('_rels/.rels', rootRels)
  zip.file('xl/workbook.xml', workbookXml)
  zip.file('xl/_rels/workbook.xml.rels', wbRelsXml)
  zip.file('xl/styles.xml', stylesXml)
  zip.file('xl/sharedStrings.xml', sharedStringsXml)

  const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  return {
    buffer,
    sheetNames: sheetXmlEntries.map((s) => s.name),
    cellCount: totalCells,
  }
}

export interface ParsedSheetCell {
  ref: string
  row: number
  col: number
  value: ScalarCell
  formula?: string
  type: 'number' | 'text' | 'boolean' | 'error' | 'empty'
}

export interface ParsedWorkbook {
  sheets: Array<{
    name: string
    path: string
    cells: ParsedSheetCell[]
    maxRow: number
    maxCol: number
  }>
}

/**
 * Parses an `.xlsx` workbook archive into worksheets, cell values, and formulas.
 */
export async function readXlsxBuffer(buffer: Buffer): Promise<ParsedWorkbook> {
  const zip = await JSZip.loadAsync(buffer)
  const wbXml = await zip.file('xl/workbook.xml')?.async('string')
  if (!wbXml) throw new Error('Invalid .xlsx archive: missing xl/workbook.xml')

  const relsXml = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? ''
  const relTargets = new Map<string, string>()
  for (const m of relsXml.matchAll(/<Relationship\b([^>]+)\/>/g)) {
    const id = /Id="([^"]+)"/.exec(m[1]!)?.[1]
    const target = /Target="([^"]+)"/.exec(m[1]!)?.[1]
    if (id && target) {
      relTargets.set(id, target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\//, '')}`)
    }
  }

  const sharedStrings: string[] = []
  const sstXml = await zip.file('xl/sharedStrings.xml')?.async('string')
  if (sstXml) {
    for (const si of sstXml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)) {
      const texts: string[] = []
      for (const t of si[1]!.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)) {
        texts.push(unescapeXml(t[1]!))
      }
      sharedStrings.push(texts.join(''))
    }
  }

  const sheets: ParsedWorkbook['sheets'] = []
  for (const m of wbXml.matchAll(/<sheet\b([^>]+)\/>/g)) {
    const attrs = m[1]!
    const name = unescapeXml(/name="([^"]+)"/.exec(attrs)?.[1] ?? `Sheet${sheets.length + 1}`)
    const rId = /r:id="([^"]+)"/.exec(attrs)?.[1] ?? ''
    const path = relTargets.get(rId) ?? `xl/worksheets/sheet${sheets.length + 1}.xml`
    const sheetXml = await zip.file(path)?.async('string')
    const cells: ParsedSheetCell[] = []
    let maxRow = 0
    let maxCol = 0

    if (sheetXml) {
      for (const cm of sheetXml.matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
        const cAttrs = cm[1]!
        const inner = cm[2]!
        const ref = /r="([^"]+)"/.exec(cAttrs)?.[1]
        if (!ref) continue
        const pos = parseCellRef(ref)
        if (!pos) continue
        const tAttr = /t="([^"]+)"/.exec(cAttrs)?.[1] ?? ''
        const fMatch = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(inner)
        const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(inner)
        const isMatch = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(inner)

        const formula = fMatch ? `=${unescapeXml(fMatch[1]!)}` : undefined
        let value: ScalarCell = null
        let type: ParsedSheetCell['type'] = 'empty'

        if (tAttr === 's' && vMatch) {
          value = sharedStrings[parseInt(vMatch[1]!, 10)] ?? ''
          type = 'text'
        } else if (tAttr === 'inlineStr' && isMatch) {
          value = stripXmlTags(isMatch[1]!)
          type = 'text'
        } else if (tAttr === 'b' && vMatch) {
          value = vMatch[1] === '1'
          type = 'boolean'
        } else if (tAttr === 'e' && vMatch) {
          value = unescapeXml(vMatch[1]!)
          type = 'error'
        } else if (tAttr === 'str' && vMatch) {
          value = unescapeXml(vMatch[1]!)
          type = 'text'
        } else if (vMatch) {
          const num = Number(vMatch[1])
          if (!Number.isNaN(num)) {
            value = num
            type = 'number'
          } else {
            value = unescapeXml(vMatch[1]!)
            type = 'text'
          }
        }

        if (pos.row + 1 > maxRow) maxRow = pos.row + 1
        if (pos.col + 1 > maxCol) maxCol = pos.col + 1
        cells.push({
          ref,
          row: pos.row,
          col: pos.col,
          value,
          ...(formula ? { formula } : {}),
          type,
        })
      }
    }

    sheets.push({ name, path, cells, maxRow, maxCol })
  }

  return { sheets }
}

const EMU_PER_PX = 9525
const SLIDE_W_PX = 1280
const SLIDE_H_PX = 720
const SLIDE_W_EMU = SLIDE_W_PX * EMU_PER_PX
const SLIDE_H_EMU = SLIDE_H_PX * EMU_PER_PX

export function convertEmu(emu: number, units: 'emu' | 'pt' | 'px' | 'cm' | 'in'): number {
  switch (units) {
    case 'pt':
      return Number((emu / 12700).toFixed(2))
    case 'px':
      return Number((emu / 9525).toFixed(2))
    case 'cm':
      return Number((emu / 360000).toFixed(3))
    case 'in':
      return Number((emu / 914400).toFixed(3))
    default:
      return Math.round(emu)
  }
}

/**
 * Generates a spec-compliant 16:9 `.pptx` archive from page specs.
 */
export async function buildPptxBuffer(pages: PageSpec[]): Promise<{ buffer: Buffer; slideCount: number }> {
  const safePages = pages.length > 0 ? pages : [{ title: 'Untitled Slide', elements: [] }]
  const zip = new JSZip()

  const slideContentTypes: string[] = []
  const presRels: string[] = []
  const sldIds: string[] = []

  for (let i = 0; i < safePages.length; i++) {
    const slideNum = i + 1
    const page = safePages[i]!
    zip.file(`ppt/slides/slide${slideNum}.xml`, renderSlideXml(page))
    zip.file(
      `ppt/slides/_rels/slide${slideNum}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
    )
    slideContentTypes.push(
      `<Override PartName="/ppt/slides/slide${slideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    )
    presRels.push(
      `<Relationship Id="rId${slideNum + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${slideNum}.xml"/>`,
    )
    sldIds.push(`<p:sldId id="${256 + i}" r:id="rId${slideNum + 1}"/>`)
  }

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  ${slideContentTypes.join('\n  ')}
</Types>`,
  )

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  )

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIds.join('')}</p:sldIdLst>
  <p:sldSz cx="${SLIDE_W_EMU}" cy="${SLIDE_H_EMU}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`,
  )

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  ${presRels.join('\n  ')}
</Relationships>`,
  )

  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`,
  )

  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,
  )

  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>`,
  )

  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
  )

  zip.file(
    'ppt/theme/theme1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="NidoOffice">
  <a:themeElements>
    <a:clrScheme name="NidoOffice">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="334155"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="0EA5E9"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="F59E0B"/></a:accent4>
      <a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="EC4899"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="NidoOffice">
      <a:majorFont><a:latin typeface="Calibri"/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="NidoOffice"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>
  </a:themeElements>
</a:theme>`,
  )

  const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  return { buffer, slideCount: safePages.length }
}

export function renderSlideXml(page: PageSpec): string {
  const shapes: string[] = []
  const elements =
    page.elements && page.elements.length > 0
      ? page.elements
      : page.title
        ? [{ kind: 'text', x: 64, y: 64, w: 1152, h: 96, text: page.title, fontSize: 36, bold: true }]
        : []

  for (let i = 0; i < elements.length; i++) {
    const el = elements[i]!
    const id = i + 2
    const x = Math.round((el.x ?? 64) * EMU_PER_PX)
    const y = Math.round((el.y ?? 64 + i * 96) * EMU_PER_PX)
    const w = Math.round((el.w ?? 600) * EMU_PER_PX)
    const h = Math.round((el.h ?? 80) * EMU_PER_PX)
    const fillHex = normalizeHex(el.fill)
    const colorHex = normalizeHex(el.color) ?? '0F172A'
    const sz = Math.round((el.fontSize ?? 20) * 100)
    const fillXml = fillHex
      ? `<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`
      : '<a:noFill/>'

    const lines = String(el.text ?? '').split('\n')
    const pXml = lines
      .map(
        (line) =>
          `<a:p><a:r><a:rPr lang="en-US" sz="${sz}"${el.bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
      )
      .join('')

    shapes.push(`<p:sp>
      <p:nvSpPr><p:cNvPr id="${id}" name="Element ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}</p:spPr>
      <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${pXml}</p:txBody>
    </p:sp>`)
  }

  const bgHex = normalizeHex(page.background)
  const bgXml = bgHex
    ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
    : ''

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>${bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${shapes.join('\n      ')}
    </p:spTree>
  </p:cSld>
</p:sld>`
}

function normalizeHex(raw?: string): string | null {
  if (!raw) return null
  const m = /^#?([0-9a-fA-F]{6})$/.exec(raw.trim())
  return m ? m[1]!.toUpperCase() : null
}

/**
 * Parses slides, elements, geometry, and speaker notes from a `.pptx` archive.
 */
export async function readPptxBuffer(
  buffer: Buffer,
  units: 'emu' | 'pt' | 'px' | 'cm' | 'in' = 'emu',
): Promise<{
  slideWidth: number
  slideHeight: number
  units: string
  slides: SlideSummary[]
}> {
  const zip = await JSZip.loadAsync(buffer)
  const presXml = await zip.file('ppt/presentation.xml')?.async('string')
  if (!presXml) throw new Error('Invalid .pptx archive: missing ppt/presentation.xml')

  const szMatch = /<p:sldSz\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(presXml)
  const rawW = szMatch ? parseInt(szMatch[1]!, 10) : SLIDE_W_EMU
  const rawH = szMatch ? parseInt(szMatch[2]!, 10) : SLIDE_H_EMU

  const relsXml = (await zip.file('ppt/_rels/presentation.xml.rels')?.async('string')) ?? ''
  const relMap = new Map<string, string>()
  for (const m of relsXml.matchAll(/<Relationship\b([^>]+)\/>/g)) {
    const id = /Id="([^"]+)"/.exec(m[1]!)?.[1]
    const target = /Target="([^"]+)"/.exec(m[1]!)?.[1]
    if (id && target) {
      relMap.set(id, target.startsWith('/') ? target.slice(1) : `ppt/${target.replace(/^\.\//, '')}`)
    }
  }

  const orderedSlidePaths: string[] = []
  for (const m of presXml.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)) {
    const p = relMap.get(m[1]!)
    if (p) orderedSlidePaths.push(p)
  }
  if (orderedSlidePaths.length === 0) {
    for (const name of Object.keys(zip.files).sort()) {
      if (/^ppt\/slides\/slide\d+\.xml$/.test(name)) orderedSlidePaths.push(name)
    }
  }

  const slides: SlideSummary[] = []
  for (let i = 0; i < orderedSlidePaths.length; i++) {
    const path = orderedSlidePaths[i]!
    const slideXml = (await zip.file(path)?.async('string')) ?? ''
    const elements: SlideElementSummary[] = []

    let elCounter = 0
    for (const sp of slideXml.matchAll(/<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g)) {
      const inner = sp[1]!
      const idNum = /<p:cNvPr\b[^>]*id="([^"]+)"/.exec(inner)?.[1] ?? String(++elCounter)
      const off = /<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"/.exec(inner)
      const ext = /<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(inner)
      const texts: string[] = []
      for (const p of inner.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g)) {
        const line: string[] = []
        for (const t of p[1]!.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)) {
          line.push(unescapeXml(t[1]!))
        }
        if (line.length) texts.push(line.join(''))
      }
      elements.push({
        id: `e_${idNum}`,
        kind: texts.length ? 'text' : 'shape',
        text: texts.join('\n'),
        x: convertEmu(off ? parseInt(off[1]!, 10) : 0, units),
        y: convertEmu(off ? parseInt(off[2]!, 10) : 0, units),
        w: convertEmu(ext ? parseInt(ext[1]!, 10) : 0, units),
        h: convertEmu(ext ? parseInt(ext[2]!, 10) : 0, units),
      })
    }

    for (const pic of slideXml.matchAll(/<p:pic\b[^>]*>([\s\S]*?)<\/p:pic>/g)) {
      const inner = pic[1]!
      const idNum = /<p:cNvPr\b[^>]*id="([^"]+)"/.exec(inner)?.[1] ?? String(++elCounter)
      const off = /<a:off\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"/.exec(inner)
      const ext = /<a:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(inner)
      elements.push({
        id: `e_${idNum}`,
        kind: 'picture',
        text: '',
        x: convertEmu(off ? parseInt(off[1]!, 10) : 0, units),
        y: convertEmu(off ? parseInt(off[2]!, 10) : 0, units),
        w: convertEmu(ext ? parseInt(ext[1]!, 10) : 0, units),
        h: convertEmu(ext ? parseInt(ext[2]!, 10) : 0, units),
      })
    }

    const notesPath = `ppt/notesSlides/notesSlide${i + 1}.xml`
    const notesXml = await zip.file(notesPath)?.async('string')
    const notesText = notesXml
      ? [...notesXml.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)]
          .map((m) => unescapeXml(m[1]!))
          .join(' ')
          .trim()
      : undefined

    const title = elements.find((e) => e.text.trim())?.text.split('\n')[0] ?? `Slide ${i + 1}`
    slides.push({
      id: `s_${i}`,
      index: i,
      title,
      elements,
      ...(notesText ? { notes: notesText } : {}),
    })
  }

  return {
    slideWidth: convertEmu(rawW, units),
    slideHeight: convertEmu(rawH, units),
    units,
    slides,
  }
}

/**
 * Replaces a single 0-based slide inside an existing `.pptx` archive with a new PageSpec.
 */
export async function replaceSlideInPptx(
  buffer: Buffer,
  slideIndex: number,
  page: PageSpec,
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(buffer)
  const presXml = await zip.file('ppt/presentation.xml')?.async('string')
  if (!presXml) throw new Error('Invalid .pptx archive: missing ppt/presentation.xml')

  const relsXml = (await zip.file('ppt/_rels/presentation.xml.rels')?.async('string')) ?? ''
  const relMap = new Map<string, string>()
  for (const m of relsXml.matchAll(/<Relationship\b([^>]+)\/>/g)) {
    const id = /Id="([^"]+)"/.exec(m[1]!)?.[1]
    const target = /Target="([^"]+)"/.exec(m[1]!)?.[1]
    if (id && target) {
      relMap.set(id, target.startsWith('/') ? target.slice(1) : `ppt/${target.replace(/^\.\//, '')}`)
    }
  }

  const slidePaths: string[] = []
  for (const m of presXml.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)) {
    const p = relMap.get(m[1]!)
    if (p) slidePaths.push(p)
  }

  const targetPath = slidePaths[slideIndex]
  if (!targetPath) {
    throw new Error(`Slide index ${slideIndex} out of range (deck has ${slidePaths.length} slides)`)
  }
  zip.file(targetPath, renderSlideXml(page))
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

/**
 * Flattens nested JSON objects into dotted keys (`a.b.c`) for `{{key}}` template merging.
 */
export function flattenData(
  input: Record<string, unknown>,
  prefix = '',
): Record<string, string> {
  const out: Record<string, string> = {}
  for (const [k, v] of Object.entries(input)) {
    const fullKey = prefix ? `${prefix}.${k}` : k
    if (v !== null && typeof v === 'object' && !Array.isArray(v)) {
      Object.assign(out, flattenData(v as Record<string, unknown>, fullKey))
    } else if (v !== undefined) {
      out[fullKey] = v === null ? '' : String(v)
    }
  }
  return out
}

export interface MergeResult {
  buffer: Buffer
  usedKeys: string[]
  unusedKeys: string[]
  unresolvedPlaceholders: Array<{ key: string; location: string; reason: string }>
}

/**
 * Performs `{{key}}` template substitution across `.docx`, `.pptx`, or `.xlsx` archives.
 */
export async function mergeOoxmlTemplate(
  buffer: Buffer,
  ext: string,
  data: Record<string, unknown>,
): Promise<MergeResult> {
  const zip = await JSZip.loadAsync(buffer)
  const flat = flattenData(data)
  const used = new Set<string>()
  const unresolved: Array<{ key: string; location: string; reason: string }> = []

  const partPattern =
    ext === '.docx'
      ? /^word\/(document|header\d+|footer\d+)\.xml$/i
      : ext === '.pptx'
        ? /^ppt\/slides\/slide\d+\.xml$/i
        : /^xl\/(sharedStrings|worksheets\/sheet\d+)\.xml$/i

  for (const partName of Object.keys(zip.files)) {
    if (!partPattern.test(partName)) continue
    const file = zip.file(partName)
    if (!file) continue
    let xml = await file.async('string')

    // Merge consecutive text runs in Word/PPTX that split a single `{{key}}` token.
    if (ext === '.docx') {
      xml = xml.replace(/(\{\{[^{}<]*)(<\/w:t><\/w:r><w:r[^>]*>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t[^>]*>)([^{}<]*\}\})/g, '$1$3')
    } else if (ext === '.pptx') {
      xml = xml.replace(/(\{\{[^{}<]*)(<\/a:t><\/a:r><a:r[^>]*>(?:<a:rPr[^>]*\/>|<a:rPr[^>]*>[\s\S]*?<\/a:rPr>)?<a:t[^>]*>)([^{}<]*\}\})/g, '$1$3')
    }

    const updated = xml.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (match, rawKey: string) => {
      const cleanKey = stripXmlTags(rawKey).trim()
      if (Object.prototype.hasOwnProperty.call(flat, cleanKey)) {
        used.add(cleanKey)
        return escapeXml(flat[cleanKey]!)
      }
      unresolved.push({ key: cleanKey, location: partName, reason: 'no_key' })
      return match
    })

    if (updated !== xml) {
      zip.file(partName, updated)
    }
  }

  const outBuffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  const unusedKeys = Object.keys(flat).filter((k) => !used.has(k))
  return {
    buffer: outBuffer,
    usedKeys: [...used],
    unusedKeys,
    unresolvedPlaceholders: unresolved,
  }
}
