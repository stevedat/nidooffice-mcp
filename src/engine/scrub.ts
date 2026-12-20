import JSZip from 'jszip'

export type ScrubFormat = 'docx' | 'pptx' | 'xlsx'

export interface ScrubStats {
  format: ScrubFormat
  partsScrubbed: number
  textNodesScrubbed: number
  numericCellsScrubbed: number
  metadataFieldsScrubbed: number
  metadataPreserved: boolean
}

/**
 * Offline OOXML anonymizer for bug reports and compatibility reproduction.
 *
 * Replaces human text, personal metadata, and non-formula numbers while
 * preserving exact XML tag structure, styles, fonts, table grids, formulas,
 * and character width/diacritic height classes (including Vietnamese stacked
 * diacritics and CJK ideographs) so layout bugs still reproduce verbatim.
 */
export function scrubText(input: string): string {
  let out = ''
  for (const ch of input) {
    if (ch >= '0' && ch <= '9') {
      out += '8'
      continue
    }
    const cp = ch.codePointAt(0)!
    const isExtendedLatin = (cp >= 0x00c0 && cp <= 0x024f) || (cp >= 0x1e00 && cp <= 0x1eff)
    if (/\p{Lu}/u.test(ch)) {
      out += isExtendedLatin ? 'Ệ' : 'X'
    } else if (/\p{Ll}/u.test(ch)) {
      out += isExtendedLatin ? 'ệ' : 'x'
    } else if (/\p{Lo}/u.test(ch)) {
      out += '字'
    } else {
      out += ch
    }
  }
  return out
}

function decodeXmlEntities(raw: string): string {
  return raw
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

function encodeXmlText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

function scrubElementText(xml: string, tagPattern: string): { xml: string; count: number } {
  let count = 0
  const re = new RegExp(`(<(?:${tagPattern})(?:\\s[^>]*)?>)([\\s\\S]*?)(<\\/(?:${tagPattern})>)`, 'g')
  const next = xml.replace(re, (_m, open: string, body: string, close: string) => {
    if (!body) return `${open}${close}`
    count++
    const scrubbed = scrubText(decodeXmlEntities(body))
    return `${open}${encodeXmlText(scrubbed)}${close}`
  })
  return { xml: next, count }
}

function scrubNumericText(raw: string): string {
  return raw.replace(/[0-9]/g, '8')
}

function scrubXlsxWorksheet(xml: string): {
  xml: string
  textNodes: number
  numericCells: number
} {
  let textNodes = 0
  let numericCells = 0

  let next = xml.replace(/<is>([\s\S]*?)<\/is>/g, (match) => {
    const r = scrubElementText(match, 't')
    textNodes += r.count
    return r.xml
  })

  next = next.replace(/<c\b([^>]*)>([\s\S]*?)<\/c>/g, (full, attrs: string, inner: string) => {
    const tMatch = /\bt\s*=\s*["']([^"']*)["']/.exec(attrs)
    const cellType = tMatch ? tMatch[1] : undefined

    if (cellType === 'str') {
      const updated = inner.replace(/<v>([\s\S]*?)<\/v>/, (_m, val: string) => {
        textNodes++
        return `<v>${encodeXmlText(scrubText(decodeXmlEntities(val)))}</v>`
      })
      return `<c${attrs}>${updated}</c>`
    }

    if (cellType === undefined || cellType === 'n') {
      const updated = inner.replace(/<v>([^<]+)<\/v>/, (_m, val: string) => {
        numericCells++
        return `<v>${scrubNumericText(val)}</v>`
      })
      return `<c${attrs}>${updated}</c>`
    }

    return full
  })

  return { xml: next, textNodes, numericCells }
}

function scrubDocPropsCore(xml: string): { xml: string; fields: number } {
  let fields = 0
  let next = xml.replace(
    /(<(?:dc:creator|cp:lastModifiedBy)(?:\s[^>]*)?>)([\s\S]*?)(<\/(?:dc:creator|cp:lastModifiedBy)>)/g,
    (_m, open: string, _body: string, close: string) => {
      fields++
      return `${open}Author${close}`
    },
  )
  next = next.replace(
    /(<(?:dc:title|dc:subject|dc:description|cp:keywords|cp:category)(?:\s[^>]*)?>)([\s\S]*?)(<\/(?:dc:title|dc:subject|dc:description|cp:keywords|cp:category)>)/g,
    (_m, open: string, body: string, close: string) => {
      if (!body.trim()) return `${open}${close}`
      fields++
      return `${open}Anonymized${close}`
    },
  )
  return { xml: next, fields }
}

function scrubDocPropsApp(xml: string): { xml: string; fields: number } {
  let fields = 0
  const next = xml.replace(
    /(<(?:Company|Manager)(?:\s[^>]*)?>)([\s\S]*?)(<\/(?:Company|Manager)>)/g,
    (_m, open: string, body: string, close: string) => {
      if (!body.trim()) return `${open}${close}`
      fields++
      return `${open}Anonymized${close}`
    },
  )
  return { xml: next, fields }
}

function scrubDocPropsCustom(xml: string): { xml: string; fields: number } {
  let fields = 0
  const next = xml.replace(
    /(<(?:vt:lpwstr|vt:lpstr)(?:\s[^>]*)?>)([\s\S]*?)(<\/(?:vt:lpwstr|vt:lpstr)>)/g,
    (_m, open: string, body: string, close: string) => {
      if (!body.trim()) return `${open}${close}`
      fields++
      return `${open}${encodeXmlText(scrubText(decodeXmlEntities(body)))}${close}`
    },
  )
  return { xml: next, fields }
}

export async function scrubOoxmlBuffer(
  buffer: Buffer,
  format: ScrubFormat,
  options: { keepMetadata?: boolean } = {},
): Promise<{ buffer: Buffer; stats: ScrubStats }> {
  const zip = await JSZip.loadAsync(buffer)
  const keepMetadata = Boolean(options.keepMetadata)
  let partsScrubbed = 0
  let textNodesScrubbed = 0
  let numericCellsScrubbed = 0
  let metadataFieldsScrubbed = 0

  const entries = Object.keys(zip.files).filter((name) => !zip.files[name]?.dir)

  for (const name of entries) {
    if (!keepMetadata && name === 'docProps/core.xml') {
      const xml = await zip.file(name)!.async('string')
      const res = scrubDocPropsCore(xml)
      if (res.fields > 0) {
        zip.file(name, res.xml)
        partsScrubbed++
        metadataFieldsScrubbed += res.fields
      }
      continue
    }
    if (!keepMetadata && name === 'docProps/app.xml') {
      const xml = await zip.file(name)!.async('string')
      const res = scrubDocPropsApp(xml)
      if (res.fields > 0) {
        zip.file(name, res.xml)
        partsScrubbed++
        metadataFieldsScrubbed += res.fields
      }
      continue
    }
    if (!keepMetadata && name === 'docProps/custom.xml') {
      const xml = await zip.file(name)!.async('string')
      const res = scrubDocPropsCustom(xml)
      if (res.fields > 0) {
        zip.file(name, res.xml)
        partsScrubbed++
        metadataFieldsScrubbed += res.fields
      }
      continue
    }

    if (format === 'docx') {
      const isWordBodyPart =
        /^word\/(?:document|header\d+|footer\d+|footnotes|endnotes|comments\w*)\.xml$/.test(name)
      const isChartPart = /^word\/charts\/chart\d+\.xml$/.test(name)
      if (isWordBodyPart) {
        let xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 'w:t|w:delText')
        xml = res.xml
        textNodesScrubbed += res.count
        let metaHits = 0
        if (!keepMetadata) {
          xml = xml.replace(/\bw:author="[^"]*"/g, () => {
            metaHits++
            return 'w:author="Author"'
          })
          xml = xml.replace(/\bw:initials="[^"]*"/g, () => {
            metaHits++
            return 'w:initials="A"'
          })
          metadataFieldsScrubbed += metaHits
        }
        if (res.count > 0 || metaHits > 0) {
          zip.file(name, xml)
          partsScrubbed++
        }
      } else if (isChartPart) {
        const xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 'a:t')
        if (res.count > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.count
        }
      }
    } else if (format === 'xlsx') {
      if (name === 'xl/sharedStrings.xml') {
        const xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 't')
        if (res.count > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.count
        }
      } else if (/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) {
        const xml = await zip.file(name)!.async('string')
        const res = scrubXlsxWorksheet(xml)
        if (res.textNodes > 0 || res.numericCells > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.textNodes
          numericCellsScrubbed += res.numericCells
        }
      } else if (/^xl\/comments\d*\.xml$/.test(name)) {
        let xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 't')
        xml = res.xml
        textNodesScrubbed += res.count
        let metaHits = 0
        if (!keepMetadata) {
          xml = xml.replace(/<author>[\s\S]*?<\/author>/g, () => {
            metaHits++
            return '<author>Author</author>'
          })
          metadataFieldsScrubbed += metaHits
        }
        if (res.count > 0 || metaHits > 0) {
          zip.file(name, xml)
          partsScrubbed++
        }
      } else if (/^xl\/charts\/chart\d+\.xml$/.test(name)) {
        const xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 'a:t')
        if (res.count > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.count
        }
      }
    } else if (format === 'pptx') {
      if (
        /^ppt\/(?:slides\/slide\d+|notesSlides\/notesSlide\d+|charts\/chart\d+)\.xml$/.test(name)
      ) {
        const xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 'a:t')
        if (res.count > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.count
        }
      } else if (/^ppt\/comments\/comment\d+\.xml$/.test(name)) {
        const xml = await zip.file(name)!.async('string')
        const res = scrubElementText(xml, 'p:text')
        if (res.count > 0) {
          zip.file(name, res.xml)
          partsScrubbed++
          textNodesScrubbed += res.count
        }
      } else if (!keepMetadata && name === 'ppt/commentAuthors.xml') {
        let xml = await zip.file(name)!.async('string')
        let metaHits = 0
        xml = xml.replace(/\bname="[^"]*"/g, () => {
          metaHits++
          return 'name="Author"'
        })
        xml = xml.replace(/\binitials="[^"]*"/g, () => {
          metaHits++
          return 'initials="A"'
        })
        if (metaHits > 0) {
          zip.file(name, xml)
          partsScrubbed++
          metadataFieldsScrubbed += metaHits
        }
      }
    }
  }

  const out = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    streamFiles: false,
  })
  return {
    buffer: out,
    stats: {
      format,
      partsScrubbed,
      textNodesScrubbed,
      numericCellsScrubbed,
      metadataFieldsScrubbed,
      metadataPreserved: keepMetadata,
    },
  }
}
