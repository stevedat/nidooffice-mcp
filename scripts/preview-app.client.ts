import { App, applyDocumentTheme, applyHostStyleVariables } from '@modelcontextprotocol/ext-apps'

interface PreviewPayload {
  tool?: string
  title?: string
  filePath?: string
  format?: string
  revision?: string | null
  spaceRole?: string | null
  summary?: string
  metrics?: Array<{ label: string; value: string }>
  images?: Array<{ label: string; mimeType: string; data: string }>
  table?: { headers: string[]; rows: string[][] }
  excerpt?: string
  canOpenDesktop?: boolean
}

const root = document.getElementById('app')!
const app = new App({ name: 'NidoOffice Preview', version: '1.1.0' }, {})

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className?: string,
  text?: string,
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag)
  if (className) node.className = className
  if (text !== undefined) node.textContent = text
  return node
}

function renderLoading(args: Record<string, unknown> | undefined) {
  root.replaceChildren()
  const card = el('div', 'card')
  const file =
    typeof args?.file === 'string' ? args.file : typeof args?.folder === 'string' ? args.folder : ''
  card.append(
    el('div', 'header-title', 'NidoOffice'),
    el('div', 'muted', file ? `Loading ${file}...` : 'Loading document preview...'),
  )
  root.append(card)
}

function renderPreview(payload: PreviewPayload | undefined, fallbackText?: string) {
  root.replaceChildren()
  const card = el('div', 'card')

  if (!payload || typeof payload !== 'object') {
    card.append(
      el('div', 'header-title', 'NidoOffice'),
      el('pre', 'excerpt', fallbackText || 'No structured preview available.'),
    )
    root.append(card)
    return
  }

  const top = el('div', 'top-bar')
  const titleWrap = el('div', 'title-wrap')
  titleWrap.append(el('div', 'header-title', payload.title || payload.tool || 'NidoOffice'))
  if (payload.filePath) {
    titleWrap.append(el('div', 'file-path', payload.filePath))
  }
  top.append(titleWrap)

  const badges = el('div', 'badges')
  if (payload.format) {
    badges.append(el('span', 'badge', payload.format.toUpperCase()))
  }
  if (payload.spaceRole) {
    badges.append(el('span', `badge role-${payload.spaceRole}`, `Space: ${payload.spaceRole}`))
  }
  if (payload.revision) {
    const revBtn = el('button', 'badge badge-btn', `rev:${payload.revision}`)
    revBtn.type = 'button'
    revBtn.title = 'Click to copy SHA-256 file revision (expected_revision)'
    revBtn.onclick = () => {
      void navigator.clipboard?.writeText(payload.revision!)
      revBtn.textContent = 'copied'
      setTimeout(() => {
        revBtn.textContent = `rev:${payload.revision}`
      }, 1200)
    }
    badges.append(revBtn)
  }
  if (payload.canOpenDesktop && payload.filePath) {
    const openBtn = el('button', 'action-btn', 'Open in NidoOffice')
    openBtn.type = 'button'
    openBtn.onclick = async () => {
      openBtn.disabled = true
      openBtn.textContent = 'Opening...'
      try {
        await app.callServerTool({ name: 'open', arguments: { file: payload.filePath } })
        openBtn.textContent = 'Opened'
      } catch {
        openBtn.textContent = 'Open failed'
      } finally {
        setTimeout(() => {
          openBtn.disabled = false
          openBtn.textContent = 'Open in NidoOffice'
        }, 1500)
      }
    }
    badges.append(openBtn)
  }
  top.append(badges)
  card.append(top)

  if (payload.summary) {
    card.append(el('div', 'summary', payload.summary))
  }

  if (payload.metrics && payload.metrics.length > 0) {
    const grid = el('div', 'metrics')
    for (const m of payload.metrics) {
      const box = el('div', 'metric')
      box.append(el('div', 'metric-label', m.label), el('div', 'metric-value', m.value))
      grid.append(box)
    }
    card.append(grid)
  }

  if (payload.images && payload.images.length > 0) {
    const gallery = el('div', 'gallery')
    for (const imgInfo of payload.images) {
      const fig = el('figure', 'page-fig')
      const img = document.createElement('img')
      img.className = 'page-img'
      img.alt = imgInfo.label
      img.src = `data:${imgInfo.mimeType};base64,${imgInfo.data}`
      fig.append(img, el('figcaption', 'muted', imgInfo.label))
      gallery.append(fig)
    }
    card.append(gallery)
  }

  if (payload.table && payload.table.headers.length > 0) {
    const wrap = el('div', 'table-wrap')
    const table = el('table', 'preview-table')
    const thead = el('thead')
    const htr = el('tr')
    for (const h of payload.table.headers) htr.append(el('th', undefined, h))
    thead.append(htr)
    table.append(thead)

    const tbody = el('tbody')
    for (const r of payload.table.rows) {
      const tr = el('tr')
      for (const cell of r) tr.append(el('td', undefined, cell))
      tbody.append(tr)
    }
    table.append(tbody)
    wrap.append(table)
    card.append(wrap)
  }

  if (payload.excerpt) {
    card.append(el('pre', 'excerpt', payload.excerpt))
  }

  root.append(card)
}

app.ontoolinput = ({ arguments: args }) => {
  renderLoading(args as Record<string, unknown> | undefined)
}

app.ontoolresult = (result) => {
  const structured = result.structuredContent as PreviewPayload | undefined
  const firstText = Array.isArray(result.content)
    ? result.content.find((c): c is { type: 'text'; text: string } => c.type === 'text')?.text
    : undefined
  renderPreview(structured, firstText)
}

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) applyDocumentTheme(ctx.theme)
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables)
}

void app.connect().then(() => {
  const ctx = app.getHostContext()
  if (ctx?.theme) applyDocumentTheme(ctx.theme)
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables)
})
