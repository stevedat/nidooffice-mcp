export interface GuideResource {
  uri: string
  domain: 'docs' | 'sheets' | 'slides'
  topic?: string
  name: string
  description: string
  content: string
}

const DOCS_GUIDE = `# NidoOffice Word (DOCX) Editing Guide

## Workflow
1. Call \`docs_read\` on the target \`.docx\` to obtain 0-based block indexes (\`blockIndexes\`), comments, styles, and tracked revisions.
2. Build a JSON array of atomic ops where every entry has an \`op\` field and a \`target\` (\`{ "blockIndexes": [n] }\` or \`{ "nodeType": "docHeading" | "docParagraph" | "docListItem" | "image" | "table", "headingLevel"?: 1..6 }\`).
3. Call \`docs_apply\` (pass \`dry_run: true\` first to validate without writing; pass \`track: true\` and \`author\` to record Word tracked changes).
4. Block indexes shift live within a single batch after inserts or deletes.
5. Verify with \`docs_check\` and optionally \`render\` for visual PNG review.

## Core Op Groups
- **Text & Formatting**: \`replace_text\`, \`find_replace\`, \`set_font\`, \`set_paragraph_format\`, \`set_style\`
- **Structure**: \`insert_block\`, \`delete_block\`, \`move_block\`, \`set_heading_level\`, \`insert_page_break\`
- **Tables**: \`insert_table\`, \`set_table_cell\`, \`add_table_row\`, \`delete_table_row\`, \`merge_table_cells\`
- **Media & Annotations**: \`insert_image\`, \`add_comment\`, \`reply_comment\`, \`resolve_comment\`, \`insert_footnote\`
- **Document & Sections**: \`set_header_footer\`, \`set_page_setup\`, \`set_properties\`

## Restricted HTML for \`create_docx\`
Supported tags: \`<h1>\`–\`<h6>\`, \`<p>\`, \`<br>\`, \`<strong>\`/\`<b>\`, \`<em>\`/\`<i>\`, \`<u>\`, \`<s>\`, \`<code>\`, \`<pre>\`, \`<blockquote>\`, \`<ul>\`, \`<ol>\`, \`<li>\`, \`<table>\`, \`<thead>\`, \`<tbody>\`, \`<tr>\`, \`<th>\`, \`<td>\`, \`<a>\`, \`<img>\`, \`<hr>\`.
`

const SHEETS_GUIDE = `# NidoOffice Excel (XLSX) Editing Guide

## Workflow
1. Call \`sheet_read\` to inspect sheet names, used ranges, raw values, and formulas (e.g. \`stats: true\` first for large workbooks).
2. For simple value/formula updates, call \`sheet_apply\` with \`cells\`:
   \`[{ "cell": "B2", "sheet": "Summary", "value": 42000, "style": { "numFmt": "#,##0", "bold": true } }]\`
   or \`{ "cell": "B5", "formula": "=SUM(B2:B4)" }\`.
3. For formatting, charts, filters, tables, freeze panes, validation, conditional formatting, or sheet structure changes, call \`sheet_apply\` with \`ops\` (workbook DSL array). Structural ops (insert/delete rows, columns, or sheets) should be sent in their own batch.
4. Run \`sheet_check\` to detect formula errors (\`#REF!\`, \`#DIV/0!\`, \`#NAME?\`, \`#VALUE!\`, \`#N/A\`), unevaluated formulas, broken named ranges, and \`###\` column width overflow.

## Core Workbook DSL Ops
- **Values & Formulas**: \`set_cells\`, \`clear_range\`, \`copy_range\`, \`auto_fill\`
- **Formatting**: \`format_range\`, \`set_column_widths\`, \`set_row_heights\`, \`merge_cells\`, \`unmerge_cells\`, \`add_conditional_format\`
- **Structure**: \`add_sheet\`, \`rename_sheet\`, \`delete_sheet\`, \`reorder_sheets\`, \`insert_rows\`, \`delete_rows\`, \`insert_cols\`, \`delete_cols\`
- **Data Features**: \`set_freeze_panes\`, \`set_auto_filter\`, \`add_table\`, \`add_data_validation\`, \`add_chart\`, \`add_defined_name\`, \`set_page_setup\`
`

const SLIDES_GUIDE = `# NidoOffice PowerPoint (PPTX) Editing Guide

## Workflow
1. For editing an existing deck: call \`slides_read\` to get slide ids (\`s_0\`, \`s_1\`, ...) and element ids (\`e_*\`), then call \`slides_apply\` with an \`ops\` array targeting \`{ "slide": <index | "s_n">, "el"?: "e_*" }\`.
2. Note that element ids can change after mutations; call \`slides_read\` again before issuing a second edit batch.
3. For creating a short deck (<= 5 slides): call \`create_pptx\` with \`ops\` or \`spec\`.
4. For longer or design-sensitive decks: follow the staged pipeline (\`deck_start\` -> \`deck_page\` per slide -> \`deck_build\` -> \`slides_audit\` + \`slides_render\` -> \`deck_replace\`).

## Core Op Groups
- **Deck & Slides**: \`addSlide\`, \`addSlideWithLayout\`, \`duplicateSlide\`, \`deleteSlide\`, \`reorderSlides\`, \`setSlideBackground\`
- **Elements**: \`addElement\`, \`addPicture\`, \`addTable\`, \`deleteElement\`, \`setTransform\`, \`setZOrder\`
- **Text & Style**: \`setText\`, \`setFill\`, \`setStroke\`, \`setTextStyle\`, \`setNotes\`
`

const SLIDES_DESIGN_GUIDE = `# Staged Presentation Design Workflow

1. **\`deck_start\`**: Write \`style.md\` (hex \`#RRGGBB\` palette, primary/accent fonts, layout vocabulary, visual direction) and \`outline.json\` (\`core_hook\` + ordered \`pages\` list with \`title\`, \`type\`, \`layout\`, \`brief\`, \`image_queries\`).
2. **\`deck_page\`**: Author one page spec at a time in strict outline order (\`index: 0, 1, 2, ...\`). Each page is checked against \`outline.json\` and \`style.md\` before being committed to \`pages/NN.json\`. Fix every finding before moving on.
3. **\`deck_build\`**: Compile all validated pages into \`<dir>/deck.pptx\` (or a custom \`out\` path).
4. **Quality Control**: Run \`slides_audit\` (overflow, overlap, off-slide bounds, distorted picture aspect ratio) and \`slides_render\` (visual PNG inspection).
5. **Targeted Fix Rounds**: Use \`deck_replace\` to rebuild only the slides that need layout adjustments without disturbing other slides (target at most 2 fix rounds).
`

const SLIDES_SPEC_GUIDE = `# Presentation Outline & Page Spec Schema

## Canvas
- Standard 16:9 canvas: **1280 x 720 px** (1 px = 9525 EMU; keep safe margins >= 48 px from slide edges).

## \`outline.json\`
\`\`\`json
{
  "core_hook": "One-sentence thesis of the presentation",
  "pages": [
    {
      "title": "Slide Title",
      "type": "cover | content | data | closing",
      "layout": "hero-center | split-two-col | kpi-grid | chart-callout | closing-cta",
      "brief": "Concrete facts, figures, and key takeaways for this slide",
      "image_queries": []
    }
  ]
}
\`\`\`

## \`pages/NN.json\` (One-Page Spec)
\`\`\`json
{
  "title": "Exact title matching outline entry",
  "type": "content",
  "layout": "split-two-col",
  "background": "#FFFFFF",
  "notes": "Optional speaker notes",
  "elements": [
    {
      "kind": "text | shape | image | table",
      "x": 64,
      "y": 48,
      "w": 1152,
      "h": 72,
      "text": "Heading or body copy",
      "fontSize": 32,
      "bold": true,
      "color": "#0F172A",
      "fill": "#F8FAFC"
    }
  ]
}
\`\`\`
`

export const GUIDE_RESOURCES: readonly GuideResource[] = [
  {
    uri: 'nidooffice://guide/docs',
    domain: 'docs',
    name: 'Word ops reference',
    description: 'Word (DOCX) editing workflow, docs_apply op groups, targets, and restricted HTML rules.',
    content: DOCS_GUIDE,
  },
  {
    uri: 'nidooffice://guide/sheets',
    domain: 'sheets',
    name: 'Excel ops reference',
    description: 'Excel (XLSX) editing workflow, sheet_apply cell patches, and workbook DSL ops.',
    content: SHEETS_GUIDE,
  },
  {
    uri: 'nidooffice://guide/slides',
    domain: 'slides',
    name: 'PowerPoint ops reference',
    description: 'PowerPoint (PPTX) editing workflow, slides_apply op groups, and target syntax.',
    content: SLIDES_GUIDE,
  },
  {
    uri: 'nidooffice://guide/slides/design',
    domain: 'slides',
    topic: 'design',
    name: 'Deck design guide',
    description: 'Staged presentation workflow: style sheet, outline, per-page specs, build, audit, and render.',
    content: SLIDES_DESIGN_GUIDE,
  },
  {
    uri: 'nidooffice://guide/slides/spec',
    domain: 'slides',
    topic: 'spec',
    name: 'Deck spec format',
    description: 'JSON schema for outline.json and one-page spec files used by deck_* and create_pptx tools.',
    content: SLIDES_SPEC_GUIDE,
  },
]

export function lookupEmbeddedGuide(domain: string, topic?: string): string | null {
  const normDomain = domain.trim().toLowerCase()
  const normTopic = topic?.trim().toLowerCase()
  if (normTopic) {
    const exact = GUIDE_RESOURCES.find(
      (g) => g.domain === normDomain && g.topic === normTopic,
    )
    if (exact) return exact.content
  }
  const base = GUIDE_RESOURCES.find((g) => g.domain === normDomain && !g.topic)
  return base?.content ?? null
}
