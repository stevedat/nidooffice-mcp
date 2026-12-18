# NidoOffice MCP Server

[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-stevedat-nidooffice-mcp-6044223b/badge.svg)](https://www.tensorblock.co/mcp/servers/github-stevedat-nidooffice-mcp-6044223b)

[![Glama MCP Server Score](https://glama.ai/mcp/servers/stevedat/nidooffice-mcp/badges/score.svg)](https://glama.ai/mcp/servers/stevedat/nidooffice-mcp)
[![License: MIT](https://img.shields.io/badge/License-MIT-10b981.svg)](LICENSE)
[![Node >= 20](https://img.shields.io/badge/Node-%3E%3D20-38bdf8.svg)](package.json)
[![MCP SDK](https://img.shields.io/badge/MCP-Model%20Context%20Protocol-6366f1.svg)](https://modelcontextprotocol.io)

Open-source (**MIT**) TypeScript **Model Context Protocol (MCP) server** for local-first Office document automation across **`.docx`, `.xlsx`, `.pptx`, `.pdf`, `.md`, `.html`, and `.csv`**.

Built directly on `@modelcontextprotocol/sdk`, `zod`, and `jszip`, this repository contains the complete MCP server implementation: **33 tools**, **5 MCP guide resources (`nidooffice://guide/*`)**, **3 workflow prompts**, **stdio** and **Streamable HTTP** transports, per-session file transfer endpoints, path-boundary sandboxing, and SSRF protection.

---

## Architecture: Dual-Engine Execution

All MCP protocol handling, schema validation, staged deck orchestration, and security guards live directly inside `src/` in this repository:

| Engine Mode | How It Works | Included Capabilities |
| :--- | :--- | :--- |
| **Built-in Standalone Engine** *(Zero external dependencies — works in pure Node.js & Docker)* | Pure TypeScript OOXML/ZIP & text engine (`src/engine/standalone.ts`, `src/engine/ooxml.ts`) powered by `jszip`. | **20 tools out of the box:** `info`, `create_docx`, `docs_read`, `docs_check`, `create_xlsx`, `sheet_read`, `sheet_check`, `create_pptx`, `slides_read`, `slides_audit`, `slides_check`, `slides_replace`, `deck_start`, `deck_page`, `deck_build`, `deck_replace`, `merge`, `convert` (CSV/XLSX/DOCX/PPTX/MD/HTML), `guide`, `capabilities`, plus all 5 `nidooffice://guide/*` resources and 3 prompts. |
| **Optional Local NidoOffice CLI Engine** *(Automatic when installed)* | Auto-discovers the local `nidooffice` CLI (`NIDOOFFICE_CLI`, `~/.nidooffice/launcher`, OS install paths, or `PATH`) and invokes individual document commands (`nidooffice <cmd> --json`). | Unlocks all **33 tools** with full native fidelity: byte-preserving OOXML round-trip edit batches (`docs_apply`, `sheet_apply`, `slides_apply`), Rust spreadsheet formula engine, PDFium extraction & compression (`pdf_read`, `pdf_compress`), Chromium visual PNG rendering & PDF printing (`render`, `slides_render`, `create_pdf`), legacy format conversion, desktop editor bridge (`open`, `selection`), and opt-in cloud helpers (`search`, `image`, `media`). |

Control engine selection at any time with `--engine auto` (default), `--engine standalone`, or `--engine cli` (or `NIDOOFFICE_ENGINE`).

---

## Quick Start

### Run with `npx` (stdio)

```bash
npx -y github:stevedat/nidooffice-mcp
```

### Run with Docker

```bash
docker build -t nidooffice-mcp .
docker run -i --rm -v "$(pwd):/workspace" -e NIDOOFFICE_ALLOWED_ROOTS=/workspace nidooffice-mcp
```

### Build from Source

```bash
git clone https://github.com/stevedat/nidooffice-mcp.git
cd nidooffice-mcp
npm install
npm run build
node dist/cli.js --help
```

### Client Configuration (`mcpServers` JSON)

Compatible with **Claude Desktop, Claude Code, Cursor, Windsurf, Codex, Gemini CLI, Antigravity, Kiro**, and any standard MCP client:

```json
{
  "mcpServers": {
    "nidooffice": {
      "command": "npx",
      "args": ["-y", "github:stevedat/nidooffice-mcp"]
    }
  }
}
```

**Claude Code CLI:**
```bash
claude mcp add --transport stdio nidooffice -- npx -y github:stevedat/nidooffice-mcp
```

**Streamable HTTP Mode (Remote Clients & Containers):**
```bash
node dist/cli.js --http 3845 --host 127.0.0.1 --token your-secret-token
```

HTTP endpoints:
- `POST / GET / DELETE /mcp` — MCP Streamable HTTP transport (per-session scratch isolation)
- `PUT /files/<filename>` or `POST /files?name=<filename>` — Upload input files and receive a session-scoped URL
- `GET /files/<id>/<filename>` — Download generated output documents
- `GET /health` — Server health and active session count

### Optional: Unlock Full Native Engine (Free Standard Edition)

Install the optional local **NidoOffice** CLI/desktop engine for macOS, Windows, or Linux to enable Chromium visual rendering, PDFium tools, Rust formula evaluation, and byte-preserving `*_apply` batches:

- **macOS (Homebrew):** `brew install --cask stevedat/tap/nidooffice`
- **macOS / Windows / Linux (`.dmg`, `.exe`, `.deb`, `.AppImage`):** [Latest Releases](https://github.com/stevedat/nidooffice-releases/releases/latest)

---

## MCP Tools (33)

| Domain | Tool | Standalone | With NidoOffice CLI | Description |
| :--- | :--- | :---: | :---: | :--- |
| **General** | `info` | ✅ | ✅ | Document metadata, sheet/slide/block/word counts, PDF page count |
| **General** | `convert` | ✅ *(text/OOXML)* | ✅ *(+PDF/legacy)* | Cross-format conversion (`docx`, `xlsx`, `pptx`, `pdf`, `md`, `html`, `csv`) |
| **General** | `merge` | ✅ | ✅ | Fill `{{key}}` placeholders in `.docx`, `.pptx`, or `.xlsx` templates |
| **General** | `guide` | ✅ | ✅ | Structured editing op references and deck design/spec guides |
| **General** | `capabilities` | ✅ | ✅ | Runtime engine status, standalone tools, and CLI/provider detection |
| **General** | `render` | — | ✅ | Render pages of any document to PNG and attach preview images |
| **Word** | `create_docx` | ✅ | ✅ | Build `.docx` from Markdown, HTML, or `.md`/`.html` files |
| **Word** | `docs_read` | ✅ | ✅ | Inspect 0-based blocks (headings, paragraphs, lists, tables, comments, properties) |
| **Word** | `docs_check` | ✅ | ✅ | Audit empty headings, missing images, stale TOCs, and broken references |
| **Word** | `docs_apply` | — | ✅ | Atomic structured edit ops with optional tracked changes and `dry_run` |
| **Excel** | `create_xlsx` | ✅ | ✅ | Build `.xlsx` from 2-D arrays, multi-sheet objects, `.csv`, or `.json` |
| **Excel** | `sheet_read` | ✅ | ✅ | Read cells, formulas, ranges, sheet stats, and filtered cell kinds |
| **Excel** | `sheet_check` | ✅ | ✅ | Audit formula errors (`#REF!`, `#DIV/0!`, `#NAME?`, etc.) and broken references |
| **Excel** | `sheet_apply` | — | ✅ | Patch cells or run workbook DSL ops (charts, styles, filters, tables) |
| **PowerPoint** | `create_pptx` | ✅ *(spec/dir)* | ✅ *(+ops/render)* | Build `.pptx` from deck spec JSON, spec directory, or slide ops |
| **PowerPoint** | `slides_read` | ✅ | ✅ | Inspect slides (`s_n`), elements (`e_*`), text, notes, and EMU/px/pt geometry |
| **PowerPoint** | `slides_audit` | ✅ | ✅ | Geometry audit for out-of-bounds elements, overlaps, and layout defects |
| **PowerPoint** | `slides_check` | ✅ | ✅ | Validate `outline.json` and one-page specs against `style.md` hex palette |
| **PowerPoint** | `slides_replace` | ✅ | ✅ | Rebuild a single 0-based slide from a page spec while preserving other slides |
| **PowerPoint** | `deck_start` | ✅ | ✅ | Stage 1: write & validate `style.md` + `outline.json` |
| **PowerPoint** | `deck_page` | ✅ | ✅ | Stage 2: validate & commit one slide spec at a time in outline order |
| **PowerPoint** | `deck_build` | ✅ | ✅ | Stage 3: compile validated deck folder into `.pptx` |
| **PowerPoint** | `deck_replace` | ✅ | ✅ | Fix round: rewrite, validate, and rebuild one slide in a built deck |
| **PowerPoint** | `slides_apply` | — | ✅ | Atomic slide edit ops (`setText`, `addElement`, `addPicture`, `setTransform`, etc.) |
| **PowerPoint** | `slides_render` | — | ✅ | Render `.pptx` slides to PNG images and attach previews in tool output |
| **PDF** | `create_pdf` | — | ✅ | Print Office, Markdown, or HTML documents to PDF |
| **PDF** | `pdf_read` | — | ✅ | Extract page-by-page PDF text layer and metadata via PDFium |
| **PDF** | `pdf_compress` | — | ✅ | Compress PDF images and streams to a target MB or quality level |
| **Desktop** | `open` *(stdio)* | — | ✅ | Open a document in NidoOffice at a specific slide, block, range, or page |
| **Desktop** | `selection` *(stdio)* | — | ✅ | Read the user's active editor selection in an open NidoOffice tab |
| **Cloud** | `search` | — | ✅ *(opt-in)* | Optional web/image search via user-configured provider |
| **Cloud** | `image` | — | ✅ *(opt-in)* | Optional AI image generation/editing via user-configured provider |
| **Cloud** | `media` | — | ✅ *(opt-in)* | Optional image/audio/video analysis via user-configured provider |

---

## MCP Resources & Prompts

### Resources
- `nidooffice://guide/docs` — Word (`docs_apply`) op reference & restricted HTML rules
- `nidooffice://guide/sheets` — Excel (`sheet_apply`) cell patches & workbook DSL reference
- `nidooffice://guide/slides` — PowerPoint (`slides_apply`) op groups & target syntax
- `nidooffice://guide/slides/design` — Staged presentation design workflow
- `nidooffice://guide/slides/spec` — JSON schema for `outline.json` and `pages/NN.json`

### Prompts
- `create-presentation` — End-to-end staged presentation creation & audit workflow
- `audit-document` — Inspect and audit a `.docx`, `.xlsx`, or `.pptx` file for defects
- `fill-template` — Strict `{{key}}` mail-merge workflow with verification

---

## Security & Configuration

- **Local-First by Default:** All built-in standalone tools and local document CLI operations run entirely on-device without accounts or cloud uploads. Only the opt-in `search`, `image`, and `media` tools carry `openWorldHint: true`.
- **Filesystem Allowlist (`NIDOOFFICE_ALLOWED_ROOTS`):** Set a path-delimited list of allowed directories (e.g. `NIDOOFFICE_ALLOWED_ROOTS=/workspace`) to confine every file read/write with symlink-aware canonical path verification.
- **HTTP Hardening:** Non-loopback `--http` binds refuse to start without `--token <secret>` (verified with constant-time comparison). Server-side URL downloads enforce DNS + IP blocklists against loopback, private RFC1918, link-local, and cloud metadata endpoints.

---

## Development & Testing

```bash
npm run typecheck   # Strict TypeScript check
npm run build       # Compile src/ -> dist/
npm test            # Run MCP protocol, standalone engine, security & HTTP test suite
```

## Agent Skill

A reusable Agent Skill is bundled at [`skills/nidooffice/SKILL.md`](skills/nidooffice/SKILL.md) for AI coding agents.

## Links

- **Documentation:** https://office.nido-holdings.com/ai-mcp
- **Optional NidoOffice Desktop/CLI Releases:** https://github.com/stevedat/nidooffice-releases
- **Issues:** https://github.com/stevedat/nidooffice-mcp/issues

## Glama MCP Directory

Browse all 33 tool schemas, check quality scores, or test online with [MCP Inspector](https://glama.ai/mcp/inspector) via our [Glama MCP listing](https://glama.ai/mcp/servers/stevedat/nidooffice-mcp):

[![NidoOffice MCP server](https://glama.ai/mcp/servers/stevedat/nidooffice-mcp/badges/card.svg)](https://glama.ai/mcp/servers/stevedat/nidooffice-mcp)
