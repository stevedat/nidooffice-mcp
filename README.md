# NidoOffice MCP Server & Agent Skill

[![License: MIT](https://img.shields.io/badge/License-MIT-10b981.svg)](LICENSE)
[![NidoOffice Releases](https://img.shields.io/github/v/release/stevedat/nidooffice-releases?label=NidoOffice&color=38bdf8)](https://github.com/stevedat/nidooffice-releases/releases/latest)

Open-source (MIT) Model Context Protocol (**MCP**) launcher, client configuration guide, and **Agent Skill** for **[NidoOffice](https://office.nido-holdings.com)** — giving AI coding agents (**Claude Code, Cursor, Codex, Claude Desktop, Windsurf, Gemini CLI, Copilot CLI, OpenCode, Antigravity, Kiro**) **33 local-first document tools** for **`.docx`, `.xlsx`, `.pptx`, `.pdf`, `.md`, `.html` and `.csv`**.

> **Note on licensing:** This repository (`bin/nidooffice-mcp.mjs`, configs, documentation and `skills/nidooffice/SKILL.md`) is licensed under the **MIT License**. It connects to the locally installed **NidoOffice** desktop application, whose **Standard Edition** is free proprietary software for personal, educational and commercial use (macOS, Windows, Linux — [downloads](https://github.com/stevedat/nidooffice-releases/releases/latest)).

---

## Why NidoOffice MCP?

- **100% Local-First & Private:** All document read, edit, convert, merge, render, audit and PDF tools run directly on your machine with no account and no cloud document upload.
- **Byte-Preserving OOXML Round-Trip:** Edits existing Word (`.docx`), Excel (`.xlsx`) and PowerPoint (`.pptx`) files via structured atomic op batches without destroying untouched tables, styles, headers, footers or charts.
- **Native Rust Spreadsheet Engine:** High-speed formula evaluation and `sheet_check` consistency audits (`xlsx-sidecar`).
- **Visual Verification Loop:** Agents can render any DOCX/XLSX/PPTX/PDF page to PNG (`render`, `slides_render`) and run automated PowerPoint geometry checks (`slides_audit` for text overflow, overlap, off-slide boxes, distorted images).
- **Dual Transport:** Runs over **`stdio`** (local agents) or **Streamable HTTP** (`nidooffice mcp --http <port> [--token <secret>]`).

---

## Quick Start

### 1. Install NidoOffice (Free Standard Edition)

- **macOS (Homebrew):** `brew install --cask stevedat/tap/nidooffice`
- **macOS / Windows / Linux (`.dmg`, `.exe`, `.deb`, `.AppImage`):** [Latest Release](https://github.com/stevedat/nidooffice-releases/releases/latest)

### 2. Register MCP Server in 1 Command

NidoOffice includes a built-in installer for 10 coding agents (`claude-code`, `codex`, `cursor`, `gemini-cli`, `copilot-cli`, `opencode`, `windsurf`, `dsh`, `antigravity`, `kiro`):

```bash
nidooffice mcp install all
# or pick a specific client:
nidooffice mcp install claude-code
nidooffice mcp install cursor
```

### 3. Manual Client Configs

**Claude Code:**
```bash
claude mcp add --transport stdio nidooffice -- nidooffice mcp
```

**Claude Desktop / Cursor / Windsurf (`mcpServers` JSON):**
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

*(If `nidooffice` is already on your `PATH`, you can also invoke `"command": "nidooffice", "args": ["mcp"]` directly with zero Node wrapper overhead.)*

**Streamable HTTP mode:**
```bash
nidooffice mcp --http 3845 --host 127.0.0.1 --token your-secret-token
```

---

## Included 33 MCP Tools

| Domain | Tools | Capabilities |
| :--- | :--- | :--- |
| **General & Convert** | `info`, `convert`, `merge`, `render`, `guide`, `capabilities` | Document structure summary, cross-format conversion (`pdf/docx/xlsx/pptx/md/html/csv`), `{{key}}` template mail-merge, PNG page rendering, typed op schemas. |
| **Word (`.docx`)** | `create_docx`, `docs_read`, `docs_apply`, `docs_check` | Create from Markdown/HTML, inspect blocks/comments/revisions/styles, atomic tracked-change edits, audit broken references/stale TOCs/empty headings. |
| **Excel (`.xlsx`)** | `create_xlsx`, `sheet_read`, `sheet_apply`, `sheet_check` | Create workbooks with formulas, read ranges/charts/filters/merges, write cells & workbook DSL ops, audit formula errors & `###` column overflow. |
| **PowerPoint (`.pptx`)** | `create_pptx`, `slides_read`, `slides_apply`, `slides_audit`, `slides_render`, `slides_check`, `slides_replace`, `deck_start`, `deck_page`, `deck_build`, `deck_replace` | One-shot or staged deck pipeline (outline → per-page spec → build → geometry audit → visual PNG render → single-slide fix). |
| **PDF** | `create_pdf`, `pdf_read`, `pdf_compress` | Print Office/Markdown/HTML to PDF, page-by-page text layer extraction, local PDF image downsampling & target-MB compression. |
| **Desktop Editor Bridge** | `open`, `selection` | Open a file in NidoOffice at a specific slide/element/block/range/page; inspect the user's active GUI selection (`stdio` only). |
| **Optional Cloud Helpers** | `search`, `image`, `media` | Opt-in web/image search, image generation and media understanding through the user's configured provider (only these 3 tools send data off-device). |

---

## Agent Skill

Install the bundled `SKILL.md` into your coding agent automatically:

```bash
nidooffice skill install all
```

Or copy [`skills/nidooffice/SKILL.md`](skills/nidooffice/SKILL.md) directly into your agent's skills directory.

---

## Links

- **Website & MCP Docs:** https://office.nido-holdings.com/ai-mcp
- **Desktop Releases:** https://github.com/stevedat/nidooffice-releases
- **Issues & Support:** https://github.com/stevedat/nidooffice-releases/issues
