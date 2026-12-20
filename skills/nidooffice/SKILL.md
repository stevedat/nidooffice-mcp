---
name: nidooffice
description: "Create, read, audit, mail-merge, convert and edit local DOCX, XLSX, PPTX and PDF files via the NidoOffice MCP server without cloud uploads."
category: productivity
risk: medium
source: self
source_type: self
date_added: "2026-12-15"
metadata:
  version: 2.75.0
author: stevedat
tags: [office, docx, xlsx, pptx, pdf, mcp, local-first, spreadsheets, presentations]
---

# NidoOffice MCP Local Document Automation

## Overview

`nidooffice-mcp` is an open-source (MIT) Model Context Protocol (MCP) server providing **37 document & Space tools** (35 in HTTP mode, 24 running standalone in pure Node.js), **6 MCP resources** (5 `nidooffice://guide/*` guides + 1 offline SEP-1865 MCP App preview at `ui://nidooffice/preview.html`), and **3 workflow prompts** for `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.md`, `.html`, and `.csv` files.

Core OOXML creation, reading, auditing, mail-merge, offline anonymization (`scrub`), Local Space inspection (`space_inspect`, `space_lineage`, `space_checklist`), staged deck building, and text/OOXML conversion run directly inside the Node.js MCP server with zero external dependencies. When the optional local `nidooffice` CLI is installed, the server automatically unlocks byte-preserving OOXML edit batches (`docs_apply`, `sheet_apply`, `slides_apply`), Rust spreadsheet evaluation, PDFium tools, Chromium PNG/PDF rendering, and desktop editor bridging.

## When to Use

- Use when creating, reading, auditing, mail-merging, converting, or editing `.docx`, `.xlsx`, `.pptx`, or `.pdf` files locally.
- Use `nidooffice://guide/*` resources or `guide` before composing `docs_apply`, `sheet_apply`, `slides_apply`, or `deck_*` payloads.
- Call `capabilities` first when planning PDF rendering, visual PNG verification, or opt-in cloud helpers (`search`, `image`, `media`).

## Recommended Workflow

### 1. Inspect before modifying

Read document metadata and structure first (`info`, `docs_read`, `sheet_read`, `slides_read`, `pdf_read`). Capture `detail.revision` (16-hex SHA-256 prefix) and pass `expected_revision` on mutating calls (`docs_apply`, `sheet_apply`, `slides_apply`, `slides_replace`, `pdf_compress`) so concurrent edits fail fast with `revision_conflict`.

When working inside a `.nido/` Local Space folder, call `space_inspect`, `space_lineage`, and `space_checklist` first to inspect folder roles, verify SHA-256 source freshness, and review open blocking checklist items.

### 2. Follow structured authoring & editing loops

- **Word (`.docx`)**: `create_docx` for new files from Markdown/HTML; `docs_read` -> `docs_apply` (with `expected_revision` and `dry_run: true` first) -> `docs_check`.
- **Excel (`.xlsx`)**: `create_xlsx` for new workbooks with formulas; `sheet_read` -> `sheet_apply` -> `sheet_check`.
- **PowerPoint (`.pptx`)**: `create_pptx` for concise decks; or staged `deck_start` -> `deck_page` (in outline order) -> `deck_build` -> `slides_audit` + `slides_render` -> `deck_replace`.
- **Templates**: `info` -> `merge` (`strict: true`) -> verify with `*_read`.
- **Privacy / Bug Reports**: `scrub` anonymizes `.docx`/`.xlsx`/`.pptx` text, non-formula numbers, and personal metadata offline while preserving exact XML structure, formulas, and Vietnamese/CJK glyph height classes.

### 3. Security & Sandboxing

Set `NIDOOFFICE_ALLOWED_ROOTS` to restrict file access to approved project directories. Inside a `.nido/` Local Space (`@nido/space`), writes to `source`, `archive`, `.nido/*`, and locked `template` paths are blocked in code with `space_write_protected` (set `NIDOOFFICE_ALLOW_TEMPLATE_WRITE=1` only when intentionally editing templates). Only the optional `search`, `image`, and `media` tools transmit data off-device.

## MCP Registration

```bash
# Claude Code (stdio)
claude mcp add --transport stdio nidooffice -- npx -y github:stevedat/nidooffice-mcp

# Streamable HTTP
npx -y github:stevedat/nidooffice-mcp --http 3845 --host 127.0.0.1 --token your-secret-token
```
