---
name: nidooffice
description: "Create, read, audit, mail-merge, convert and edit local DOCX, XLSX, PPTX and PDF files via the NidoOffice MCP server without cloud uploads."
category: productivity
risk: medium
source: self
source_type: self
date_added: "2026-12-15"
author: stevedat
tags: [office, docx, xlsx, pptx, pdf, mcp, local-first, spreadsheets, presentations]
---

# NidoOffice MCP Local Document Automation

## Overview

`nidooffice-mcp` is an open-source (MIT) Model Context Protocol (MCP) server providing **33 document tools**, **5 `nidooffice://guide/*` resources**, and **3 workflow prompts** for `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.md`, `.html`, and `.csv` files.

Core OOXML creation, reading, auditing, mail-merge, staged deck building, and text/OOXML conversion run directly inside the Node.js MCP server with zero external dependencies. When the optional local `nidooffice` CLI is installed, the server automatically unlocks byte-preserving OOXML edit batches (`docs_apply`, `sheet_apply`, `slides_apply`), Rust spreadsheet evaluation, PDFium tools, Chromium PNG/PDF rendering, and desktop editor bridging.

## When to Use

- Use when creating, reading, auditing, mail-merging, converting, or editing `.docx`, `.xlsx`, `.pptx`, or `.pdf` files locally.
- Use `nidooffice://guide/*` resources or `guide` before composing `docs_apply`, `sheet_apply`, `slides_apply`, or `deck_*` payloads.
- Call `capabilities` first when planning PDF rendering, visual PNG verification, or opt-in cloud helpers (`search`, `image`, `media`).

## Recommended Workflow

### 1. Inspect before modifying

Read document metadata and structure first (`info`, `docs_read`, `sheet_read`, `slides_read`, `pdf_read`).

### 2. Follow structured authoring & editing loops

- **Word (`.docx`)**: `create_docx` for new files from Markdown/HTML; `docs_read` -> `docs_apply` (with `dry_run: true` first) -> `docs_check`.
- **Excel (`.xlsx`)**: `create_xlsx` for new workbooks with formulas; `sheet_read` -> `sheet_apply` -> `sheet_check`.
- **PowerPoint (`.pptx`)**: `create_pptx` for concise decks; or staged `deck_start` -> `deck_page` (in outline order) -> `deck_build` -> `slides_audit` + `slides_render` -> `deck_replace`.
- **Templates**: `info` -> `merge` (`strict: true`) -> verify with `*_read`.

### 3. Security & Sandboxing

Set `NIDOOFFICE_ALLOWED_ROOTS` to restrict file access to approved project directories. Only the optional `search`, `image`, and `media` tools transmit data off-device.

## MCP Registration

```bash
# Claude Code (stdio)
claude mcp add --transport stdio nidooffice -- npx -y github:stevedat/nidooffice-mcp

# Streamable HTTP
npx -y github:stevedat/nidooffice-mcp --http 3845 --host 127.0.0.1 --token your-secret-token
```
