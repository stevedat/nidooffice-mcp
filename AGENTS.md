# AGENTS.md — `nidooffice-mcp`

Machine-readable guide for AI coding agents running or contributing to `nidooffice-mcp`.

## Run Immediately (No Global Install Needed)
This package is published on GitHub (not on the public npm registry). Run over stdio via:

```bash
npx -y github:stevedat/nidooffice-mcp
```

Or build from a local clone:

```bash
npm ci --ignore-scripts
npm run build
node dist/cli.js --help
```

## Capabilities (`v1.3.0`)
- **41 MCP tools** in stdio mode (**39** in Streamable HTTP mode; `open` and `selection` are stdio-only).
- **25 tools work standalone in pure Node.js (`--engine standalone`)** without the desktop app (including `schema`, offline OOXML anonymizer `scrub`, and read-only Space tools `space_inspect`, `space_lineage`, `space_checklist`); installing NidoOffice Desktop/CLI unlocks all 41 tools (byte-preserving OOXML edits, `docs_compare`, `sheet_recalc`, `sheet_links`, PDFium, Chromium visual PNG rendering, Rust formula engine).
- **11 MCP resources:** 5 editing guides (`nidooffice://guide/*`), 5 compact JSON Schema resources (`nidooffice://schema/*`), and 1 offline SEP-1865 MCP App interactive preview (`ui://nidooffice/preview.html`, `text/html;profile=mcp-app`).
- **3 workflow prompts:** `create-presentation`, `audit-document`, `fill-template`.

## Mandatory Agent Safety Rules
1. **Always read before mutating:** Call `info` or `*_read` first to obtain `detail.revision` (16-hex SHA-256 prefix) and block/element/cell IDs.
2. **Pass `expected_revision` on mutating calls** (`docs_apply`, `sheet_apply`, `slides_apply`, `slides_replace`, `pdf_compress`) so concurrent edits fail fast with `error: "revision_conflict"` instead of overwriting data.
3. **Respect `.nido/` Local Space write boundaries:** Inside a `.nido/` Space (powered by `@nido/space`), `source`, `archive`, `.nido/*`, and locked `template` paths are write-blocked with `error: "space_write_protected"`. Call `space_inspect`, `space_lineage`, and `space_checklist` to inspect roles, verify SHA-256 freshness, and check blocking items; write drafts only into `output` folders (or set `NIDOOFFICE_ALLOW_TEMPLATE_WRITE=1` explicitly when editing a template). Use `scrub` to anonymize sensitive `.docx`/`.xlsx`/`.pptx` files offline before sharing.
4. **Stay inside `NIDOOFFICE_ALLOWED_ROOTS`:** Every read/write path is canonicalized with symlink resolution before disk access.

## Verification Commands
```bash
npm run build       # Bundles offline MCP App UI + compiles TypeScript -> dist/
npm run typecheck   # Strict TypeScript check
npm test            # Protocol, standalone OOXML, Space guard, revision lock, MCP App & HTTP tests
npm audit --omit=dev
```
