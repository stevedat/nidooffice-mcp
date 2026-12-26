%global __brp_mangle_shebangs_exclude_from ^%{_datadir}/%{name}/node_modules/.*$
%global __requires_exclude_from ^%{_datadir}/%{name}/node_modules/.*$

Name:           nidooffice-mcp
Version:        1.3.0
Release:        1%{?dist}
Summary:        Local-first MCP server (41 tools) for DOCX, XLSX, PPTX, PDF, Markdown & CSV

# Upstream package is MIT; bundled pure-JS runtime dependencies in node_modules
# (@modelcontextprotocol/sdk, jszip, zod and transitive deps) are all Fedora-allowed
# open-source licenses:
License:        MIT AND ISC AND BSD-2-Clause AND BSD-3-Clause AND Zlib AND (MIT OR GPL-3.0-or-later)
URL:            https://github.com/stevedat/nidooffice-mcp
Source0:        %{name}-%{version}-bundle.tar.gz

BuildArch:      noarch
BuildRequires:  nodejs >= 20
Requires:       nodejs >= 20

%description
Open-source (MIT) TypeScript Model Context Protocol (MCP) server for local-first
Office document automation across .docx, .xlsx, .pptx, .pdf, .md, .html, and
.csv files.

Includes 41 tools (39 HTTP), 11 resources (5 nidooffice://guide/* guides,
5 nidooffice://schema/* JSON Schemas, plus offline SEP-1865 preview app
ui://nidooffice/preview.html), 3 workflow prompts, stdio and Streamable HTTP transports, @nido/space write-boundary protection,
SHA-256 optimistic revision locks, offline OOXML scrubbing, and a built-in
pure-TypeScript OOXML engine that runs standalone with optional local NidoOffice
CLI acceleration.

%prep
%autosetup -n %{name}-%{version}

%build
# TypeScript compilation and production-only dependency bundling happen during
# SRPM generation (.copr/Makefile) so mock builds run completely offline.

%install
install -dm0755 %{buildroot}%{_datadir}/%{name}
cp -a dist node_modules skills package.json %{buildroot}%{_datadir}/%{name}/
sed -i '1s|^#!/usr/bin/env node|#!/usr/bin/node|' %{buildroot}%{_datadir}/%{name}/dist/cli.js
chmod 0755 %{buildroot}%{_datadir}/%{name}/dist/cli.js

install -dm0755 %{buildroot}%{_bindir}
cat > %{buildroot}%{_bindir}/%{name} <<EOF
#!/bin/sh
exec /usr/bin/node %{_datadir}/%{name}/dist/cli.js "\$@"
EOF
chmod 0755 %{buildroot}%{_bindir}/%{name}

%check
/usr/bin/node %{buildroot}%{_datadir}/%{name}/dist/cli.js --version
CLI="%{buildroot}%{_datadir}/%{name}/dist/cli.js" /usr/bin/node --input-type=module -e '
import { spawn } from "node:child_process";
const cli = process.env.CLI;
const p = spawn(process.execPath, [cli, "--engine", "standalone"], { stdio: ["pipe", "pipe", "pipe"] });
let buf = "";
p.stdout.on("data", (d) => {
  buf += d.toString();
  const lines = buf.split("\n");
  buf = lines.pop() ?? "";
  for (const line of lines) {
    if (!line.trim()) continue;
    const msg = JSON.parse(line);
    if (msg.id === 1) {
      p.stdin.write(JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n");
      p.stdin.write(JSON.stringify({ jsonrpc: "2.0", id: 2, method: "tools/list", params: {} }) + "\n");
    } else if (msg.id === 2) {
      const count = msg.result?.tools?.length ?? 0;
      if (count !== 41) {
        console.error(`Expected 41 tools, got ${count}`);
        process.exit(1);
      }
      console.log(`MCP smoke test OK: ${count} tools`);
      p.kill();
      process.exit(0);
    }
  }
});
p.stdin.write(JSON.stringify({
  jsonrpc: "2.0", id: 1, method: "initialize",
  params: { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "rpm-check", version: "1.0" } }
}) + "\n");
setTimeout(() => { console.error("MCP smoke test timeout"); p.kill(); process.exit(1); }, 10000);
'

%files
%license LICENSE
%doc README.md
%{_bindir}/%{name}
%{_datadir}/%{name}/

%changelog
* Sat Dec 26 2026 Dat Tran <support@nido-holdings.com> - 1.3.0-1
- Add schema, docs_compare, sheet_recalc, sheet_links tools (41 MCP tools, 25 standalone)
- Add 5 nidooffice://schema/* JSON Schema resources, slides_read comments & sheet_read notes
- Sync SKILL.md v2.76.0

* Sun Dec 20 2026 Dat Tran <support@nido-holdings.com> - 1.2.0-1
- Add space_checklist and offline OOXML scrub tools (37 MCP tools, 24 standalone)
- Sync SKILL.md v2.75.0, SEP-1865 preview card, and @nido/space write boundaries

* Tue Dec 15 2026 Dat Tran <support@nido-holdings.com> - 1.0.0-1
- Initial Fedora COPR package for nidooffice-mcp 1.0.0 (33 MCP tools, 5 guide resources, 3 prompts)
