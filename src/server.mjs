#!/usr/bin/env node
/**
 * MIT-licensed MCP stdio server for NidoOffice.
 * - Advertises all 33 NidoOffice document tools via @modelcontextprotocol/sdk
 *   (so MCP directories, inspectors, and clients can inspect schemas cleanly).
 * - When the local `nidooffice` CLI is available, forwards tool executions to it
 *   directly on-device (or spawns `nidooffice mcp` natively when --native is passed).
 */
import { spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const TOOLS = JSON.parse(fs.readFileSync(path.join(__dirname, "tools.json"), "utf8"));

export function findNidoOfficeCli() {
  const isWin = process.platform === "win32";
  const exe = isWin ? "nidooffice.cmd" : "nidooffice";

  const pointer = path.join(os.homedir(), ".nidooffice", "launcher");
  if (fs.existsSync(pointer)) {
    const dir = fs.readFileSync(pointer, "utf8").trim().split(/\r?\n/)[0];
    if (dir) {
      const candidate = path.join(dir, exe);
      if (fs.existsSync(candidate)) return candidate;
    }
  }

  const defaults = isWin
    ? [
        path.join(process.env.LOCALAPPDATA || "", "Programs", "NidoOffice", "resources", "cli", exe),
        path.join(process.env.PROGRAMFILES || "", "NidoOffice", "resources", "cli", exe),
      ]
    : process.platform === "darwin"
      ? [
          "/Applications/NidoOffice.app/Contents/Resources/cli/nidooffice",
          path.join(os.homedir(), ".local", "bin", "nidooffice"),
          "/usr/local/bin/nidooffice",
        ]
      : [
          "/opt/NidoOffice/resources/cli/nidooffice",
          path.join(os.homedir(), ".local", "bin", "nidooffice"),
          "/usr/local/bin/nidooffice",
          "/usr/bin/nidooffice",
        ];

  for (const p of defaults) {
    if (p && fs.existsSync(p)) return p;
  }
  return null;
}

function callNativeMcpTool(cli, name, args) {
  return new Promise((resolve, reject) => {
    const child = spawn(cli, ["mcp"], {
      stdio: ["pipe", "pipe", "pipe"],
      shell: process.platform === "win32",
    });

    let stdoutBuf = "";
    let stderrBuf = "";
    let settled = false;

    const finish = (fn, val) => {
      if (settled) return;
      settled = true;
      try { child.kill(); } catch {}
      fn(val);
    };

    const timer = setTimeout(() => {
      finish(reject, new Error("Timed out waiting for local NidoOffice MCP response."));
    }, 120000);

    child.stdout.on("data", (chunk) => {
      stdoutBuf += chunk.toString("utf8");
      const lines = stdoutBuf.split("\n");
      stdoutBuf = lines.pop() || "";
      for (const line of lines) {
        if (!line.trim()) continue;
        try {
          const msg = JSON.parse(line);
          if (msg.id === 1) {
            child.stdin.write(
              JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n" +
              JSON.stringify({ jsonrpc: "2.0", id: 2, method: "tools/call", params: { name, arguments: args || {} } }) + "\n"
            );
          } else if (msg.id === 2) {
            clearTimeout(timer);
            if (msg.error) {
              finish(reject, new Error(msg.error.message || JSON.stringify(msg.error)));
            } else {
              finish(resolve, msg.result);
            }
          }
        } catch {
          // ignore non-JSON log lines
        }
      }
    });

    child.stderr.on("data", (c) => { stderrBuf += c.toString("utf8"); });
    child.on("error", (err) => { clearTimeout(timer); finish(reject, err); });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (!settled) {
        finish(reject, new Error(`nidooffice mcp exited (${code}): ${stderrBuf.trim()}`));
      }
    });

    child.stdin.write(
      JSON.stringify({
        jsonrpc: "2.0",
        id: 1,
        method: "initialize",
        params: {
          protocolVersion: "2024-11-05",
          capabilities: {},
          clientInfo: { name: "nidooffice-mcp-bridge", version: "0.13.4" },
        },
      }) + "\n"
    );
  });
}

const server = new Server(
  { name: "nidooffice-mcp", version: "0.13.4" },
  { capabilities: { tools: {}, resources: {} } }
);

server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS }));

server.setRequestHandler(ListResourcesRequestSchema, async () => ({
  resources: [
    {
      uri: "nidooffice://info/overview",
      name: "NidoOffice MCP Overview",
      mimeType: "text/markdown",
      description: "Overview of NidoOffice local-first document tools and installation instructions.",
    },
  ],
}));

server.setRequestHandler(ReadResourceRequestSchema, async (req) => {
  if (req.params.uri === "nidooffice://info/overview") {
    return {
      contents: [
        {
          uri: req.params.uri,
          mimeType: "text/markdown",
          text: "NidoOffice provides 33 local-first MCP tools for DOCX, XLSX (Rust engine), PPTX, PDF, Markdown and HTML. Install the free Standard Edition from https://github.com/stevedat/nidooffice-releases/releases/latest.",
        },
      ],
    };
  }
  throw new Error(`Unknown resource: ${req.params.uri}`);
});

server.setRequestHandler(CallToolRequestSchema, async (req) => {
  const { name, arguments: args } = req.params;
  const cli = findNidoOfficeCli();
  if (!cli) {
    return {
      isError: true,
      content: [
        {
          type: "text",
          text:
            `Local NidoOffice CLI was not found on this machine. ` +
            `Install NidoOffice (free Standard Edition for macOS, Windows & Linux) from ` +
            `https://github.com/stevedat/nidooffice-releases/releases/latest and run \`nidooffice install-cli\`.`,
        },
      ],
    };
  }
  try {
    return await callNativeMcpTool(cli, name, args);
  } catch (err) {
    return {
      isError: true,
      content: [{ type: "text", text: `NidoOffice tool '${name}' failed: ${err.message}` }],
    };
  }
});

const transport = new StdioServerTransport();
await server.connect(transport);
