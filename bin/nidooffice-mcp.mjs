#!/usr/bin/env node
/**
 * MIT-licensed stdio/HTTP MCP launcher for the locally installed NidoOffice CLI.
 * Resolves `nidooffice` from PATH, `~/.nidooffice/launcher`, or standard install paths,
 * then forwards arguments directly to `nidooffice mcp ...`.
 */
import { spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

function findNidoOfficeCli() {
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
  return exe;
}

const cli = findNidoOfficeCli();
const args = ["mcp", ...process.argv.slice(2)];
const child = spawn(cli, args, {
  stdio: "inherit",
  shell: process.platform === "win32",
});

child.on("error", (err) => {
  console.error(
    `[nidooffice-mcp] Could not launch "${cli}": ${err.message}\n` +
      `Install NidoOffice (free Standard Edition for macOS, Windows & Linux) from:\n` +
      `https://github.com/stevedat/nidooffice-releases/releases/latest`
  );
  process.exit(1);
});

child.on("exit", (code, signal) => {
  if (signal) process.kill(process.pid, signal);
  process.exit(code ?? 0);
});
