// `onenote-mcp setup`: asks for what is missing, signs in, and enters the server into Claude Desktop and Claude Code.
// Without a terminal (when Claude Code runs it) nothing is asked: what is missing is named in the error.
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import readline from "node:readline/promises";
import { fileURLToPath } from "node:url";

export const CLIENTS = ["claude-desktop", "claude-code"] as const;
export type ClientName = (typeof CLIENTS)[number];

export interface SetupOptions {
  clientId?: string;
  tenant?: string;
  /** Use the OneNote desktop app on Windows, too. Undefined: keep what is set. */
  onenoteApp?: boolean;
  clients: ClientName[];
  login: boolean;
}

export const CLIENT_ID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;

export function parseSetup(args: string[]): SetupOptions {
  const out: SetupOptions = { clients: [...CLIENTS], login: true };
  for (let i = 0; i < args.length; i++) {
    const [flag, inline] = args[i].split(/=(.*)/s, 2);
    const value = () => {
      const v = inline ?? args[++i];
      if (!v) throw new Error(`Missing value for ${flag}.`);
      return v;
    };
    if (flag === "--client-id") out.clientId = value();
    else if (flag === "--tenant") out.tenant = value();
    else if (flag === "--onenote-app") out.onenoteApp = true;
    else if (flag === "--no-login") out.login = false;
    else if (flag === "--for") {
      out.clients = value().split(",").map((c) => c.trim()) as ClientName[];
      const unknown = out.clients.find((c) => !CLIENTS.includes(c));
      if (unknown) throw new Error(`--for takes ${CLIENTS.join(" and ")}, not "${unknown}".`);
    } else throw new Error(`Unknown option "${args[i]}". Run onenote-mcp --help.`);
  }
  if (out.clientId && !CLIENT_ID.test(out.clientId)) throw new Error("--client-id must be the Application (client) ID of your app registration, like 12345678-abcd-1234-abcd-1234567890ab.");
  return out;
}

/** Asks for the client ID, the kind of account and the OneNote app, as far as they are not known. */
export async function askMissing(o: SetupOptions, known: { clientId?: string; tenantId?: string }): Promise<void> {
  if (o.clientId || known.clientId) return;
  if (!process.stdin.isTTY) {
    throw new Error("Needed: --client-id <Application (client) ID>. How to get one: https://github.com/PiyushPapaya/onenote-mcp/blob/main/docs/register-app.md");
  }
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  try {
    console.log("You need the Application (client) ID of your own, free Microsoft app registration. Step by step:\nhttps://github.com/PiyushPapaya/onenote-mcp/blob/main/docs/register-app.md\n");
    while (!o.clientId) {
      const id = (await rl.question("Application (client) ID: ")).trim();
      if (CLIENT_ID.test(id)) o.clientId = id;
      else console.log("That is not an ID like 12345678-abcd-1234-abcd-1234567890ab. It is on the Overview page of your app.");
    }
    if (!o.tenant && !known.tenantId) {
      const own = (await rl.question("Is your OneNote in a personal Microsoft account (Outlook, Hotmail, Live)? [Y/n] ")).trim();
      o.tenant = /^n/i.test(own) ? (await rl.question("Directory (tenant) ID, or the domain of your organisation: ")).trim() || "organizations" : "consumers";
    }
    if (process.platform === "win32" && o.onenoteApp === undefined) {
      o.onenoteApp = /^y/i.test((await rl.question("Is the OneNote desktop app installed, and may Claude use it (needed for writing by hand)? [y/N] ")).trim());
    }
  } finally {
    rl.close();
  }
}

interface ServerEntry { command: string; args: string[]; env?: Record<string, string> }

/** This Node and this file by their full paths: apps do not see the PATH of your terminal. */
export function serverEntry(): ServerEntry {
  const file = fileURLToPath(new URL("./index.js", import.meta.url));
  if (/[\\/]_npx[\\/]/.test(file)) throw new Error("npx keeps the server only for a while. Install it first: npm install -g @piyushpapaya/onenote-mcp");
  return { command: process.execPath, args: [file] };
}

/** Text of claude_desktop_config.json with the server in it. Everything else in the file stays. */
export function withServer(text: string | undefined, entry: ServerEntry): string {
  const config = (text?.trim() ? JSON.parse(text.replace(/^\uFEFF/, "")) : {}) as { mcpServers?: Record<string, ServerEntry> };
  if (typeof config !== "object" || config === null || Array.isArray(config)) throw new Error("it does not hold a JSON object");
  const old = config.mcpServers?.onenote;
  const env = { ...old?.env, ...entry.env };
  config.mcpServers = { ...config.mcpServers, onenote: { ...old, ...entry, ...(Object.keys(env).length ? { env } : {}) } };
  return `${JSON.stringify(config, null, 2)}\n`;
}

/** Folders in which Claude Desktop keeps its settings on this computer. */
export function desktopFolders(env: NodeJS.ProcessEnv = process.env, platform: string = process.platform, home = os.homedir()): string[] {
  if (platform === "darwin") return [path.join(home, "Library", "Application Support", "Claude")].filter((d) => fs.existsSync(d));
  if (platform !== "win32") return [path.join(env.XDG_CONFIG_HOME ?? path.join(home, ".config"), "Claude")].filter((d) => fs.existsSync(d));
  const usual = path.join(env.APPDATA ?? path.join(home, "AppData", "Roaming"), "Claude");
  // The Store version can have a private copy of the file, which then wins over the usual one.
  const packages = path.join(env.LOCALAPPDATA ?? path.join(home, "AppData", "Local"), "Packages");
  const store = (fs.existsSync(packages) ? fs.readdirSync(packages) : []).filter((d) => /^(AnthropicPBC\.)?Claude_/i.test(d));
  const own = store.map((d) => path.join(packages, d, "LocalCache", "Roaming", "Claude")).filter((d) => fs.existsSync(path.join(d, CONFIG)));
  return [...(fs.existsSync(usual) || store.length ? [usual] : []), ...own];
}

const CONFIG = "claude_desktop_config.json";

export function addToClaudeDesktop(entry: ServerEntry, folders = desktopFolders()): string {
  if (!folders.length) return "Claude Desktop: not found on this computer, skipped.";
  for (const folder of folders) {
    const file = path.join(folder, CONFIG);
    const old = fs.existsSync(file) ? fs.readFileSync(file, "utf8") : undefined;
    let text: string;
    try {
      text = withServer(old, entry);
    } catch (err) {
      throw new Error(`${file} was left as it is, because it could not be read: ${(err as Error).message}`);
    }
    if (text === old) continue;
    fs.mkdirSync(folder, { recursive: true });
    if (old !== undefined) fs.writeFileSync(path.join(folder, "claude_desktop_config.before-onenote.json"), old);
    fs.writeFileSync(file, text);
  }
  return `Claude Desktop: added (${folders.map((f) => path.join(f, CONFIG)).join(", ")}). Quit Claude completely, also in the tray or menu bar, and open it again.`;
}

export function addToClaudeCode(entry: ServerEntry): string {
  const quote = (a: string) => (process.platform === "win32" && /[\s&()^]/.test(a) ? `"${a}"` : a);
  // On Windows an npm installation of Claude Code is a .cmd file, which only a shell can start.
  // Not from the working folder, where cmd.exe looks first: a file called claude.cmd there is not Claude Code.
  const options = { encoding: "utf8", timeout: 60_000, cwd: os.homedir(), env: { ...process.env, NoDefaultCurrentDirectoryInExePath: "1" } } as const;
  const claude = (...args: string[]) =>
    process.platform === "win32" ? spawnSync(["claude", ...args.map(quote)].join(" "), { ...options, shell: true }) : spawnSync("claude", args, options);
  const command = ["mcp", "add", "onenote", "--scope", "user", ...Object.entries(entry.env ?? {}).flatMap(([k, v]) => ["-e", `${k}=${v}`]), "--", entry.command, ...entry.args];
  if (claude("--version").status !== 0) return "Claude Code: not found on this computer, skipped.";
  if (claude("mcp", "get", "onenote").status === 0) return "Claude Code: a server named onenote is there already, left as it is.";
  const r = claude(...command);
  return r.status === 0 ? "Claude Code: added for all projects. Start a new session to use it." : `Claude Code: could not be added (${(r.stderr || r.stdout || "").trim()}). Try: claude ${command.map(quote).join(" ")}`;
}
