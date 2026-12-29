#!/usr/bin/env node
import fs from "node:fs";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { Auth, type LoginPrompt } from "./auth/msal.js";
import { cliCommand, loadConfig, readSettings, resolveCacheDir, writeSettings, type AuthFlow, type FileSettings } from "./config.js";
import { GraphClient } from "./graph/client.js";
import { openDiskCache } from "./onenote/disk-cache.js";
import { OneNote } from "./onenote/pages.js";
import { accountDir } from "./storage.js";
import { ICONS } from "./icon.js";
import { INSTRUCTIONS } from "./instructions.js";
import { registerPrompts } from "./prompts.js";
import { addToClaudeCode, addToClaudeDesktop, askMissing, parseSetup, serverEntry } from "./setup.js";
import { startBackgroundSync } from "./search/live.js";
import { registerTools } from "./tools/register.js";

const VERSION = (JSON.parse(fs.readFileSync(new URL("../package.json", import.meta.url), "utf8")) as { version: string }).version;

const HELP = `onenote-mcp ${VERSION}: MCP server for Microsoft OneNote

Usage:
  onenote-mcp                      Run the MCP server over stdio (what MCP clients launch)
  onenote-mcp setup [options]      Do everything: save the settings, sign in, add the server to Claude
      --client-id <id>             Application (client) ID of your Entra app registration (asked for if missing)
      --tenant <tenant>            consumers for a personal account, else the tenant ID or domain
      --onenote-app                Also use the OneNote desktop app (Windows)
      --for <apps>                 claude-desktop, claude-code (default both, as far as they are installed)
      --no-login                   Sign in later
  onenote-mcp configure [options]  Save settings to ~/.onenote-mcp/config.json
      --client-id <id>             Application (client) ID of your Entra app registration
      --tenant <tenant>            Tenant ID or domain (e.g. contoso.com), or common/organizations/consumers
      --auth <browser|device>      Sign-in method (default browser)
      --scopes <scopes>            e.g. "Notes.ReadWrite.All" for notebooks shared with you
      --locations <list>           me, groups/<id>, sites/<id> (comma list; first is the default)
      --download-dir <dir>         Where downloaded images and attachments go
      --attach-dirs <list>         More folders that files may be attached from (separated by ;)
  onenote-mcp login [--browser|--device]   Sign in and cache the token
  onenote-mcp status               Show settings and the signed-in account
  onenote-mcp logout               Remove the cached sign-in

Environment variables (ONENOTE_CLIENT_ID, ONENOTE_TENANT_ID, ONENOTE_AUTH_FLOW, ONENOTE_SCOPES,
ONENOTE_LOCATIONS, ...) override the settings file. See docs/configuration.md.`;

const OPTION_KEYS: Record<string, keyof FileSettings> = {
  "--client-id": "clientId",
  "--tenant": "tenantId",
  "--auth": "authFlow",
  "--scopes": "scopes",
  "--locations": "locations",
  "--download-dir": "downloadDir",
  "--attach-dirs": "attachDirs",
};

function parseOptions(args: string[]): Partial<Record<keyof FileSettings, string>> {
  const out: Partial<Record<keyof FileSettings, string>> = {};
  for (let i = 0; i < args.length; i++) {
    const [flag, inline] = args[i].split(/=(.*)/s, 2);
    const key = OPTION_KEYS[flag];
    if (!key) throw new Error(`Unknown option "${args[i]}". Run onenote-mcp --help.`);
    const value = inline ?? args[++i];
    if (value === undefined) throw new Error(`Missing value for ${flag}.`);
    out[key] = value;
  }
  return out;
}

function printPrompt(prompt: LoginPrompt): void {
  if (prompt.kind === "device") {
    console.log(`\nOpen ${prompt.verificationUri} and enter the code: ${prompt.userCode}\n`);
  } else {
    console.log(
      prompt.opened
        ? `\nA browser window opened for Microsoft sign-in. If it didn't, open:\n${prompt.url}\n`
        : `\nOpen this link to sign in:\n${prompt.url}\n`,
    );
  }
  console.log("Waiting for you to finish signing in...");
}

async function login(auth: Auth, flow: AuthFlow): Promise<void> {
  const status = await auth.status();
  if (status.signedIn) {
    console.log(`Already signed in as ${status.username}. Run "${cliCommand()} logout" first to switch accounts.`);
    return;
  }
  printPrompt(await auth.startLogin(flow));
  const account = await auth.waitForLogin();
  if (!account) {
    const after = await auth.status();
    throw new Error(`Sign-in did not complete${after.lastError ? `: ${after.lastError}` : "."}`);
  }
  console.log(`Signed in as ${account.username}.`);
}

async function main(): Promise<void> {
  const [cmd, ...rest] = process.argv.slice(2);
  if (cmd === "-h" || cmd === "--help" || cmd === "help") {
    console.log(HELP);
    return;
  }
  if (cmd === "-v" || cmd === "--version") {
    console.log(VERSION);
    return;
  }

  if (cmd === "configure") {
    const cacheDir = resolveCacheDir();
    const current = readSettings(cacheDir);
    const updates = parseOptions(rest);
    if (updates.authFlow && !["browser", "device"].includes(updates.authFlow)) {
      throw new Error('--auth must be "browser" or "device".');
    }
    const merged: FileSettings = { ...current, ...updates } as FileSettings;
    const file = writeSettings(cacheDir, merged);
    console.log(`Saved ${file}:`);
    console.log(JSON.stringify(merged, null, 2));
    if (!merged.clientId) console.log("\nStill needed: --client-id <application (client) ID>.");
    else console.log(`\nNext, sign in with: ${cliCommand()} login`);
    return;
  }

  const setup = cmd === "setup" ? parseSetup(rest) : undefined;
  if (setup) {
    const entry = serverEntry(); // fails before anything is saved if it runs from npx
    const cacheDir = resolveCacheDir();
    const known = readSettings(cacheDir);
    await askMissing(setup, known);
    const file = writeSettings(cacheDir, { ...known, ...(setup.clientId ? { clientId: setup.clientId } : {}), ...(setup.tenant ? { tenantId: setup.tenant } : {}) });
    console.log(`Settings saved in ${file}.`);
    if (setup.onenoteApp) entry.env = { ONENOTE_COM: "on" };
    if (setup.login) {
      const cfg = loadConfig();
      await login(new Auth(cfg), cfg.authFlow);
    }
    if (setup.clients.includes("claude-desktop")) console.log(addToClaudeDesktop(entry));
    if (setup.clients.includes("claude-code")) console.log(addToClaudeCode(entry));
    console.log('\nThen ask Claude: "Which notebooks do I have in OneNote?"');
    return;
  }

  const cfg = loadConfig();
  const auth = new Auth(cfg);

  if (cmd === "login") {
    const flowFlag = rest.find((a) => a === "--browser" || a === "--device");
    await login(auth, flowFlag ? (flowFlag.slice(2) as AuthFlow) : cfg.authFlow);
    return;
  }
  if (cmd === "status") {
    console.log(`Settings file: ${cfg.settingsFile}`);
    console.log(`Client ID:     ${cfg.clientId ?? "(not set)"}`);
    console.log(`Tenant:        ${cfg.tenantId}`);
    console.log(`Sign-in:       ${cfg.authFlow}`);
    console.log(`Scopes:        ${cfg.scopes.join(" ")}`);
    console.log(`Locations:     ${cfg.locations.join(", ")}`);
    if (cfg.clientId || cfg.accessToken) {
      const s = await auth.status();
      console.log(`Account:       ${s.signedIn ? s.username : `not signed in (run: ${cliCommand()} login)`}`);
    }
    return;
  }
  if (cmd === "logout") {
    const n = await auth.signOut();
    console.log(`Removed ${n} cached account(s).`);
    return;
  }
  if (cmd && cmd !== "serve") {
    console.error(`Unknown command "${cmd}".\n\n${HELP}`);
    process.exitCode = 2;
    return;
  }

  const onenote = new OneNote(new GraphClient(cfg, auth), cfg.locations);
  onenote.diskCache = () => openDiskCache(accountDir(cfg, auth.accountId));
  const server = new McpServer(
    { name: "onenote", title: "OneNote", version: VERSION, websiteUrl: "https://piyushpapaya.github.io/onenote-mcp/", icons: ICONS },
    { instructions: INSTRUCTIONS },
  );
  registerTools(server, { cfg, auth, onenote });
  registerPrompts(server);

  await server.connect(new StdioServerTransport());
  startBackgroundSync(cfg, auth, onenote);
  let state = "Not configured yet (no client ID).";
  if (cfg.clientId || cfg.accessToken) {
    const st = await auth.status().catch(() => undefined);
    state = st?.signedIn ? `Signed in as ${st.username}.` : "Not signed in yet (a tool call will start sign-in).";
  }
  console.error(`[onenote-mcp] ${VERSION} ready on stdio. ${state}`);
}

main().catch((err: unknown) => {
  console.error(`[onenote-mcp] ${err instanceof Error ? err.message : String(err)}`);
  process.exit(1);
});

