// onenote-mcp setup: options, and that the settings of Claude Desktop keep everything else.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { addToClaudeDesktop, desktopFolders, parseSetup, withServer } from "../../dist/setup.js";
import { loadConfig } from "../../dist/config.js";

const ID = "12345678-abcd-1234-abcd-1234567890ab";
const entry = { command: "/node", args: ["/x/index.js"] };
const tmp = () => fs.mkdtempSync(path.join(os.tmpdir(), "onenote-setup-"));

test("options", () => {
  assert.deepEqual(parseSetup(["--client-id", ID, "--tenant=consumers", "--for", "claude-desktop", "--onenote-app", "--no-login"]), {
    clientId: ID, tenant: "consumers", clients: ["claude-desktop"], onenoteApp: true, login: false,
  });
  assert.throws(() => parseSetup(["--client-id", "secret"]), /Application \(client\) ID/);
  assert.throws(() => parseSetup(["--for", "cursor"]), /not "cursor"/);
  assert.throws(() => parseSetup(["--tenant"]), /Missing value/);
});

test("other servers, other settings and the own environment stay", () => {
  const before = { theme: "dark", mcpServers: { mail: { command: "a" }, onenote: { command: "old", args: [], env: { ONENOTE_VERSION_DAYS: "5" } } } };
  const after = JSON.parse(withServer(`\uFEFF${JSON.stringify(before)}`, { ...entry, env: { ONENOTE_COM: "on" } }));
  assert.deepEqual(after, { theme: "dark", mcpServers: { mail: { command: "a" }, onenote: { ...entry, env: { ONENOTE_VERSION_DAYS: "5", ONENOTE_COM: "on" } } } });
  assert.deepEqual(JSON.parse(withServer(undefined, entry)), { mcpServers: { onenote: entry } });
});

test("the old file is kept as a copy; a broken file is not touched", () => {
  const dir = tmp();
  const file = path.join(dir, "claude_desktop_config.json");
  fs.writeFileSync(file, '{"mcpServers":{}}');
  assert.match(addToClaudeDesktop(entry, [dir]), /added/);
  assert.equal(fs.readFileSync(path.join(dir, "claude_desktop_config.before-onenote.json"), "utf8"), '{"mcpServers":{}}');
  assert.deepEqual(JSON.parse(fs.readFileSync(file, "utf8")).mcpServers.onenote, entry);
  fs.writeFileSync(file, "{ broken");
  assert.throws(() => addToClaudeDesktop(entry, [dir]), /left as it is/);
  assert.equal(fs.readFileSync(file, "utf8"), "{ broken");
  assert.match(addToClaudeDesktop(entry, []), /not found/);
  fs.rmSync(dir, { recursive: true });
});

test("Windows: the usual folder, and the private one of the Store version if it has its own file", () => {
  const home = tmp();
  const env = { APPDATA: path.join(home, "Roaming"), LOCALAPPDATA: path.join(home, "Local") };
  assert.deepEqual(desktopFolders(env, "win32", home), []);
  const own = path.join(env.LOCALAPPDATA, "Packages", "AnthropicPBC.Claude_x", "LocalCache", "Roaming", "Claude");
  fs.mkdirSync(own, { recursive: true });
  assert.deepEqual(desktopFolders(env, "win32", home), [path.join(env.APPDATA, "Claude")]);
  fs.writeFileSync(path.join(own, "claude_desktop_config.json"), "{}");
  assert.deepEqual(desktopFolders(env, "win32", home), [path.join(env.APPDATA, "Claude"), own]);
  fs.rmSync(home, { recursive: true });
});

test("without a terminal, setup names what is missing; with everything given it runs through", () => {
  const home = tmp();
  const env = { ...process.env, ONENOTE_CACHE_DIR: path.join(home, "cache"), APPDATA: path.join(home, "Roaming"), LOCALAPPDATA: path.join(home, "Local"), HOME: home, USERPROFILE: home, XDG_CONFIG_HOME: path.join(home, ".config") };
  delete env.ONENOTE_CLIENT_ID;
  const run = (...args) => spawnSync(process.execPath, ["dist/index.js", "setup", ...args], { env, encoding: "utf8" });
  assert.match(run().stderr, /Needed: --client-id/);
  const r = run("--client-id", ID, "--tenant", "consumers", "--no-login", "--for", "claude-desktop");
  assert.match(r.stdout, /Settings saved[\s\S]*Claude Desktop: not found/, r.stderr);
  assert.deepEqual(JSON.parse(fs.readFileSync(path.join(home, "cache", "config.json"), "utf8")), { clientId: ID, tenantId: "consumers" });
  fs.rmSync(home, { recursive: true });
});

test("a field of the Claude Desktop extension that was left empty counts as not set", () => {
  const cfg = loadConfig({ ONENOTE_TENANT_ID: "${user_config.tenant}", ONENOTE_CACHE_DIR: tmp() });
  assert.equal(cfg.tenantId, "common");
});
