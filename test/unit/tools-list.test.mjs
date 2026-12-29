// The serialised tools/list answer stays under 28 kB (COM tool enabled counts too).
import { test } from "node:test";
import assert from "node:assert/strict";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { loadConfig } from "../../dist/config.js";
import { Auth } from "../../dist/auth/msal.js";
import { GraphClient } from "../../dist/graph/client.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { registerTools } from "../../dist/tools/register.js";

test("tools/list JSON is under 28 kB", async () => {
  const cfg = loadConfig({ ONENOTE_ACCESS_TOKEN: "x" });
  const auth = new Auth(cfg);
  const mcp = new McpServer({ name: "t", version: "1" });
  process.env.ONENOTE_COM = "on";
  try {
    registerTools(mcp, { cfg, auth, onenote: new OneNote(new GraphClient(cfg, auth), cfg.locations) });
  } finally {
    delete process.env.ONENOTE_COM;
  }
  const [a, b] = InMemoryTransport.createLinkedPair();
  await mcp.connect(a);
  const c = new Client({ name: "c", version: "1" });
  await c.connect(b);
  const size = Buffer.byteLength(JSON.stringify(await c.listTools()));
  console.log(`tools/list bytes: ${size}`);
  await c.close();
  assert.ok(size < 28_000, `tools/list is ${size} bytes`);
});
