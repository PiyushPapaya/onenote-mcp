import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { Auth } from "../../dist/auth/msal.js";
import { hintFor, aadCode, explainAuthError } from "../../dist/auth/consent.js";
import { runAccountAction } from "../../dist/tools/account.js";
import { accountFolderName } from "../../dist/storage.js";

const cfgFor = (cacheDir, extra = {}) => ({
  clientId: "app-1",
  tenantId: "organizations",
  authFlow: "browser",
  openBrowser: false,
  scopes: ["Notes.ReadWrite"],
  cacheDir,
  ...extra,
});

async function withAccounts(fn) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-acct-"));
  try {
    for (const [id, username, tenantId] of [
      ["oid1.tid1", "student@example.edu", "tid1"],
      ["oid2.9188", "me@outlook.com", "consumers"],
    ]) {
      const d = path.join(dir, "accounts", id);
      await fs.mkdir(d, { recursive: true });
      await fs.writeFile(path.join(d, "account.json"), JSON.stringify({ homeAccountId: id, username, clientId: "app-1", tenantId }));
    }
    await fn(dir);
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
}

// ---- consent mapping ----
test("consent: AADSTS codes map to plain-language advice for school/work tenants", () => {
  assert.match(hintFor("AADSTS65001: The user or administrator has not consented"), /admin to approve/s);
  assert.match(hintFor("AADSTS90094: admin must grant permission"), /administrator must approve.*consumers/s);
  assert.match(hintFor("AADSTS700016: Application not found"), /client ID/);
  assert.match(hintFor("AADSTS53003: blocked by Conditional Access"), /Conditional Access/);
  assert.match(hintFor("AADSTS50020: user from another tenant"), /account type/);
  assert.equal(hintFor("something unrelated"), undefined);
  assert.equal(aadCode("x AADSTS65001: y"), "AADSTS65001");
  assert.match(explainAuthError("AADSTS65001 nope"), /^AADSTS65001 nope\n.+Notes\.ReadWrite/s);
  assert.equal(explainAuthError("plain"), "plain");
});

// ---- storage ----
test("storage: account folder names are filesystem safe", () => {
  assert.equal(accountFolderName("oid.tid"), "oid.tid");
  assert.equal(accountFolderName("../x/y"), "__x_y");
  assert.equal(accountFolderName(undefined), "static");
});

// ---- Auth account management (file level, no network) ----
test("auth: list, implicit and explicit select, per-account folder, sign out", async () => {
  await withAccounts(async (dir) => {
    const auth = new Auth(cfgFor(dir));
    assert.equal(auth.accounts().length, 2);
    assert.equal(auth.selected(), undefined); // two accounts, none chosen
    assert.equal(auth.select("nobody"), undefined);
    assert.equal(auth.select("ME@outlook.com")?.homeAccountId, "oid2.9188");
    assert.equal(auth.accountId, "oid2.9188");
    assert.equal(auth.selected().tenantId, "consumers");

    assert.equal(await auth.signOut("student@example.edu"), 1);
    assert.equal(auth.accounts().length, 1);
    assert.equal(await auth.signOut("student@example.edu"), 0);
  });
});

test("auth: a static token uses the static account folder", () => {
  const auth = new Auth(cfgFor("/nowhere", { accessToken: "tok" }));
  assert.equal(auth.accountId, "static");
});

// ---- onenote_account tool logic with a fake Auth ----
function fakeAuth(over = {}) {
  const calls = [];
  const accounts = [
    { homeAccountId: "a1", username: "a@example.edu", tenantId: "t1" },
    { homeAccountId: "a2", username: "b@outlook.com", tenantId: "consumers" },
  ];
  let sel = accounts[0];
  return {
    calls,
    usesStaticToken: false,
    flow: "browser",
    accounts: () => accounts,
    selected: () => sel,
    select: (t) => ((sel = accounts.find((a) => a.username === t || a.homeAccountId === t) ?? sel), accounts.find((a) => a.username === t || a.homeAccountId === t)),
    signOut: async (t) => (calls.push(["signOut", t]), 1),
    startLogin: async (flow, o) => (calls.push(["startLogin", flow, o]), { kind: "browser", url: "https://login.example/x", opened: false, expiresAt: new Date(Date.now() + 300_000) }),
    status: async () => ({ signedIn: true, username: sel.username, mode: "msal" }),
    ...over,
  };
}

test("account tool: status, list, select, sign_out", async () => {
  const auth = fakeAuth();
  let switched = 0;
  const sw = () => switched++;
  assert.match(await runAccountAction(auth, { action: "status" }), /Signed in as a@example\.edu\. 2 account/);
  const list = await runAccountAction(auth, { action: "list" });
  assert.match(list, /\* a@example\.edu/);
  assert.match(list, /b@outlook\.com/);
  assert.match(await runAccountAction(auth, { action: "select", account: "b@outlook.com" }, sw), /now b@outlook\.com/);
  assert.match(await runAccountAction(auth, { action: "select", account: "zzz" }, sw), /No account matches/);
  assert.match(await runAccountAction(auth, { action: "select" }), /needs `account`/);
  assert.match(await runAccountAction(auth, { action: "sign_out", account: "a1" }, sw), /Signed out/);
  assert.deepEqual(auth.calls[0], ["signOut", "a1"]);
  assert.equal(switched, 2);
});

test("account tool: sign_in is a no-op when signed in, adds an account with tenant_id", async () => {
  const auth = fakeAuth();
  assert.match(await runAccountAction(auth, { action: "sign_in" }), /OneNote tools are ready/);
  assert.equal(auth.calls.length, 0);
  const out = await runAccountAction(auth, { action: "sign_in", tenant_id: "consumers", client_id: "app-2" });
  assert.match(out, /https:\/\/login\.example\/x/);
  assert.deepEqual(auth.calls[0], ["startLogin", "browser", { clientId: "app-2", tenantId: "consumers" }]);
});

test("account tool: not signed in starts sign-in and reports the last failure with advice", async () => {
  const auth = fakeAuth({ status: async () => ({ signedIn: false, lastError: "AADSTS65001 no consent\nAsk IT", mode: "msal" }) });
  const out = await runAccountAction(auth, { action: "sign_in", method: "device" });
  assert.match(out, /Previous sign-in attempt failed: AADSTS65001/);
  assert.equal(auth.calls[0][1], "device");
});

test("account tool: static token mode", async () => {
  const auth = fakeAuth({ usesStaticToken: true });
  assert.match(await runAccountAction(auth, { action: "sign_in" }), /ONENOTE_ACCESS_TOKEN/);
  assert.match(await runAccountAction(auth, { action: "list" }), /ONENOTE_ACCESS_TOKEN/);
});
