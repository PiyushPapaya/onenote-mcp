import { spawn } from "node:child_process";
import { system32 } from "../programs.js";
import fsSync from "node:fs";
import fs from "node:fs/promises";
import path from "node:path";
import {
  InteractionRequiredAuthError,
  PublicClientApplication,
  type AccountInfo,
  type AuthenticationResult,
  type ICachePlugin,
  type TokenCacheContext,
} from "@azure/msal-node";
import { cliCommand, type AuthFlow, type Config } from "../config.js";
import { accountDir, listAccountDirs } from "../storage.js";
import { explainAuthError, hintFor } from "./consent.js";

export type LoginPrompt =
  | { kind: "device"; userCode: string; verificationUri: string; expiresAt: Date }
  | { kind: "browser"; url: string; opened: boolean; expiresAt: Date };

/** Thrown when no usable token exists. The message tells the user how to finish signing in. */
export class AuthRequiredError extends Error {
  constructor(
    message: string,
    public readonly prompt?: LoginPrompt,
  ) {
    super(message);
    this.name = "AuthRequiredError";
  }
}

export class ConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ConfigError";
  }
}

/** Persists the MSAL token cache to a user-only JSON file. */
export class FileCachePlugin implements ICachePlugin {
  constructor(private readonly file: string) {}

  async beforeCacheAccess(ctx: TokenCacheContext): Promise<void> {
    try {
      const data = await fs.readFile(this.file, "utf8");
      ctx.tokenCache.deserialize(data);
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== "ENOENT") throw err;
    }
  }

  async afterCacheAccess(ctx: TokenCacheContext): Promise<void> {
    if (!ctx.cacheHasChanged) return;
    await fs.mkdir(path.dirname(this.file), { recursive: true, mode: 0o700 });
    const tmp = `${this.file}.${process.pid}.tmp`;
    await fs.writeFile(tmp, ctx.tokenCache.serialize(), { mode: 0o600 });
    await fs.rename(tmp, this.file);
  }
}

export function describeLogin(prompt: LoginPrompt): string {
  if (prompt.kind === "device") {
    const minutes = Math.max(1, Math.round((prompt.expiresAt.getTime() - Date.now()) / 60_000));
    return (
      `Microsoft sign-in required for OneNote.\n` +
      `1. Open ${prompt.verificationUri}\n` +
      `2. Enter the code: ${prompt.userCode}\n` +
      `3. Sign in with the Microsoft account that owns the notebooks.\n` +
      `The code expires in about ${minutes} minute(s). After signing in, retry the request.`
    );
  }
  return (
    `Microsoft sign-in required for OneNote.\n` +
    (prompt.opened
      ? "A browser window has opened on this computer. Sign in there with your work or school account, then retry the request.\n"
      : "Open this link in a browser on this computer and sign in, then retry the request:\n") +
    `If no window appeared, use this link: ${prompt.url}`
  );
}

/**
 * MSAL reports device-code failures as a bare "post_request_failed". Ask the endpoint directly so
 * the user sees Microsoft's actual reason (e.g. AADSTS700016) and a fix.
 */
async function explainDeviceCodeFailure(cfg: Config, o: LoginOverrides, err: unknown): Promise<string> {
  const base = err instanceof Error ? err.message : String(err);
  let detail = "";
  try {
    const res = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(o.tenantId ?? cfg.tenantId)}/oauth2/v2.0/devicecode`, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ client_id: o.clientId ?? cfg.clientId ?? "", scope: [...cfg.scopes, "offline_access"].join(" ") }),
      signal: AbortSignal.timeout(15_000),
    });
    const body = (await res.json()) as { error?: string; error_description?: string };
    if (body.error) detail = (body.error_description ?? body.error).split(/\s*Trace ID:/)[0].trim();
  } catch {
    // Diagnostics are best effort.
  }
  const hint = hintFor(`${detail} ${base}`);
  return [`Microsoft sign-in failed: ${detail || base}`, hint].filter(Boolean).join("\n");
}

/** Opens a URL in the default browser without going through a shell. */
function openInBrowser(url: string): Promise<boolean> {
  const [cmd, args] =
    process.platform === "darwin"
      ? ["open", [url]]
      : process.platform === "win32"
        ? [system32("rundll32.exe"), ["url.dll,FileProtocolHandler", url]]
        : ["xdg-open", [url]];
  return new Promise((resolve) => {
    try {
      const child = spawn(cmd, args, { stdio: "ignore", detached: true });
      child.once("error", () => resolve(false));
      child.once("spawn", () => {
        child.unref();
        resolve(true);
      });
    } catch {
      resolve(false);
    }
  });
}

const SUCCESS_PAGE =
  "<html><body style=\"font-family:system-ui;padding:3em\"><h2>Signed in to OneNote MCP</h2>" +
  "<p>You can close this tab and go back to Claude.</p></body></html>";
const ERROR_PAGE =
  "<html><body style=\"font-family:system-ui;padding:3em\"><h2>OneNote MCP sign-in failed</h2>" +
  "<p>Go back to Claude for details.</p></body></html>";

const BROWSER_LOGIN_WINDOW_MS = 5 * 60_000;

/** A signed-in account. Its token cache and (later) index live in accounts/<homeAccountId>/. */
export interface AccountProfile {
  homeAccountId: string;
  username: string;
  /** Per-account app registration and tenant; fall back to the global config when absent. */
  clientId?: string;
  tenantId?: string;
}

/** Per-sign-in overrides, remembered with the account after a successful sign-in. */
export interface LoginOverrides {
  clientId?: string;
  tenantId?: string;
}

const CACHE_FILE = "msal-cache.json";
const PROFILE_FILE = "account.json";
const STAGING_ID = "_pending";

export class Auth {
  private pcas = new Map<string, PublicClientApplication>();
  private pending?: { prompt: LoginPrompt; done: Promise<AuthenticationResult | null> };
  private lastLoginError?: string;

  constructor(private readonly cfg: Config) {}

  get usesStaticToken(): boolean {
    return Boolean(this.cfg.accessToken);
  }

  get flow(): AuthFlow {
    return this.cfg.authFlow;
  }

  // ------------------------------------------------------------ accounts

  private accountsRoot(): string {
    return path.join(this.cfg.cacheDir, "accounts");
  }

  /** All accounts that have signed in on this machine. */
  accounts(): AccountProfile[] {
    const out: AccountProfile[] = [];
    for (const name of listAccountDirs(this.cfg)) {
      if (name === STAGING_ID) continue;
      try {
        out.push(JSON.parse(fsSync.readFileSync(path.join(this.accountsRoot(), name, PROFILE_FILE), "utf8")) as AccountProfile);
      } catch {
        // Folder without a profile (e.g. only an index): not a signed-in account.
      }
    }
    return out;
  }

  /** The selected account; with exactly one account it is selected implicitly. */
  selected(): AccountProfile | undefined {
    const all = this.accounts();
    let id: string | undefined;
    try {
      id = fsSync.readFileSync(path.join(this.accountsRoot(), "selected"), "utf8").trim();
    } catch {
      // nothing selected yet
    }
    return all.find((a) => a.homeAccountId === id) ?? (all.length === 1 ? all[0] : undefined);
  }

  /** Folder id for per-account data: the selected account, or "static" with ONENOTE_ACCESS_TOKEN. */
  get accountId(): string | undefined {
    return this.cfg.accessToken ? "static" : this.selected()?.homeAccountId;
  }

  /** Switches the active account by home account id or user name. */
  select(target: string): AccountProfile | undefined {
    const t = target.trim().toLowerCase();
    const hit = this.accounts().find((a) => a.homeAccountId.toLowerCase() === t || a.username.toLowerCase() === t);
    if (!hit) return undefined;
    fsSync.mkdirSync(this.accountsRoot(), { recursive: true, mode: 0o700 });
    fsSync.writeFileSync(path.join(this.accountsRoot(), "selected"), hit.homeAccountId, { mode: 0o600 });
    this.pending = undefined;
    return hit;
  }

  // ----------------------------------------------------------------- MSAL

  private newPca(clientId: string | undefined, tenantId: string | undefined, cacheFile: string): PublicClientApplication {
    if (!clientId) {
      throw new ConfigError(
        "OneNote MCP is not configured yet: no app (client) ID. Register an app in Microsoft Entra " +
          `(README: "Register an app"), then run: ${cliCommand()} configure --client-id <id> --tenant <tenant>. ` +
          "Alternatively set ONENOTE_CLIENT_ID in the MCP server config, or pass client_id to onenote_account sign_in.",
      );
    }
    return new PublicClientApplication({
      auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId ?? this.cfg.tenantId}` },
      cache: { cachePlugin: new FileCachePlugin(cacheFile) },
    });
  }

  private cacheFile(id: string): string {
    return path.join(accountDir(this.cfg, id), CACHE_FILE);
  }

  private pcaFor(profile: AccountProfile): PublicClientApplication {
    let pca = this.pcas.get(profile.homeAccountId);
    if (!pca) {
      pca = this.newPca(profile.clientId ?? this.cfg.clientId, profile.tenantId, this.cacheFile(profile.homeAccountId));
      this.pcas.set(profile.homeAccountId, pca);
    }
    return pca;
  }

  /** A sign-in writes to a staging cache; it moves into the account folder once the account id is known. */
  private loginPca(o: LoginOverrides): PublicClientApplication {
    const file = this.cacheFile(STAGING_ID);
    fsSync.rmSync(file, { force: true });
    return this.newPca(o.clientId ?? this.cfg.clientId, o.tenantId, file);
  }

  private async adopt(result: AuthenticationResult, o: LoginOverrides): Promise<void> {
    const id = result.account?.homeAccountId;
    if (!id) return;
    const dir = accountDir(this.cfg, id);
    await fs.rename(this.cacheFile(STAGING_ID), path.join(dir, CACHE_FILE));
    const profile: AccountProfile = {
      homeAccountId: id,
      username: result.account!.username,
      clientId: o.clientId ?? this.cfg.clientId,
      tenantId: o.tenantId ?? this.cfg.tenantId,
    };
    await fs.writeFile(path.join(dir, PROFILE_FILE), JSON.stringify(profile, null, 2), { mode: 0o600 });
    this.pcas.delete(id);
    this.select(id);
  }

  /** Returns a Graph access token, or throws AuthRequiredError after starting a sign-in. */
  async getToken(forceRefresh = false): Promise<string> {
    if (this.cfg.accessToken) return this.cfg.accessToken;

    const profile = this.selected();
    if (profile) {
      const pca = this.pcaFor(profile);
      const accounts = await pca.getTokenCache().getAllAccounts();
      const account = accounts.find((a) => a.homeAccountId === profile.homeAccountId) ?? accounts[0];
      if (account) {
        try {
          const result = await pca.acquireTokenSilent({ account, scopes: this.cfg.scopes, forceRefresh });
          if (result?.accessToken) return result.accessToken;
        } catch (err) {
          if (!(err instanceof InteractionRequiredAuthError)) throw err;
        }
      }
    }

    const prompt = await this.startLogin(this.cfg.authFlow, { clientId: profile?.clientId, tenantId: profile?.tenantId });
    throw new AuthRequiredError(describeLogin(prompt), prompt);
  }

  /** Whether a token can be had without the user. */
  async canRefreshSilently(): Promise<boolean> {
    if (this.cfg.accessToken) return true;
    const profile = this.selected();
    if (!profile) return false;
    const pca = this.pcaFor(profile);
    const account = (await pca.getTokenCache().getAllAccounts()).find((a) => a.homeAccountId === profile.homeAccountId);
    if (!account) return false;
    return pca.acquireTokenSilent({ account, scopes: this.cfg.scopes }).then((r) => Boolean(r?.accessToken), () => false);
  }

  /** Starts (or reuses) a sign-in. It completes in the background once the user finishes it. */
  async startLogin(flow: AuthFlow = this.cfg.authFlow, overrides: LoginOverrides = {}): Promise<LoginPrompt> {
    if (this.pending && this.pending.prompt.kind === flow && this.pending.prompt.expiresAt.getTime() - Date.now() > 30_000) {
      return this.pending.prompt;
    }
    return flow === "browser" ? this.startBrowserLogin(overrides) : this.startDeviceLogin(overrides);
  }

  private track(done: Promise<AuthenticationResult | null>, o: LoginOverrides, reportFailures: () => boolean) {
    const tracked = done
      .then(async (result) => {
        this.lastLoginError = undefined;
        if (result?.account) {
          await this.adopt(result, o);
          console.error(`[onenote-mcp] Signed in as ${result.account.username}`);
        }
        return result;
      })
      .catch((err: unknown) => {
        const msg = err instanceof Error ? err.message : String(err);
        this.lastLoginError = explainAuthError(msg);
        if (reportFailures()) console.error(`[onenote-mcp] Sign-in did not complete: ${this.lastLoginError}`);
        return null;
      })
      .finally(() => {
        if (this.pending?.done === tracked) this.pending = undefined;
      });
    return tracked;
  }

  private async startBrowserLogin(o: LoginOverrides): Promise<LoginPrompt> {
    const pca = this.loginPca(o);
    let urlIssued = false;
    let resolvePrompt!: (p: LoginPrompt) => void;
    const promptPromise = new Promise<LoginPrompt>((resolve) => (resolvePrompt = resolve));

    const done = pca.acquireTokenInteractive({
      scopes: this.cfg.scopes,
      prompt: "select_account",
      successTemplate: SUCCESS_PAGE,
      errorTemplate: ERROR_PAGE,
      openBrowser: async (url: string) => {
        urlIssued = true;
        const opened = this.cfg.openBrowser ? await openInBrowser(url) : false;
        resolvePrompt({ kind: "browser", url, opened, expiresAt: new Date(Date.now() + BROWSER_LOGIN_WINDOW_MS) });
      },
    });
    const tracked = this.track(done, o, () => urlIssued);

    const prompt = await Promise.race([
      promptPromise,
      done.then(
        () => {
          throw new Error("Sign-in finished before a browser was opened.");
        },
        (err: unknown) => {
          const msg = err instanceof Error ? err.message : String(err);
          throw new ConfigError(`Microsoft sign-in failed: ${explainAuthError(msg)}`);
        },
      ),
    ]);
    this.pending = { prompt, done: tracked };
    return prompt;
  }

  private async startDeviceLogin(o: LoginOverrides): Promise<LoginPrompt> {
    const pca = this.loginPca(o);
    let codeIssued = false;
    let resolvePrompt!: (p: LoginPrompt) => void;
    const promptPromise = new Promise<LoginPrompt>((resolve) => (resolvePrompt = resolve));

    const done = pca.acquireTokenByDeviceCode({
      scopes: this.cfg.scopes,
      deviceCodeCallback: (response) => {
        // MSAL invokes the callback with an empty object when the endpoint returns an error.
        if (!response?.userCode || !response.verificationUri) return;
        codeIssued = true;
        resolvePrompt({
          kind: "device",
          userCode: response.userCode,
          verificationUri: response.verificationUri,
          expiresAt: new Date(Date.now() + response.expiresIn * 1000),
        });
      },
    });
    const tracked = this.track(done, o, () => codeIssued);

    // If MSAL fails before issuing a code (bad client ID, blocked flow), surface the reason.
    const prompt = await Promise.race([
      promptPromise,
      done.then(
        () => {
          throw new Error("Sign-in finished before a device code was issued.");
        },
        async (err: unknown) => {
          throw new ConfigError(await explainDeviceCodeFailure(this.cfg, o, err));
        },
      ),
    ]);
    this.pending = { prompt, done: tracked };
    return prompt;
  }

  /** Waits for an in-progress sign-in (CLI use). */
  async waitForLogin(): Promise<AccountInfo | null> {
    if (!this.pending) {
      const s = this.selected();
      if (!s) return null;
      return (await this.pcaFor(s).getTokenCache().getAllAccounts())[0] ?? null;
    }
    const result = await this.pending.done;
    return result?.account ?? null;
  }

  async status(): Promise<{
    signedIn: boolean;
    username?: string;
    accountId?: string;
    pending?: LoginPrompt;
    lastError?: string;
    mode: "static-token" | "msal";
  }> {
    if (this.cfg.accessToken) return { signedIn: true, username: "(static access token)", accountId: "static", mode: "static-token" };
    const profile = this.selected();
    const signedIn = profile ? (await this.pcaFor(profile).getTokenCache().getAllAccounts()).length > 0 : false;
    return {
      signedIn,
      username: signedIn ? profile?.username : undefined,
      accountId: profile?.homeAccountId,
      pending: this.pending?.prompt,
      lastError: this.lastLoginError,
      mode: "msal",
    };
  }

  /** Removes the token cache of one account (default: the selected one). Returns how many were removed. */
  async signOut(target?: string): Promise<number> {
    if (this.cfg.accessToken) return 0;
    const profile = target
      ? this.accounts().find((a) => a.homeAccountId === target || a.username.toLowerCase() === target.toLowerCase())
      : this.selected();
    this.pending = undefined;
    if (!profile) return 0;
    const dir = accountDir(this.cfg, profile.homeAccountId);
    await fs.rm(path.join(dir, CACHE_FILE), { force: true });
    await fs.rm(path.join(dir, PROFILE_FILE), { force: true });
    this.pcas.delete(profile.homeAccountId);
    return 1;
  }
}
