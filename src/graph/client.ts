import path from "node:path";
import type { Auth } from "../auth/msal.js";
import type { Config } from "../config.js";
import { currentSignal } from "../tools/signal.js";
import { Throttle, ThrottleWaitError } from "./throttle.js";

export class GraphError extends Error {
  constructor(
    message: string,
    public readonly status: number,
    public readonly code?: string,
    public readonly requestId?: string,
  ) {
    super(message);
    this.name = "GraphError";
  }
}

export type Query = Record<string, string | number | boolean | undefined>;

export interface RequestOptions {
  query?: Query;
  /** JSON-serialisable body, or a raw body with an explicit contentType. */
  json?: unknown;
  body?: Buffer | string;
  contentType?: string;
  accept?: string;
  timeoutMs?: number;
}

const SERVER_ERRORS = new Set([502, 503, 504]);
const MAX_BACKOFF_MS = 60_000;
const WRITE_NOTE =
  " The request may already have been applied: re-read the page before repeating a write.";

/** Hints for OneNote error codes that users commonly hit. */
const ONENOTE_HINTS: Record<string, string> = {
  "10008":
    "A document library holds more than 5000 OneNote items, so Graph cannot list or filter it. Open sections by id instead of listing all notebooks or pages, or move notebooks into a smaller library.",
  "10013":
    "Too many sections for a cross-notebook query. Narrow the request with a section_id or notebook_id.",
  "20266":
    "Graph does not support this cross-section query on this account. Query one section at a time with section_id.",
  "20102": "The requested OneNote item does not exist or you do not have access to it.",
  "40004": "The notebook or section is read-only or you lack permission to write to it.",
};

/** Builds an OData query string, keeping `$` literal and encoding values with %20 for spaces. */
export function buildQuery(query?: Query): string {
  if (!query) return "";
  const parts: string[] = [];
  for (const [key, value] of Object.entries(query)) {
    if (value === undefined || value === "") continue;
    parts.push(`${key}=${encodeURIComponent(String(value))}`);
  }
  return parts.length ? `?${parts.join("&")}` : "";
}

/** Escapes a value for use inside an OData single-quoted string literal. */
export function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

export interface GraphClientOptions {
  throttle?: Throttle;
  sleep?: (ms: number) => Promise<void>;
}

export class GraphClient {
  private readonly throttle: Throttle;
  private readonly sleep: (ms: number) => Promise<void>;
  /** Ids of just created pages (as they appear in URLs) and until when a 404 on them only means "not there yet". */
  private readonly settling = new Map<string, number>();

  constructor(
    private readonly cfg: Config,
    private readonly auth: Auth,
    opts: GraphClientOptions = {},
  ) {
    this.sleep = opts.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
    this.throttle =
      opts.throttle ??
      new Throttle({
        concurrency: cfg.concurrency,
        perMinute: 120,
        perHour: cfg.hourlyRequestBudget,
        maxWaitMs: 40_000,
        stateFile: cfg.accessToken || !cfg.cacheDir ? undefined : path.join(cfg.cacheDir, "request-log.json"),
      });
  }

  /** Resolves a OneNote-relative path ("notebooks") or an absolute Graph URL. */
  resolve(pathOrUrl: string, query?: Query): string {
    if (/^https?:\/\//i.test(pathOrUrl)) {
      this.assertAllowed(pathOrUrl);
      return pathOrUrl + buildQuery(query);
    }
    const clean = pathOrUrl.replace(/^\/+/, "");
    return `${this.cfg.graphRoot}/${this.cfg.basePath}/${clean}${buildQuery(query)}`;
  }

  /** Graph answers 404 for some seconds after creating a page: requests for this id are retried in that time. */
  settle(id: string): void {
    this.settling.set(encodeURIComponent(id), Date.now() + 60_000);
  }

  private settlingId(url: string): string | undefined {
    for (const [id, until] of this.settling) {
      if (Date.now() > until) this.settling.delete(id);
      else if (url.includes(id)) return id;
    }
    return undefined;
  }

  /** Requests left in the rolling hourly budget (the throttle makes calls wait or fail beyond it). */
  get hourlyBudgetLeft(): number {
    return this.throttle.hourlyRemaining;
  }

  /** Absolute URL of a path under another OneNote location (me, groups/<id>, sites/<id>). */
  urlAt(location: string, rel: string): string {
    return `${this.cfg.graphRoot}/${location}/onenote/${rel.replace(/^\/+/, "")}`;
  }

  /** Refuse to send the bearer token anywhere other than Microsoft Graph (or the configured root). */
  assertAllowed(url: string): void {
    let u: URL;
    try {
      u = new URL(url);
    } catch {
      throw new GraphError(`Invalid URL: ${url}`, 0);
    }
    const host = u.host;
    // Plain http only for a loopback mock; never send the token unencrypted elsewhere.
    if (u.protocol !== "https:" && !["127.0.0.1", "localhost", "[::1]"].includes(u.hostname)) {
      throw new GraphError(`Refusing to send credentials over plain HTTP to ${host}.`, 0);
    }
    if (!this.cfg.allowedHosts.has(host)) {
      throw new GraphError(
        `Refusing to send credentials to ${host}. Only Microsoft Graph URLs are fetched.`,
        0,
      );
    }
  }

  async request(method: string, pathOrUrl: string, opts: RequestOptions = {}): Promise<Response> {
    const url = this.resolve(pathOrUrl, opts.query);
    let refreshed = false;
    // The client cancelled the tool call: reads stop at once, a write that is already on its way is left to finish.
    const cancel = currentSignal();
    // Writes may have been applied before an error came back, so they are retried on 429 only.
    const isWrite = method !== "GET" && method !== "HEAD";

    for (let attempt = 0; ; attempt++) {
      const token = await this.auth.getToken(refreshed);
      const headers: Record<string, string> = { Authorization: `Bearer ${token}` };
      if (opts.accept) headers.Accept = opts.accept;

      let body: Uint8Array<ArrayBuffer> | string | undefined;
      if (opts.json !== undefined) {
        headers["Content-Type"] = "application/json";
        body = JSON.stringify(opts.json);
      } else if (opts.body !== undefined) {
        headers["Content-Type"] = opts.contentType ?? "application/octet-stream";
        body = typeof opts.body === "string" ? opts.body : new Uint8Array(opts.body);
      }

      const timeout = AbortSignal.timeout(opts.timeoutMs ?? 60_000);
      const signal = cancel && !isWrite ? AbortSignal.any([timeout, cancel]) : timeout;
      let res: Response;
      let sent = false;
      try {
        res = await this.throttle.run(() => {
          cancel?.throwIfAborted();
          sent = true;
          return fetch(url, {
            method,
            headers,
            body,
            redirect: "manual",
            signal,
          });
        });
      } catch (err) {
        if (err instanceof ThrottleWaitError) throw new GraphError(err.message, 429);
        if (cancel?.aborted && (!isWrite || !sent)) throw new GraphError("The call was cancelled.", 0);
        if (!isWrite && attempt < 3) {
          await this.sleep(500 * 2 ** attempt);
          continue;
        }
        const msg = err instanceof Error ? err.message : String(err);
        throw new GraphError(`Network error calling Microsoft Graph: ${msg}${isWrite ? WRITE_NOTE : ""}`, 0);
      }

      // Follow redirects ourselves so the Authorization header never leaks off-host.
      if (res.status >= 300 && res.status < 400 && res.headers.get("location")) {
        const location = new URL(res.headers.get("location")!, url).toString();
        if (location.startsWith("http:") && url.startsWith("https:")) throw new GraphError("Refusing to follow a redirect to plain HTTP.", 0);
        const redirected = await fetch(location, {
          method: "GET",
          signal,
        });
        if (!redirected.ok) throw await toGraphError(redirected);
        return redirected;
      }

      if (res.status === 401 && !refreshed && !this.auth.usesStaticToken) {
        refreshed = true;
        continue;
      }

      if (res.status === 429 && attempt < 3) {
        // OneNote often omits Retry-After: back off 1, 2, 4 ... s (cap 60 s).
        const retryAfter = Number(res.headers.get("retry-after"));
        const delay = Number.isFinite(retryAfter) && retryAfter > 0 ? retryAfter * 1000 : 1000 * 2 ** attempt;
        await this.sleep(Math.min(delay, MAX_BACKOFF_MS));
        continue;
      }
      if (SERVER_ERRORS.has(res.status) && !isWrite && attempt < 3) {
        await this.sleep(1000 * 2 ** attempt);
        continue;
      }

      const settling = this.settlingId(url);
      if (settling && method === "DELETE" && res.ok) this.settling.delete(settling);
      // A 404 means nothing was applied, so a write may be repeated too.
      if (settling && res.status === 404 && attempt < 4) {
        await this.sleep(1000 * 2 ** attempt);
        continue;
      }

      if (!res.ok) throw await toGraphError(res, isWrite && SERVER_ERRORS.has(res.status));
      return res;
    }
  }

  async json<T>(method: string, pathOrUrl: string, opts: RequestOptions = {}): Promise<T> {
    const res = await this.request(method, pathOrUrl, { accept: "application/json", ...opts });
    if (res.status === 204) return undefined as T;
    const text = await res.text();
    return (text ? JSON.parse(text) : undefined) as T;
  }

  async get<T>(pathOrUrl: string, query?: Query): Promise<T> {
    return this.json<T>("GET", pathOrUrl, { query });
  }

  async text(pathOrUrl: string, query?: Query, accept = "text/html"): Promise<string> {
    const res = await this.request("GET", pathOrUrl, { query, accept });
    return res.text();
  }

  async bytes(url: string): Promise<{ data: Buffer; contentType: string }> {
    const res = await this.request("GET", url, { timeoutMs: 120_000 });
    const data = Buffer.from(await res.arrayBuffer());
    return { data, contentType: res.headers.get("content-type") ?? "application/octet-stream" };
  }

  /** Follows @odata.nextLink until `limit` items are collected. */
  async collect<T>(pathOrUrl: string, query: Query | undefined, limit: number): Promise<T[]> {
    const items: T[] = [];
    let next: string | undefined = this.resolve(pathOrUrl, query);
    const top = Number(query?.$top);
    let skip = Number(query?.$skip ?? 0);
    while (next && items.length < limit) {
      const page: { value?: T[]; "@odata.nextLink"?: string } = await this.get(next);
      const got = page.value ?? [];
      items.push(...got);
      next = page["@odata.nextLink"];
      // OneNote often omits nextLink even when more items exist: a full page means "try the next $skip".
      if (!next && top > 0 && got.length === top) {
        skip += top;
        next = this.resolve(pathOrUrl, { ...query, $skip: skip });
      }
    }
    return items.slice(0, limit);
  }
}

async function toGraphError(res: Response, maybeApplied = false): Promise<GraphError> {
  const requestId = res.headers.get("request-id") ?? res.headers.get("client-request-id") ?? undefined;
  let code: string | undefined;
  let message = `${res.status} ${res.statusText}`;
  try {
    const body = (await res.json()) as {
      error?: { code?: string; message?: string };
    };
    if (body?.error) {
      code = body.error.code;
      if (body.error.message) message = `${res.status}: ${body.error.message}`;
    }
  } catch {
    // Non-JSON error body; keep the status line.
  }

  const hint = code && ONENOTE_HINTS[code];
  if (hint) message += ` (${hint})`;
  if (res.status === 403 && /encrypted/i.test(message)) {
    message += " The section is password-protected; Graph cannot read it. Unlock it in OneNote or skip it.";
  } else if (res.status === 403) {
    message +=
      " Check that the app registration has the Notes.ReadWrite delegated permission and that you consented to it.";
  }
  if (maybeApplied) message += WRITE_NOTE;
  return new GraphError(message, res.status, code, requestId);
}
