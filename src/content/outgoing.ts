import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import dns from "node:dns/promises";
import dnsCb from "node:dns";
import https from "node:https";
import net from "node:net";
import sharp from "sharp";
import { captureImage } from "../images/capture.js";
import { metafileToPng } from "../images/metafile.js";
import { editImage, type ImageEdit } from "../images/edit.js";
import { normalizeForUpload } from "../images/model-image.js";
import { loadFragment, type PageImage } from "../content/html.js";
import type { BinaryPart, OneNote } from "../onenote/pages.js";

/** Display width cap for large screenshots inserted into a page (the full-res file is still stored). */
const MAX_DISPLAY_WIDTH = 960;

export type ImageQuality = "fullres" | "web";

/** Downloads one image from a page, preferring full resolution and falling back to the web copy. */
export async function loadPageImage(
  onenote: OneNote,
  pageId: string,
  index: number,
  quality: ImageQuality = "fullres",
): Promise<{ data: Buffer; contentType: string; image: PageImage; total: number }> {
  const page = await onenote.getParsedPage(pageId);
  const image = page.images.find((i) => i.index === index);
  if (!image) {
    throw new Error(
      page.images.length
        ? `Page has ${page.images.length} image(s); image_index must be between 1 and ${page.images.length}.`
        : "This page has no images.",
    );
  }
  const candidates = quality === "fullres" ? [image.fullresSrc, image.src] : [image.src, image.fullresSrc];
  let lastErr: unknown;
  for (const url of candidates) {
    if (!url) continue;
    try {
      const res = await onenote.getResource(url);
      if (image.metafile) return { data: await metafileToPng(res.data, image.metafile), contentType: "image/png", image, total: page.images.length };
      return { ...res, image, total: page.images.length };
    } catch (err) {
      lastErr = err;
    }
  }
  throw lastErr instanceof Error ? lastErr : new Error("Image has no downloadable source.");
}

/** Parses onenote-image://{pageId}/{n} (also onenote-image:{pageId}/{n}). */
function parseOneNoteImageRef(src: string): { pageId: string; index: number } | undefined {
  const m = /^onenote-image:(?:\/\/)?(.+)\/(\d+)$/i.exec(src.trim());
  if (!m) return undefined;
  return { pageId: decodeURIComponent(m[1]), index: Number.parseInt(m[2], 10) };
}

function localPath(src: string): string | undefined {
  const file = /^file:\/\//i.test(src) ? fileURLToPath(src) : decodeURI(src);
  // UNC / device paths would make Windows connect (and send NTLM credentials) to another host.
  if (/^[\\/]{2}/.test(file)) throw new Error(`Network paths are not accepted for images: ${src}`);
  if (file.startsWith("~/")) return path.join(os.homedir(), file.slice(2));
  if (path.isAbsolute(file)) return file;
  return undefined;
}

export interface PreparedContent {
  html: string;
  parts: BinaryPart[];
  notes: string[];
}

/**
 * Rewrites <img> sources so OneNote can ingest them:
 * - local paths, file:// URLs and data: URLs become multipart parts ("name:imgN")
 * - onenote-image://{pageId}/{n} copies an image from another OneNote page
 * - https:// URLs are downloaded first (SSRF-guarded) and uploaded like local files
 * - clipboard: and screenshot: take the clipboard image or a screenshot of all screens (Windows), only with allowCapture
 */
export async function prepareOutgoingHtml(
  html: string,
  opts: { onenote: OneNote; allowCapture?: boolean; edit?: ImageEdit },
): Promise<PreparedContent> {
  const $ = loadFragment(html);
  const parts: BinaryPart[] = [];
  const notes: string[] = [];
  const imgs = $("img").toArray();

  for (const el of imgs) {
    const $el = $(el);
    const src = ($el.attr("src") ?? "").trim();
    if (!src) {
      $el.remove();
      continue;
    }
    if (/^name:/i.test(src)) continue;

    let raw: Buffer;
    let label: string;
    const ref = parseOneNoteImageRef(src);
    const capture = /^(clipboard|screenshot):?$/i.exec(src)?.[1]?.toLowerCase() as "clipboard" | "screenshot" | undefined;
    if (capture) {
      if (!opts.allowCapture) throw new Error(`${capture}: is only accepted as onenote_insert_image source.`);
      raw = await captureImage(capture);
      label = capture === "clipboard" ? "the clipboard image" : "a screenshot";
    } else if (/^https:\/\//i.test(src)) {
      raw = await downloadRemoteImage(src);
      label = src;
    } else if (/^http:\/\//i.test(src)) {
      throw new Error(`Only https:// web images are supported (${src}).`);
    } else if (ref) {
      raw = (await loadPageImage(opts.onenote, ref.pageId, ref.index, "fullres")).data;
      label = `image ${ref.index} from page ${ref.pageId}`;
    } else if (/^data:/i.test(src)) {
      const m = /^data:([^;,]+)?(;base64)?,(.*)$/is.exec(src);
      if (!m || !m[2]) throw new Error("Only base64 data: URLs are supported for images.");
      raw = Buffer.from(m[3], "base64");
      label = "inline data URL";
    } else {
      const file = localPath(src);
      if (!file) {
        throw new Error(
          `Image source "${src}" is a relative path. Use an absolute path (e.g. /Users/me/shot.png), ` +
            "a file:// URL, a data: URL, an https:// URL, or onenote-image://{pageId}/{n}.",
        );
      }
      const stat = await fs.stat(file).catch(() => undefined);
      if (!stat?.isFile()) throw new Error(`Image file not found: ${file}`);
      if (stat.size > 25 * 1024 * 1024) throw new Error(`Image file is larger than 25 MB: ${file}`);
      raw = await fs.readFile(file);
      label = file;
    }

    let normalized;
    try {
      normalized = await normalizeForUpload(raw);
      if (opts.edit) normalized = await normalizeForUpload(await editImage(normalized.data, opts.edit));
    } catch (err) {
      throw new Error(`${label}: ${(err as Error).message}`);
    }

    const name = `img${parts.length + 1}`;
    parts.push({ name, contentType: normalized.contentType, data: normalized.data });
    $el.attr("src", `name:${name}`);

    const w = Number($el.attr("width")) || 0;
    const h = Number($el.attr("height")) || 0;
    if (w && !h) $el.attr("height", String(Math.round((normalized.height * w) / normalized.width)));
    else if (h && !w) $el.attr("width", String(Math.round((normalized.width * h) / normalized.height)));
    else if (!w && !h && normalized.width > MAX_DISPLAY_WIDTH) {
      $el.attr("width", String(MAX_DISPLAY_WIDTH));
      $el.attr("height", String(Math.round((normalized.height * MAX_DISPLAY_WIDTH) / normalized.width)));
    }
    notes.push(`Embedded ${label} (${normalized.width}x${normalized.height}).`);
  }

  return { html: $.html(), parts, notes };
}

// ---------------------------------------------------------------- web images (SSRF guard)

const REMOTE_IMAGE_MAX_BYTES = 15 * 1024 * 1024;

/** Expands an IPv6 literal to 16 bytes (handles "::" and a trailing dotted quad); undefined when malformed. */
function ipv6Bytes(ip: string): number[] | undefined {
  let x = ip.toLowerCase().split("%")[0];
  const dotted = /(\d+)\.(\d+)\.(\d+)\.(\d+)$/.exec(x);
  if (dotted) {
    const q = dotted.slice(1).map(Number);
    x = x.slice(0, dotted.index) + ((q[0] << 8) | q[1]).toString(16) + ":" + ((q[2] << 8) | q[3]).toString(16);
  }
  const [head, tail, extra] = x.split("::");
  if (extra !== undefined) return undefined;
  const h = head ? head.split(":") : [];
  const t = tail === undefined ? [] : tail ? tail.split(":") : [];
  const fill = tail === undefined ? 0 : 8 - h.length - t.length;
  const groups = [...h, ...Array(Math.max(fill, 0)).fill("0"), ...t];
  if (groups.length !== 8) return undefined;
  return groups.flatMap((g) => { const n = Number.parseInt(g, 16); return [n >> 8, n & 255]; });
}

/** True for loopback, private, link-local, CGNAT, multicast, reserved and unspecified addresses (also IPv4 hidden in IPv6). */
export function isPrivateIp(ip: string): boolean {
  const v = net.isIP(ip);
  if (v === 4) {
    const [a, b] = ip.split(".").map(Number);
    return (
      a === 0 || a === 10 || a === 127 || a >= 224 ||
      (a === 100 && b >= 64 && b <= 127) ||
      (a === 169 && b === 254) ||
      (a === 172 && b >= 16 && b <= 31) ||
      (a === 192 && b === 168) ||
      (a === 192 && b === 0) ||
      (a === 198 && (b === 18 || b === 19))
    );
  }
  if (v === 6) {
    const B = ipv6Bytes(ip);
    if (!B) return true;
    const v4 = (o: number) => isPrivateIp(B.slice(o, o + 4).join("."));
    const zeros = (n: number) => B.slice(0, n).every((c) => c === 0);
    if (zeros(10) && B[10] === 255 && B[11] === 255) return v4(12); // ::ffff:a.b.c.d (also its hex form)
    if (zeros(12)) return true; // ::, ::1 and IPv4-compatible ::a.b.c.d
    if (B[0] === 0 && B[1] === 0x64 && B[2] === 0xff && B[3] === 0x9b && B.slice(4, 12).every((c) => c === 0)) return v4(12); // NAT64
    if (B[0] === 0 && B[1] === 0x64 && B[2] === 0xff && B[3] === 0x9b) return true; // NAT64 for local use (64:ff9b:1::/48)
    if (B[0] === 0x20 && B[1] === 0x02) return v4(2); // 6to4
    if (B[0] === 0x20 && B[1] === 0x01 && (B[2] === 0 || (B[2] === 0x0d && B[3] === 0xb8))) return true; // Teredo, documentation
    return (B[0] & 0xfe) === 0xfc || (B[0] === 0xfe && (B[1] & 0xc0) >= 0x80) || B[0] === 0xff;
  }
  return true;
}

async function assertPublicHost(host: string): Promise<void> {
  const bare = host.replace(/^\[|\]$/g, "");
  const addrs = net.isIP(bare) ? [bare] : (await dns.lookup(bare, { all: true })).map((a) => a.address);
  if (!addrs.length || addrs.some(isPrivateIp)) {
    throw new Error(`Refusing to download ${host}: it resolves to a private, loopback or link-local address.`);
  }
}

/** DNS lookup used for the actual connection: re-checks the address that is really dialled (no rebinding window). */
export function guardedLookup(host: string, options: dnsCb.LookupOptions | number | undefined, cb: (...a: any[]) => void): void {
  const o = typeof options === "object" && options ? { ...options } : {};
  dnsCb.lookup(host, { ...o, all: true }, (err, addrs) => {
    if (err) return cb(err);
    const list = addrs as unknown as { address: string; family: number }[];
    if (!list.length || list.some((a) => isPrivateIp(a.address))) {
      return cb(new Error(`Refusing to connect to ${host}: it resolves to a private, loopback or link-local address.`));
    }
    if (o.all) return cb(null, list);
    cb(null, list[0].address, list[0].family);
  });
}

/** One https GET without following redirects; the socket only connects to addresses that pass guardedLookup. */
function getOnce(u: URL): Promise<{ status: number; headers: import("node:http").IncomingHttpHeaders; res: import("node:http").IncomingMessage }> {
  return new Promise((resolve, reject) => {
    const req = https.get(u, { lookup: guardedLookup as any, signal: AbortSignal.timeout(20_000) }, (res) =>
      resolve({ status: res.statusCode ?? 0, headers: res.headers, res }),
    );
    req.on("error", reject);
  });
}

/** Downloads a public https image (max 15 MB, 3 redirects, each hop re-checked). */
export async function downloadRemoteImage(url: string): Promise<Buffer> {
  let current = url;
  for (let hop = 0; hop <= 3; hop++) {
    const u = new URL(current);
    if (u.protocol !== "https:") throw new Error(`Only https:// web images are supported (${current}).`);
    await assertPublicHost(u.hostname);
    const { status, headers, res } = await getOnce(u);
    if (status >= 300 && status < 400 && headers.location) {
      res.destroy();
      current = new URL(headers.location, u).toString();
      continue;
    }
    if (status < 200 || status >= 300) {
      res.destroy();
      throw new Error(`Could not download ${url}: HTTP ${status}.`);
    }
    if (!/^image\//i.test(String(headers["content-type"] ?? ""))) {
      res.destroy();
      throw new Error(`${url} is not an image.`);
    }
    const chunks: Buffer[] = [];
    let size = 0;
    for await (const chunk of res) {
      size += chunk.length;
      if (size > REMOTE_IMAGE_MAX_BYTES) {
        res.destroy();
        throw new Error(`${url} is larger than 15 MB.`);
      }
      chunks.push(Buffer.from(chunk));
    }
    return Buffer.concat(chunks);
  }
  throw new Error(`Too many redirects for ${url}.`);
}

// ---------------------------------------------------------------- upload byte budget

/** Whole-request cap: Graph rejects bodies above 4 MB (413); we stay under 3.5 MB by default. */
export function maxUploadBytes(): number {
  const n = Number(process.env.ONENOTE_MAX_UPLOAD_BYTES);
  return Number.isFinite(n) && n > 100_000 ? n : 3_500_000;
}

const PART_OVERHEAD = 400;
const MAX_BINARY_PARTS = 5; // Graph: 6 parts including Presentation/Commands
const MAX_RENDER_IMAGES = 5;

export interface Batch {
  html: string;
  parts: BinaryPart[];
}

/** Re-encodes an image as JPEG, shrinking quality then size until it is at most `limit` bytes. */
async function shrinkImage(part: BinaryPart, limit: number): Promise<BinaryPart | undefined> {
  if (!part.contentType.startsWith("image/") || /svg/.test(part.contentType)) return undefined;
  const meta = await sharp(part.data).metadata();
  let width = meta.width ?? 2000;
  for (const quality of [85, 70, 55]) {
    for (let scale = 1; scale >= 0.4; scale -= 0.2) {
      const out = await sharp(part.data)
        .flatten({ background: "#ffffff" })
        .resize({ width: Math.max(64, Math.round(width * scale)), withoutEnlargement: true })
        .jpeg({ quality })
        .toBuffer();
      if (out.length <= limit) return { name: part.name, contentType: "image/jpeg", data: out };
    }
  }
  return undefined;
}

function refSelector(name: string): string {
  return `[src="name:${name}"], [data="name:${name}"], [data-render-src="name:${name}"]`;
}

/**
 * Splits html + parts into requests that each stay under the byte cap and the 5-part limit.
 * Images that do not fit move to follow-up batches (appended to the page end afterwards).
 * Throws before anything is sent when a single file cannot fit.
 */
export async function planUpload(html: string, parts: BinaryPart[], cap = maxUploadBytes()): Promise<{ first: Batch; more: Batch[] }> {
  const $ = loadFragment(html);
  const htmlBytes = Buffer.byteLength($.html());
  const room = cap - htmlBytes - 8_000 - PART_OVERHEAD * 2;

  const fitted: BinaryPart[] = [];
  for (const part of parts) {
    let p = part;
    if (p.data.length > Math.max(room, 200_000)) {
      const smaller = await shrinkImage(p, Math.max(room, 200_000));
      if (!smaller) {
        throw new Error(
          `"${part.name}" is ${(p.data.length / 1e6).toFixed(1)} MB; Microsoft Graph accepts at most ` +
            `${(cap / 1e6).toFixed(1)} MB per request, so it was not sent. Use a smaller file.`,
        );
      }
      p = smaller;
    }
    fitted.push(p);
  }

  const batches: { parts: BinaryPart[]; size: number }[] = [{ parts: [], size: htmlBytes + PART_OVERHEAD }];
  for (const part of fitted) {
    const cost = part.data.length + PART_OVERHEAD;
    let b = batches.find((x) => x.size + cost <= cap && x.parts.length < MAX_BINARY_PARTS);
    if (!b) {
      b = { parts: [], size: PART_OVERHEAD };
      batches.push(b);
    }
    b.parts.push(part);
    b.size += cost;
  }

  const first: Batch = { html: "", parts: batches[0].parts };
  const more: Batch[] = [];
  for (const b of batches.slice(1)) {
    const els: string[] = [];
    for (const part of b.parts) {
      const found = $(refSelector(part.name));
      els.push(...found.toArray().map((e) => `<p>${$.html(e)}</p>`));
      found.remove();
    }
    more.push({ html: els.join("\n"), parts: b.parts });
  }
  first.html = $.html();
  for (const b of [first, ...more]) {
    if (loadFragment(b.html)("[data-render-src]").length > MAX_RENDER_IMAGES) {
      throw new Error(`At most ${MAX_RENDER_IMAGES} rendered (data-render-src) images fit in one request.`);
    }
  }
  return { first, more };
}
