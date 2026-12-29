// One combined content fetch: GET content?includeIDs=true&includeInkML=true, no Accept header.
// Origin: split logic after dovrosenberg/onenote-mcp src/page-content.ts pageHtml/renderPageInk (MIT).
import { parseMultipart } from "../graph/multipart.js";

export interface PageContent {
  html: string;
  /** Raw InkML document, when the answer carried an InkML part. */
  inkml?: string;
  /** The HTML says the page holds ink (Graph leaves an InkNode comment) */
  inkExpected: boolean;
  multipart: boolean;
}

/** Splits an includeInkML answer. A non-multipart answer is HTML only. */
export function splitPageContent(body: Buffer, contentType: string): PageContent {
  const parts = /multipart/i.test(contentType) ? parseMultipart(body, contentType) : undefined;
  let html: string;
  let inkml: string | undefined;
  if (parts) {
    const htmlPart = parts.find((p) => /html/i.test(p.contentType)) ?? parts.find((p) => /^presentation$/i.test(p.name ?? ""));
    const inkPart = parts.find((p) => /ink/i.test(p.contentType) || /ink/i.test(p.name ?? "") || /<(\w+:)?ink[\s>]/.test(p.data.subarray(0, 4000).toString("utf8")));
    html = htmlPart ? htmlPart.data.toString("utf8") : "";
    inkml = inkPart && inkPart !== htmlPart ? inkPart.data.toString("utf8") : undefined;
    // Graph sends an empty InkML document (no trace) for pages without handwriting.
    if (inkml && !/<(\w+:)?trace[\s>]/.test(inkml)) inkml = undefined;
  } else {
    html = body.toString("utf8");
  }
  return { html, inkml, inkExpected: /InkNode is not supported/i.test(html) || /data-ink|<ink[\s>]/i.test(html), multipart: Boolean(parts) };
}
