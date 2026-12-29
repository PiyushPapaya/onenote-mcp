/** Parser for multipart/* response bodies (e.g. includeInkML=true page content). */

export interface MultipartPart {
  /** Content-Disposition name, if any. */
  name?: string;
  contentType: string;
  headers: Record<string, string>;
  data: Buffer;
}

/** Extracts the boundary from a Content-Type header; handles quoted boundaries. */
export function boundaryOf(contentType: string): string | undefined {
  const m = /boundary=(?:"([^"]+)"|([^;\s]+))/i.exec(contentType);
  return m?.[1] ?? m?.[2];
}

/** Splits a multipart body into parts. Returns undefined if the content type has no boundary. */
export function parseMultipart(body: Buffer, contentType: string): MultipartPart[] | undefined {
  const boundary = boundaryOf(contentType);
  if (!boundary) return undefined;
  const delim = Buffer.from(`--${boundary}`);
  const parts: MultipartPart[] = [];

  let pos = body.indexOf(delim);
  while (pos !== -1) {
    let start = pos + delim.length;
    if (body.subarray(start, start + 2).toString() === "--") break; // closing delimiter
    // Skip the line break after the boundary (CRLF or LF).
    if (body[start] === 0x0d) start++;
    if (body[start] === 0x0a) start++;
    const next = body.indexOf(delim, start);
    if (next === -1) break;
    // The line break before the next delimiter belongs to the delimiter, not the part.
    let end = next;
    if (body[end - 1] === 0x0a) end--;
    if (body[end - 1] === 0x0d) end--;
    parts.push(toPart(body.subarray(start, end)));
    pos = next;
  }
  return parts;
}

function toPart(raw: Buffer): MultipartPart {
  const crlf = raw.indexOf("\r\n\r\n");
  const lf = raw.indexOf("\n\n");
  const useCrlf = crlf !== -1 && (lf === -1 || crlf <= lf);
  const split = useCrlf ? crlf : lf;
  const headText = split === -1 ? "" : raw.subarray(0, split).toString("utf8");
  const data = split === -1 ? raw : raw.subarray(split + (useCrlf ? 4 : 2));

  const headers: Record<string, string> = {};
  for (const line of headText.split(/\r?\n/)) {
    const i = line.indexOf(":");
    if (i > 0) headers[line.slice(0, i).trim().toLowerCase()] = line.slice(i + 1).trim();
  }
  const name = /name="?([^";]+)"?/i.exec(headers["content-disposition"] ?? "")?.[1];
  return { name, contentType: headers["content-type"] ?? "application/octet-stream", headers, data: Buffer.from(data) };
}
