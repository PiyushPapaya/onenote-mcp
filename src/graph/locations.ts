/** OneNote locations: `me`, `groups/<id>`, `sites/<id>`. Each maps to a Graph path under the root. */

const LOCATION = /^(me|(groups|sites)\/[A-Za-z0-9\-_.,]+)$/;

/** Parses a comma list like "me,groups/<id>,sites/<id>". Empty input gives ["me"]. */
export function parseLocations(raw: string | undefined): string[] {
  const out: string[] = [];
  for (const part of (raw ?? "").split(/\s+|,(?=\s*(?:me|groups\/|sites\/))/)) {
    const loc = part.trim().replace(/^\/+|\/+$/g, "").replace(/\/onenote$/, "");
    if (!loc) continue;
    if (!LOCATION.test(loc)) throw new Error(`Invalid OneNote location "${loc}". Use me, groups/<id> or sites/<id>.`);
    if (!out.includes(loc)) out.push(loc);
  }
  return out.length ? out : ["me"];
}

/** Graph path (relative to the Graph root) of a location's OneNote API. */
export function locationBase(location: string): string {
  return `${location}/onenote`;
}

/** Remembers which location an item id was seen in, so later calls by id are routed correctly. */
export class LocationMap {
  private ids = new Map<string, string>();

  remember(id: string, location: string): void {
    this.ids.set(id, location);
  }

  /** Location of a known id, else the default (first) location. */
  of(id: string, fallback: string): string {
    return this.ids.get(id) ?? fallback;
  }
}
