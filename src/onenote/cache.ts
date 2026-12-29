// Origin: joshmaster2165/onenote-mcp src/onenote.ts (MIT, joshmaster2165)
/** Small LRU cache with an approximate byte budget. */
export class LruCache<V> {
  private map = new Map<string, { value: V; size: number; at: number }>();
  private total = 0;
  constructor(
    private readonly maxBytes: number,
    private readonly ttlMs: number,
  ) {}

  get(key: string): V | undefined {
    const hit = this.map.get(key);
    if (!hit) return undefined;
    if (Date.now() - hit.at > this.ttlMs) {
      this.delete(key);
      return undefined;
    }
    this.map.delete(key);
    this.map.set(key, hit);
    return hit.value;
  }

  set(key: string, value: V, size: number): void {
    this.delete(key);
    this.map.set(key, { value, size, at: Date.now() });
    this.total += size;
    while (this.total > this.maxBytes && this.map.size > 1) {
      const oldest = this.map.keys().next().value as string;
      this.delete(oldest);
    }
  }

  delete(key: string): void {
    const hit = this.map.get(key);
    if (!hit) return;
    this.total -= hit.size;
    this.map.delete(key);
  }

  clear(): void {
    this.map.clear();
    this.total = 0;
  }
}
