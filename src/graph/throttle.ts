/** Client-side rate limiter: max concurrent calls, plus rolling 60 s and 1 h limits over one request log. */
import fs from "node:fs";

export interface ThrottleOptions {
  concurrency: number;
  perMinute: number;
  perHour: number;
  /** Longest a call may wait for a bucket before failing with ThrottleWaitError. */
  maxWaitMs?: number;
  /**
   * File that shares the request log between processes. Graph counts requests per app and user,
   * so a restarted server (or a second client) must not start again from a full budget.
   */
  stateFile?: string;
  now?: () => number;
  sleep?: (ms: number) => Promise<void>;
}

export class ThrottleWaitError extends Error {
  constructor(public readonly retryInMs: number) {
    super(`Throttled: request budget is used up, retry in about ${Math.ceil(retryInMs / 1000)} s.`);
    this.name = "ThrottleWaitError";
  }
}

const MINUTE = 60_000;
const HOUR = 3_600_000;

export class Throttle {
  private active = 0;
  private hour: number[] = [];
  private waiters: (() => void)[] = [];
  private readonly now: () => number;
  private readonly sleep: (ms: number) => Promise<void>;

  constructor(private readonly o: ThrottleOptions) {
    this.now = o.now ?? Date.now;
    this.sleep = o.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
  }

  /** Merges the hour bucket with the shared state file (other processes' requests). */
  private loadHour(t: number): void {
    if (this.o.stateFile) {
      try {
        const saved = JSON.parse(fs.readFileSync(this.o.stateFile, "utf8")) as unknown;
        // The file is written after every request, so it already holds this process's entries.
        if (Array.isArray(saved)) this.hour = saved.filter((x): x is number => typeof x === "number");
      } catch {
        // Missing or unreadable file: keep the in-memory bucket.
      }
    }
    this.hour = this.hour.filter((x) => t - x < HOUR);
  }

  private saveHour(): void {
    if (!this.o.stateFile) return;
    try {
      fs.writeFileSync(this.o.stateFile, JSON.stringify(this.hour));
    } catch {
      // Best effort: the in-memory bucket still applies.
    }
  }

  /** Requests still available in the rolling hour. */
  get hourlyRemaining(): number {
    const t = this.now();
    this.loadHour(t);
    return Math.max(0, this.o.perHour - this.hour.length);
  }

  /** Waits for a slot, runs fn, releases the slot. */
  async run<T>(fn: () => Promise<T>): Promise<T> {
    await this.acquire();
    try {
      return await fn();
    } finally {
      this.active--;
      this.waiters.shift()?.();
    }
  }

  private async acquire(): Promise<void> {
    for (;;) {
      const t = this.now();
      this.loadHour(t);
      const minute = this.hour.filter((x) => t - x < MINUTE);

      if (this.active >= this.o.concurrency) {
        await new Promise<void>((r) => this.waiters.push(r));
        continue;
      }
      let wait = 0;
      if (minute.length >= this.o.perMinute) wait = Math.max(wait, minute[0] + MINUTE - t);
      if (this.hour.length >= this.o.perHour) wait = Math.max(wait, this.hour[0] + HOUR - t);
      if (wait <= 0) {
        this.active++;
        this.hour.push(t);
        this.saveHour();
        return;
      }
      if (this.o.maxWaitMs !== undefined && wait > this.o.maxWaitMs) {
        // Pass the wake-up on: a queued caller must not wait for a release that will never come.
        this.waiters.shift()?.();
        throw new ThrottleWaitError(wait);
      }
      await this.sleep(wait);
    }
  }
}
