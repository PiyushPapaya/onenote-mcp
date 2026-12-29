import { GraphError, type GraphClient } from "./client.js";

export interface Operation {
  status: string;
  resourceLocation?: string;
  resourceId?: string;
  error?: { code?: string; message?: string };
}

export interface PollOptions {
  /** Give up after this long and return the last state (still running). Default 30 s. */
  maxWaitMs?: number;
  sleep?: (ms: number) => Promise<void>;
}

/** The URL to poll from a 202 response, if the call started a long-running operation. */
export function operationLocation(res: Response): string | undefined {
  return res.status === 202 ? (res.headers.get("operation-location") ?? undefined) : undefined;
}

/**
 * Polls an operation URL (Operation-Location) with backoff 1, 2, 4, 8 s (cap 8 s) until it is
 * Completed or Failed. Throws on Failed; returns the running state if maxWaitMs passes.
 */
export async function pollOperation(client: GraphClient, location: string, opts: PollOptions = {}): Promise<Operation> {
  const sleep = opts.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
  const maxWait = opts.maxWaitMs ?? 30_000;
  let waited = 0;
  for (let attempt = 0; ; attempt++) {
    const op = await client.get<Operation>(location);
    const status = op.status?.toLowerCase();
    if (status === "completed") return op;
    if (status === "failed") {
      throw new GraphError(`OneNote operation failed: ${op.error?.message ?? op.error?.code ?? "unknown error"}`, 0, op.error?.code);
    }
    const delay = Math.min(1000 * 2 ** attempt, 8000);
    if (waited + delay > maxWait) return op;
    await sleep(delay);
    waited += delay;
  }
}
