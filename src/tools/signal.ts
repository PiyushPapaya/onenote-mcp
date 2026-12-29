import { AsyncLocalStorage } from "node:async_hooks";

/** Abort signal of the MCP request being handled (set by the tool wrapper in register.ts). */
const store = new AsyncLocalStorage<AbortSignal | undefined>();

export const withSignal = <T>(signal: AbortSignal | undefined, fn: () => T): T => store.run(signal, fn);
export const currentSignal = (): AbortSignal | undefined => store.getStore();
