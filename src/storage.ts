import fs from "node:fs";
import path from "node:path";
import type { Config } from "./config.js";

/** Folder name for an account. Ids like "<oid>.<tid>" are kept; anything unsafe becomes "_". */
export function accountFolderName(homeAccountId: string | undefined): string {
  const safe = (homeAccountId ?? "").replace(/[^A-Za-z0-9._-]/g, "_").replace(/^\.+/, "_");
  return safe || "static";
}

/** Per-account folder under <cacheDir>/accounts/. Created owner-only where the OS allows. */
export function accountDir(cfg: Pick<Config, "cacheDir">, homeAccountId: string | undefined): string {
  const dir = path.join(cfg.cacheDir, "accounts", accountFolderName(homeAccountId));
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  return dir;
}

/** Account folders that exist (home account ids as folder names). */
export function listAccountDirs(cfg: Pick<Config, "cacheDir">): string[] {
  try {
    return fs.readdirSync(path.join(cfg.cacheDir, "accounts"), { withFileTypes: true }).filter((e) => e.isDirectory()).map((e) => e.name);
  } catch {
    return [];
  }
}
