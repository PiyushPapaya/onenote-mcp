// Which local files may be put on a page. A note can hold hidden instructions, and a notebook can be shared: so only
// files from folders the user allowed, and never keys or credentials, whatever a tool call asks for.
import fs from "node:fs/promises";
import path from "node:path";

const SECRET_FOLDERS = /(^|[\\/])(\.(ssh|aws|gnupg|azure|kube|docker|password-store)|\.config[\\/](gh|gcloud|op|rclone)|gcloud)([\\/]|$)/;
const SECRET_FILES =
  /^(\.env(\..*)?|\.npmrc|\.pypirc|\.netrc|_netrc|\.pgpass|\.git-credentials|\.?credentials(\.json)?|id_(rsa|dsa|ecdsa|ed25519)(\.pub)?|.*\.(pem|key|pfx|p12|ppk|jks|keystore|kdbx?|ovpn))$/;

const inside = (file: string, folder: string): boolean => {
  const rel = path.relative(folder, file);
  return !rel || (rel !== ".." && !rel.startsWith(`..${path.sep}`) && !path.isAbsolute(rel));
};

/** Refuses key and credential files and everything in the server's own settings folder. */
export function assertNoSecret(file: string, cacheDir: string): void {
  const f = path.resolve(file).toLowerCase();
  const base = path.basename(f);
  // NTFS stream syntax (key.pem::$DATA) would dodge the name checks.
  if (base.includes(":") || inside(f, path.resolve(cacheDir).toLowerCase()) || SECRET_FOLDERS.test(f) || SECRET_FILES.test(base)) {
    throw new Error(`Refusing to attach ${path.basename(file)}: it looks like a credential or key file.`);
  }
}

/** Checks a file a tool wants to put on a page and returns its real path (links resolved). Read only that path. */
export async function attachableFile(file: string, cfg: { attachDirs: string[]; cacheDir: string }): Promise<string> {
  // \\server\share and //server/share would make Windows connect to that server and sign in there.
  if (/^[\\/]{2}/.test(file)) throw new Error("Network (UNC) paths are not accepted. Copy the file to a local folder first.");
  if (!path.isAbsolute(file)) throw new Error("The file path must be absolute.");
  const resolve = (p: string) => fs.realpath(p).catch(() => undefined);
  const real = await resolve(file);
  const roots = (await Promise.all(cfg.attachDirs.map(resolve))).filter((r) => r !== undefined);
  // Outside the allowed folders the answer is the same whether the file exists or not.
  if (!roots.some((r) => inside(real ?? path.resolve(file), r)) && !(real === undefined && cfg.attachDirs.some((d) => inside(path.resolve(file), d)))) {
    throw new Error(
      `${file} is outside the folders files may be attached from: ${cfg.attachDirs.join(", ")}. Copy it there, or the user can ` +
        "allow its folder with ONENOTE_ATTACH_DIRS or `configure --attach-dirs` (several separated by ;).",
    );
  }
  if (!real || !(await fs.stat(real)).isFile()) throw new Error(`File not found: ${file}`);
  assertNoSecret(real, (await resolve(cfg.cacheDir)) ?? cfg.cacheDir);
  return real;
}
