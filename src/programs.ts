// Where to start other programs from. Windows looks in the current folder first when it is given a bare name, and an MCP
// client may start this server inside any project folder: a powershell.exe or pandoc.exe lying there would run.
import fs from "node:fs";
import path from "node:path";

/** Full path of a program that comes with Windows. */
export const system32 = (...rel: string[]): string => path.win32.join(process.env.SystemRoot || "C:\\Windows", "System32", ...rel);

export const POWERSHELL = system32("WindowsPowerShell", "v1.0", "powershell.exe");

/** Full path of a program in one of the absolute folders of PATH; relative folders and the current one do not count. */
export function findOnPath(name: string, env: NodeJS.ProcessEnv = process.env): string | undefined {
  const file = process.platform === "win32" && !/\.exe$/i.test(name) ? `${name}.exe` : name;
  for (const dir of (env.PATH ?? env.Path ?? "").split(path.delimiter)) {
    const full = path.join(dir, file);
    if (path.isAbsolute(dir) && fs.statSync(full, { throwIfNoEntry: false })?.isFile()) return full;
  }
  return undefined;
}
