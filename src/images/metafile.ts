// EMF/WMF -> PNG through GDI+ (System.Drawing in Windows PowerShell), so no native npm dependency.
// Other platforms keep the "not decodable" placeholder. GDI+ is a native parser: only files with a valid
// EMF/WMF header and a sane size reach it (the same parser OneNote desktop uses to show the page);
// ONENOTE_METAFILE=off turns conversion off.
import { execFile } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { POWERSHELL } from "../programs.js";

/** Longest edge of the rendered PNG. */
const MAX_PX = 2048;
const MAX_INPUT_BYTES = 20 * 1024 * 1024;

const SCRIPT = `
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$m = New-Object System.Drawing.Imaging.Metafile($env:MF_IN)
$w = [double]$m.Width; $h = [double]$m.Height
if ($w -le 0 -or $h -le 0) { throw 'empty metafile' }
$s = [Math]::Min(${MAX_PX} / [Math]::Max($w, $h), 2.0)
$bmp = New-Object System.Drawing.Bitmap([int][Math]::Max(1, $w * $s), [int][Math]::Max(1, $h * $s))
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::White)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g.DrawImage($m, 0, 0, $bmp.Width, $bmp.Height)
$bmp.Save($env:MF_OUT, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose(); $m.Dispose()
`;

export const metafileSupported = (platform: string = process.platform, env: NodeJS.ProcessEnv = process.env): boolean =>
  platform === "win32" && (env.ONENOTE_METAFILE ?? "on").toLowerCase() !== "off";

/** EMF: EMR_HEADER record (type 1) with the " EMF" signature at byte 40. WMF: placeable key or a standard header. */
export function looksLikeMetafile(data: Buffer): boolean {
  if (data.length >= 88 && data.readUInt32LE(0) === 1 && data.toString("latin1", 40, 44) === " EMF") return true;
  if (data.length >= 22 && data.readUInt32LE(0) === 0x9ac6cdd7) return true;
  return data.length >= 18 && [1, 2].includes(data.readUInt16LE(0)) && data.readUInt16LE(2) === 9 && [0x100, 0x300].includes(data.readUInt16LE(4));
}

/** Renders an EMF or WMF file to PNG. Throws when the platform cannot or the file is broken. */
export async function metafileToPng(data: Buffer, kind: string): Promise<Buffer> {
  if (!metafileSupported()) throw new Error(`${kind} images can only be converted on Windows (and not with ONENOTE_METAFILE=off).`);
  if (data.length > MAX_INPUT_BYTES) throw new Error(`${kind} image is larger than ${MAX_INPUT_BYTES / 1024 / 1024} MB.`);
  if (!looksLikeMetafile(data)) throw new Error(`The file is not a valid ${kind} image.`);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-mf-"));
  try {
    const input = path.join(dir, `in.${kind.toLowerCase()}`);
    const output = path.join(dir, "out.png");
    await fs.writeFile(input, data);
    await new Promise<void>((resolve, reject) => {
      execFile(
        POWERSHELL,
        ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", SCRIPT],
        { env: { ...process.env, MF_IN: input, MF_OUT: output }, timeout: 30_000, windowsHide: true },
        (err, _out, stderr) => (err ? reject(new Error(`${kind} conversion failed: ${String(stderr || err.message).trim().split("\n")[0]}`)) : resolve()),
      );
    });
    return await fs.readFile(output);
  } finally {
    await fs.rm(dir, { recursive: true, force: true }).catch(() => {});
  }
}
