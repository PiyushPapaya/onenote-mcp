// Image sources from the Windows desktop: the clipboard and a screenshot of all screens.
// One-shot Windows PowerShell 5.1 child (-Sta, needed for the clipboard); the PNG comes back base64 on stdout.
import { spawn } from "node:child_process";
import { POWERSHELL } from "../programs.js";

export type CaptureKind = "clipboard" | "screenshot";

const SCRIPT = `
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type -Namespace W -Name Dpi -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
[void][W.Dpi]::SetProcessDPIAware()
if ($env:ONENOTE_CAPTURE -eq 'clipboard') {
  $img = [Windows.Forms.Clipboard]::GetImage()
  if ($img -eq $null) { [Console]::Error.WriteLine('NO_CLIPBOARD_IMAGE'); exit 4 }
} else {
  $b = [Windows.Forms.SystemInformation]::VirtualScreen
  $img = New-Object Drawing.Bitmap $b.Width, $b.Height
  $g = [Drawing.Graphics]::FromImage($img)
  $g.CopyFromScreen($b.Left, $b.Top, 0, 0, $img.Size)
  $g.Dispose()
}
$ms = New-Object IO.MemoryStream
$img.Save($ms, [Drawing.Imaging.ImageFormat]::Png)
[Convert]::ToBase64String($ms.ToArray())
`;

/** Returns the clipboard image or a full-desktop screenshot as PNG bytes (Windows only). */
export function captureImage(kind: CaptureKind): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    if (process.platform !== "win32") return reject(new Error(`${kind}: images from the ${kind} only work on Windows.`));
    const encoded = Buffer.from(SCRIPT, "utf16le").toString("base64");
    const child = spawn(POWERSHELL, ["-NoProfile", "-NonInteractive", "-Sta", "-EncodedCommand", encoded], {
      env: { ...process.env, ONENOTE_CAPTURE: kind },
      windowsHide: true,
      stdio: ["ignore", "pipe", "pipe"],
    });
    let out = "";
    let err = "";
    const timer = setTimeout(() => child.kill(), 30_000);
    child.stdout.setEncoding("utf8").on("data", (d) => (out += d));
    child.stderr.setEncoding("utf8").on("data", (d) => (err += d));
    child.on("error", (e) => {
      clearTimeout(timer);
      reject(new Error(`Cannot start powershell.exe: ${e.message}`));
    });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code === 4) return reject(new Error("The clipboard holds no image. Copy an image (or press Win+Shift+S) first."));
      if (code !== 0) return reject(new Error(`${kind} capture failed: ${err.replace(/\s+/g, " ").trim().slice(0, 300)}`));
      resolve(Buffer.from(out.trim(), "base64"));
    });
  });
}
