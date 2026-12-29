// Desktop OneNote over COM, driven by one Windows PowerShell 5.1 child process that stays open between calls (no native addons).
// Idea (PowerShell bridge + raw COM calls) follows Peteroooooooo/local-onenote-mcp bridge.py; code is new.
import { spawn, type ChildProcessWithoutNullStreams } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { POWERSHELL } from "../programs.js";

export type ComOp = "get_hierarchy" | "get_page" | "update_hierarchy" | "update_page" | "delete" | "merge" | "publish" | "ink_isf" | "pdf_pages"
  | "open_hierarchy" | "close_notebook" | "recognize_ink" | "create_page" | "delete_object" | "com_id" | "navigate" | "page_ink" | "links" | "link" | "web_link" | "backup_folder";
/** One raw COM call. Returns the string the COM method produced ("" for void methods). */
export type ComRunner = (op: ComOp, args: Record<string, unknown>, timeoutMs?: number) => Promise<string>;

export class ComUnavailableError extends Error {}

const SCRIPT = `
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$app = $null
$schema = 2
$sections = @{}; $pageIds = @{}
# Every ink stroke of a page with its offset (dx, dy) to page coordinates in 1/96 inch.
function PageStrokes($id) {
  $x = ''; $app.GetPageContent([string]$id, [ref]$x, 1, $schema)
  $doc = [xml]$x
  $ns = New-Object Xml.XmlNamespaceManager $doc.NameTable; $ns.AddNamespace('one', $doc.DocumentElement.NamespaceURI)
  foreach ($el in $doc.SelectNodes('//one:InkWord[one:Data] | //one:InkDrawing[one:Data]', $ns)) {
    $sc = [System.Windows.Ink.StrokeCollection]::new([IO.MemoryStream]::new([Convert]::FromBase64String($el.SelectSingleNode('one:Data', $ns).InnerText)))
    # Where the ink sits on the page: its own Position, or its outline's plus the word's offset.
    $pos = $el.SelectSingleNode('(ancestor-or-self::*/one:Position)[last()]', $ns)
    $r = $sc.GetBounds()
    $dx = ([double]$pos.x + [double]$el.x) * 4 / 3 - $r.X; $dy = ([double]$pos.y + [double]$el.y) * 4 / 3 - $r.Y
    foreach ($s in $sc) { [pscustomobject]@{ s = $s; dx = $dx; dy = $dy } }
  }
}
function Tree($id, $scope) { $x = ''; $app.GetHierarchy($id, $scope, [ref]$x, $schema); ([xml]$x).DocumentElement }
# The web link of a page or section names the ids Graph uses for it.
function Link($id) { $w = ''; try { $app.GetWebHyperlinkToObject([string]$id, '', [ref]$w) } catch { }; [uri]::UnescapeDataString($w) + '&' }
function Invoke-Op($a) {
switch ($a.op) {
  'get_hierarchy' { $x = ''; $app.GetHierarchy([string]$a.id, [int]$a.scope, [ref]$x, $schema); $x }
  'get_page' { $x = ''; $app.GetPageContent([string]$a.id, [ref]$x, [int]$a.info, $schema); $x }
  'update_hierarchy' { $app.UpdateHierarchy([string]$a.xml, $schema) }
  'update_page' {
    $x = [IO.File]::ReadAllText([string]$a.file, [Text.Encoding]::UTF8)
    $app.UpdatePageContent($x, [DateTime]::MinValue, $schema)
    # Upload it now, so that Graph sees the change soon; a local notebook has nothing to sync.
    try { $app.SyncHierarchy(([xml]$x).DocumentElement.ID) } catch { }
  }
  'delete' { $app.DeleteHierarchy([string]$a.id, [DateTime]::MinValue, [bool]$a.permanent) }
  'merge' { $app.MergeSections([string]$a.source, [string]$a.dest) }
  'publish' { $app.Publish([string]$a.id, [string]$a.path, [int]$a.format, '') }
  'open_hierarchy' { $x = ''; $app.OpenHierarchy([string]$a.path, [string]$a.parent, [ref]$x, [int]$a.type); $x }
  'create_page' { $x = ''; $app.CreateNewPage([string]$a.section, [ref]$x, 0); $x }
  'delete_object' { $app.DeletePageContent([string]$a.id, [string]$a.object, [DateTime]::MinValue) }
  'navigate' { $app.NavigateTo([string]$a.id, '', $false) }
  'link' { $x = ''; $app.GetHyperlinkToObject([string]$a.id, [string]$a.object, [ref]$x); $x }
  'web_link' { $x = ''; try { $app.GetWebHyperlinkToObject([string]$a.id, '', [ref]$x) } catch { }; $x }
  'backup_folder' { $x = ''; $app.GetSpecialLocation(0, [ref]$x); $x }
  'links' { foreach ($i in $a.ids) { Link $i } }
  'com_id' {
    # Links are slow (about 20 ms each), so the ids found are kept while this process lives.
    $item = [string]$a.item
    # A section just made through Graph arrives with the next sync of its notebook.
    for ($i = 0; !$sections[$item] -and $i -lt $(if ($a.nowait) { 1 } else { 12 }); $i++) {
      $t = Tree '' 3
      if ($i -eq 1) { foreach ($e in $t.SelectNodes('//*[local-name()="Notebook"]')) { try { $app.SyncHierarchy($e.ID) } catch { } } }
      if ($i) { Start-Sleep -Seconds 2; $t = Tree '' 3 }
      foreach ($e in $t.SelectNodes('//*[(local-name()="Section" or local-name()="Notebook") and not(@isInRecycleBin)]')) {
        if ($sections.ContainsValue($e.ID)) { continue }
        $m = [regex]::Match((Link $e.ID), $(if ($e.LocalName -eq 'Section') { 'wdsectionfileid=([^&]+)&' } else { 'resid=([^&]+)&' }))
        if ($m.Success) { $sections[$m.Groups[1].Value] = $e.ID }
      }
    }
    $id = $sections[$item]
    if ($id -and $a.page) {
      # A page just made through Graph arrives with the next sync of its section.
      $sec = $id; $key = "$item|$($a.page)"
      for ($i = 0; $i -lt $(if ($a.nowait) { 1 } else { 12 }); $i++) {
        if (!$pageIds[$key]) {
          foreach ($e in (Tree $sec 4).SelectNodes('//*[local-name()="Page" and not(@isInRecycleBin)]')) {
            if ($pageIds.ContainsValue($e.ID)) { continue }
            $m = [regex]::Match((Link $e.ID), 'wdpartid=({[^}]+}{\\d+})')
            if ($m.Success) { $pageIds["$item|$($m.Groups[1].Value)"] = $e.ID }
          }
        }
        $id = $pageIds[$key]
        if ($id -or $a.nowait) { break }
        if ($i -eq 0) { $app.SyncHierarchy($sec) }
        Start-Sleep -Seconds 2
      }
    }
    $id
  }
  'close_notebook' { $app.CloseNotebook([string]$a.id) }
  'ink_isf' {
    Add-Type -AssemblyName PresentationCore, WindowsBase
    $d = [IO.File]::ReadAllText([string]$a.file, [Text.Encoding]::UTF8) | ConvertFrom-Json
    # One ISF (base64) per group and line, or one for all groups (merge); points are [x, y] or [x, y, pressure].
    $n = 0
    foreach ($g in $d.groups) {
      $color = [System.Windows.Media.ColorConverter]::ConvertFromString([string]$(if ($d.colors) { $d.colors[$n] } else { $d.color }))
      if (!$n -or !$d.merge) { $sc = [System.Windows.Ink.StrokeCollection]::new() }
      $n++
      foreach ($st in $g) {
        $pc = [System.Windows.Input.StylusPointCollection]::new()
        foreach ($p in $st) { $pc.Add([System.Windows.Input.StylusPoint]::new($p[0], $p[1], $(if ($p.Count -gt 2) { $p[2] } else { 0.5 }))) }
        $s = [System.Windows.Ink.Stroke]::new($pc)
        $s.DrawingAttributes.Color = $color
        $s.DrawingAttributes.Width = [double]$d.width; $s.DrawingAttributes.Height = [double]$d.width
        $sc.Add($s)
      }
      if ($d.merge -and $n -lt $d.groups.Count) { continue }
      $ms = [IO.MemoryStream]::new(); $sc.Save($ms); [Convert]::ToBase64String($ms.ToArray())
    }
  }
  'page_ink' {
    # The page's ink as InkML, in the form Graph uses.
    Add-Type -AssemblyName PresentationCore, WindowsBase
    $defs = New-Object Text.StringBuilder; $body = New-Object Text.StringBuilder; $n = 0
    foreach ($i in PageStrokes $a.id) {
      $d = $i.s.DrawingAttributes; $c = $d.Color; $n++
      [void]$defs.Append("<brush xml:id='b$n'><brushProperty name='width' value='$([Math]::Round($d.Width, 2))' units='px'/><brushProperty name='color' value='#$('{0:x2}{1:x2}{2:x2}' -f $c.R, $c.G, $c.B)'/><brushProperty name='transparency' value='$(255 - $c.A)'/><brushProperty name='ignorePressure' value='$($d.IgnorePressure)'/>$(if ($d.IsHighlighter) { "<brushProperty name='rasterOp' value='maskPen'/>" })</brush>")
      $pts = foreach ($p in $i.s.StylusPoints) { "$([Math]::Round($p.X + $i.dx, 2)) $([Math]::Round($p.Y + $i.dy, 2)) $([Math]::Round($p.PressureFactor, 2))" }
      [void]$body.Append("<trace contextRef='#c' brushRef='#b$n'>$($pts -join ',')</trace>")
    }
    if ($n) { "<ink><definitions><context xml:id='c'><inkSource xml:id='s'><traceFormat><channel name='X' units='px'/><channel name='Y' units='px'/><channel name='F' max='1'/></traceFormat></inkSource></context>$defs</definitions>$body</ink>" }
  }
  'recognize_ink' {
    # Windows' handwriting recognition on the page's ink: InkAnalyzer finds the lines, the recognizer of the asked language reads them.
    Add-Type -AssemblyName System.Runtime.WindowsRuntime, PresentationCore, WindowsBase
    $asTaskT = ([System.WindowsRuntimeSystemExtensions].GetMethods() | ? { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation\`1' })[0]
    function AwaitT($op, [Type]$t) { $k = $asTaskT.MakeGenericMethod($t).Invoke($null, @($op)); $k.Wait(-1) | Out-Null; $k.Result }
    [void][Windows.UI.Input.Inking.InkStrokeContainer, Windows.UI.Input.Inking, ContentType = WindowsRuntime]
    [void][Windows.UI.Input.Inking.Analysis.InkAnalyzer, Windows.UI.Input.Inking, ContentType = WindowsRuntime]
    $rc = New-Object Windows.UI.Input.Inking.InkRecognizerContainer
    $all = @($rc.GetRecognizers())
    if (!$all.Count) { throw 'Windows has no handwriting recognizer installed (Settings, Language, Handwriting).' }
    $rec = $all | ? { $_.Name -match [string]$a.language } | select -First 1
    if (!$rec) { throw ('No Windows handwriting recognizer matches the language. Installed: ' + (($all | % Name) -join '; ')) }
    $rc.SetDefaultRecognizer($rec)
    $b = New-Object Windows.UI.Input.Inking.InkStrokeBuilder
    $an = New-Object Windows.UI.Input.Inking.Analysis.InkAnalyzer
    $strokes = @{}
    foreach ($i in PageStrokes $a.id) {
      $pts = [System.Collections.Generic.List[Windows.Foundation.Point]]::new()
      foreach ($p in $i.s.StylusPoints) { $pts.Add([Windows.Foundation.Point]::new($p.X + $i.dx, $p.Y + $i.dy)) }
      $k = $b.CreateStroke($pts); $strokes[[string]$k.Id] = $k; $an.AddDataForStroke($k)
    }
    if ($strokes.Count) {
      [void](AwaitT ($an.AnalyzeAsync()) ([Windows.UI.Input.Inking.Analysis.InkAnalysisResult]))
      foreach ($line in $an.AnalysisRoot.FindNodes([Windows.UI.Input.Inking.Analysis.InkAnalysisNodeKind]::Line)) {
        $c = New-Object Windows.UI.Input.Inking.InkStrokeContainer
        foreach ($i in $line.GetStrokeIds()) { $c.AddStroke($strokes[[string]$i].Clone()) }
        $res = AwaitT ($rc.RecognizeAsync($c, [Windows.UI.Input.Inking.InkRecognitionTarget]::All)) ([System.Collections.Generic.IReadOnlyList[Windows.UI.Input.Inking.InkRecognitionResult]])
        ($res | % { @($_.GetTextCandidates())[0] }) -join ' '
      }
    }
  }
  'pdf_pages' {
    # Windows' own PDF renderer (WinRT Windows.Data.Pdf); one line per page: width height (pt) base64 PNG.
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $ext = [System.WindowsRuntimeSystemExtensions].GetMethods()
    $asTaskT = ($ext | ? { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation\`1' })[0]
    $asTask = ($ext | ? { $_.Name -eq 'AsTask' -and !$_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
    function AwaitT($op, [Type]$t) { $k = $asTaskT.MakeGenericMethod($t).Invoke($null, @($op)); $k.Wait(-1) | Out-Null; $k.Result }
    [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
    [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
    [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime] | Out-Null
    $f = AwaitT ([Windows.Storage.StorageFile]::GetFileFromPathAsync([string]$a.file)) ([Windows.Storage.StorageFile])
    $doc = AwaitT ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
    for ($i = 0; $i -lt [Math]::Min($doc.PageCount, [int]$a.max); $i++) {
      $p = $doc.GetPage($i)
      $s = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      $o = New-Object Windows.Data.Pdf.PdfPageRenderOptions
      $o.DestinationWidth = [uint32]($p.Size.Width * 1.5)
      $asTask.Invoke($null, @($p.RenderToStreamAsync($s, $o))).Wait(-1) | Out-Null
      $ms = New-Object IO.MemoryStream
      [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($s.GetInputStreamAt(0)).CopyTo($ms)
      '{0:0.#} {1:0.#} {2}' -f ($p.Size.Width * 0.75), ($p.Size.Height * 0.75), [Convert]::ToBase64String($ms.ToArray())
      $p.Dispose()
    }
  }
  default { throw "unknown op $($a.op)" }
}
}
# One request per line (base64 JSON), one answer per line: OK or ER and the base64 text.
$utf8 = [Text.Encoding]::UTF8
while ($null -ne ($line = [Console]::In.ReadLine())) {
  for ($try = 0; ; $try++) {
    try {
      if (!$app) { try { $app = New-Object -ComObject OneNote.Application } catch { throw ('COM_UNAVAILABLE ' + $_.Exception.Message) } }
      $r = 'OK ' + [Convert]::ToBase64String($utf8.GetBytes((@(Invoke-Op ($utf8.GetString([Convert]::FromBase64String($line)) | ConvertFrom-Json)) -join "\n")))
    } catch {
      $m = [string]$_.Exception.Message
      # OneNote was closed since the last call. 800706BA and 80010108: the call never reached it, so it is safe to repeat.
      if ($m -match '800706B[AE]|80010108') { $app = $null; if ($try -eq 0 -and $m -notmatch '800706BE') { continue } }
      $r = 'ER ' + [Convert]::ToBase64String($utf8.GetBytes($m))
    }
    break
  }
  [Console]::Out.WriteLine($r); [Console]::Out.Flush()
}
`;

/** Page XML (base64 images) and ink strokes can be too big for an environment variable (32 kB): they go through a temp file. */
export const comRunner: ComRunner = async (op, args, timeoutMs) => {
  if (op !== "update_page" && op !== "ink_isf") return request(op, args, timeoutMs);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-com-"));
  const file = path.join(dir, "payload");
  try {
    await fs.writeFile(file, op === "update_page" ? String(args.xml) : JSON.stringify(args), "utf8");
    return await request(op, { file }, timeoutMs);
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
};

/** The PowerShell process ends after this time without a call, so that it does not keep OneNote open. */
const IDLE_MS = 5 * 60_000;
let host: ChildProcessWithoutNullStreams | undefined;
let idle: NodeJS.Timeout | undefined;
let queue: Promise<unknown> = Promise.resolve();

function startHost(): ChildProcessWithoutNullStreams {
  // The script is longer than a command line may be, so it is the first line of stdin.
  const loader = ". ([ScriptBlock]::Create([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::In.ReadLine()))))";
  const encoded = Buffer.from(loader, "utf16le").toString("base64");
  const child = spawn(POWERSHELL, ["-NoProfile", "-NonInteractive", "-EncodedCommand", encoded], { windowsHide: true, stdio: "pipe" });
  child.stdout.setEncoding("utf8");
  child.stderr.setEncoding("utf8");
  child.stdin.on("error", () => {}); // a dead process is reported by "close"
  child.stdin.write(`${Buffer.from(SCRIPT).toString("base64")}\n`);
  child.once("close", () => {
    if (host === child) host = undefined;
  });
  return child;
}

/** An idle PowerShell must not keep the server alive; it ends by itself when its stdin closes. */
function keepAlive(child: ChildProcessWithoutNullStreams, on: boolean): void {
  for (const h of [child, child.stdin, child.stdout, child.stderr] as unknown as { ref(): void; unref(): void }[]) on ? h.ref() : h.unref();
}

/** Calls run one after the other: OneNote's COM server handles one at a time anyway. */
const request: ComRunner = (op, args, timeoutMs = 60_000) => {
  if (process.platform !== "win32") return Promise.reject(new ComUnavailableError("The desktop OneNote backend only works on Windows."));
  const next = queue.then(() => send(op, args, timeoutMs));
  queue = next.catch(() => {});
  return next;
};

const send = (op: ComOp, args: Record<string, unknown>, timeoutMs: number) =>
  new Promise<string>((resolve, reject) => {
    clearTimeout(idle);
    const child = (host ??= startHost());
    keepAlive(child, true);
    const out: string[] = [];
    let err = "";
    const finish = (settle: () => void) => {
      clearTimeout(timer);
      child.stdout.off("data", onOut);
      child.stderr.off("data", onErr);
      child.off("error", onError);
      child.off("close", onClose);
      if (host === child) {
        keepAlive(child, false);
        idle = setTimeout(() => child.kill(), IDLE_MS).unref();
      }
      settle();
    };
    const onOut = (d: string) => {
      out.push(d);
      if (!d.includes("\n")) return;
      const [status, data = ""] = out.join("").replace(/^\ufeff/, "").trim().split(" ");
      const text = Buffer.from(data, "base64").toString("utf8");
      finish(() => (status === "OK" ? resolve(text.trim()) : reject(translateComError(text))));
    };
    const onErr = (d: string) => (err += d);
    const onError = (e: Error) => {
      host = undefined;
      finish(() => reject(new ComUnavailableError(`Cannot start powershell.exe: ${e.message}`)));
    };
    const onClose = (code: number | null) => finish(() => reject(translateComError(err || `powershell exited with ${code}`)));
    const timer = setTimeout(() => {
      host = undefined;
      child.kill();
      finish(() => reject(new Error(`OneNote did not answer within ${Math.round(timeoutMs / 1000)} s. It may be busy or showing a dialog; look at the OneNote window, then check the page before you repeat a write.`)));
    }, timeoutMs);
    child.stdout.on("data", onOut);
    child.stderr.on("data", onErr);
    child.once("error", onError);
    child.once("close", onClose);
    child.stdin.write(`${Buffer.from(JSON.stringify({ op, ...args })).toString("base64")}\n`);
  });

/** PowerShell may report errors as CLIXML: keep only the error strings. */
function unClixml(text: string): string {
  if (!text.includes("#< CLIXML")) return text;
  const errs = [...text.matchAll(/<S S="Error">([\s\S]*?)<\/S>/g)].map((m) => m[1]);
  return (errs.length ? errs.join(" ") : text)
    .replace(/_x([0-9A-F]{4})_/gi, (_, h) => String.fromCharCode(parseInt(h, 16)))
    .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
}

export function translateComError(raw: string): Error {
  const text = unClixml(raw);
  if (/COM_UNAVAILABLE|80040154|Class not registered/i.test(text)) {
    return new ComUnavailableError(
      "Desktop OneNote is not available (COM class OneNote.Application is not registered). Install the OneNote " +
        "desktop app (not the Store 'OneNote for Windows 10'), start it once, and set ONENOTE_COM=on.",
    );
  }
  return new Error(`OneNote COM error: ${text.replace(/\s+/g, " ").trim().slice(0, 500)}`);
}
