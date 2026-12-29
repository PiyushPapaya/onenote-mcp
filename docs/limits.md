# Limits

## Not possible through Microsoft Graph

"Desktop" means `onenote_desktop` with `ONENOTE_COM=on` (Windows, OneNote desktop app).

| What | Workaround |
| --- | --- |
| Write handwriting and drawings | Desktop: `write_ink`, `draw_ink`. Graph copies and restored versions lose ink; desktop `copy_page` keeps it. |
| Page color, rule lines, grid | Desktop: `page_style`. |
| Rename or delete sections, reorder pages, page level, publish | Desktop. Notebooks can only be closed, not deleted. |
| Page version history | Local snapshots before every change (`onenote_versions`). |
| Record audio or video | None; existing files can be embedded (desktop: `insert_media`). |
| Password-protected sections | None. |
| Live co-authoring presence | None. |
| Position of a new page in a section | Desktop: `reorder`. |
| Read `.one` files offline | Desktop: `open_file` opens a copy in OneNote. No reader without OneNote. |

Other behaviour to know: Graph allows about 120 requests/min and 400/h per user (the server throttles itself and fails fast with a
429 message instead of blocking); requests are kept under 3.5 MB (a 4 MB hard cap); copy/move return 501 on personal accounts and
use a manual re-create path that cannot carry ink (the original is then never deleted).

Graph sends no InkML for ink that OneNote holds as written words (`InkWord`, which `write_ink` creates too): it is read from desktop
OneNote when `ONENOTE_COM=on` and the notebook is open there, also on pages that mix it with drawings. OneNote needs about 17 ms per
drawing to hand out ink (11 s for 660 drawings).

Graph's HTML leaves out some equations or cuts them short, although OneNote shows them correctly. With `ONENOTE_COM=on` they are filled
in from desktop OneNote; a formula that OneNote's own export cuts off ends in `[...]`. Without desktop OneNote they are missing.
Graph's import of formulas is just as lossy. The write tools work around what was found; 37 formulas were checked in the desktop app. If a formula looks wrong, `onenote_desktop action=add_text` writes it without Graph.

## OneNote features this server does not reach (checked 2026-12-25)

Compared with the Windows app's menus and with every method of its COM interface. "Possible" means an interface exists.

| Feature | State |
| --- | --- |
| Default template of a section | Only in OneNote's template pane; the COM interface has no setting for it. |
| Moving a page or section with its id, restoring from the recycle bin | Not offered: moving a page through `UpdateHierarchy` crashed OneNote in the check. `copy_page`, then delete, does the same with a new id. |
| Saving a section as `.one` / `.onepkg`, opening `.onepkg` | Not built. Publishing a section as `.one` crashed OneNote in the one check made. Opening `.one` files and OneNote's backups works (`backups`, `open_file`). |
| Linked notes | No interface. Links to pages and paragraphs work (`link`). |
| Merge conflicts | Not shown: no page with a conflict was at hand to see how OneNote reports one. Editors (`paragraphs`) and unread marks (`list`) are shown. |
| Converting ink to text or shapes in place, ink replay, ruler, lasso | No interface. Reading ink and saving a transcript is the replacement. |
| Meeting details, email a page, Outlook tasks | No interface in OneNote; needs mail and calendar access. |
| Loop components, Forms, embedded online video, live Excel/Visio objects | No interface. Links and attached files work. |
| Audio/video recording, transcription, password sections, live presence | No interface. |
| Copilot, translator, spelling, Immersive Reader | No interface; Claude does these on the text it reads. |
| Sharing and permissions, class notebooks | OneDrive and Teams functions, outside the scopes this server asks for. |
| Window functions (dock, full screen, always on top) | Not reachable: OneNote's `Windows` object fails from PowerShell (E_FAIL, type library not registered). |

## Things to expect in daily use

- Lists may show a new page as "(untitled)" for a while: Graph updates a page's title and modified time only minutes after a write.
  A page that another app changed through Graph can look unchanged until its modified time moves.
- EMF and WMF images (pasted from Office) are converted on Windows only; elsewhere they are listed but not shown.
- OneNote's own search did not find handwriting from `write_ink` in our check. Save a transcript and use `onenote_search`.
- Very large libraries can answer with error 10008 when you ask across notebooks. Pass a section or notebook.

## Not verified yet

Most behaviour was checked by hand against a real personal account and OneNote desktop. Still open:

| What | State |
| --- | --- |
| Sign-in with a school or work account | Built and tested against a mock, not yet tried with a real one. |
| An ink-only edit moves `lastModifiedDateTime` | It does not: Graph showed the old time hours later. With `ONENOTE_COM=on` the index also compares the times of desktop OneNote; without it such edits are missed until the page changes otherwise. |
| `recognized_text` on real math notes | Windows reads single words at best and no formulas (three pages checked). Use `onenote_get_page_ink`. |
| Claude Desktop | Starts the server (log of 2026-12-24); no tool call was made from it yet. The extension of 0.9.0 was unpacked and started on Windows outside Claude Desktop, where it answered; installing it by double click is untested. |
| macOS and Linux | The automatic tests pass on both. No one has reported on daily use yet. |
| Graph ids in `onenote_desktop` | Translated through OneNote's web links. Checked on a personal account only. |
