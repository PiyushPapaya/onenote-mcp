# OneNote desktop (Windows)

Microsoft's web API cannot write ink, rename sections or place things freely on a page. The OneNote desktop app can, and this
server can drive it.

## Turn it on

1. Install the OneNote *desktop* app (not the one from the Microsoft Store) and start it once.
2. Set `ONENOTE_COM=on`, for example with `claude mcp add onenote --scope user -e ONENOTE_COM=on -- onenote-mcp`.

Two more tools appear: `onenote_desktop` and `onenote_templates`. Nothing else is installed. The server talks to OneNote through one
Windows PowerShell process. It starts with the first call (about 2 s) and ends after 5 minutes without one.

`onenote_desktop` takes an `action`. Pages and sections are named by the ids from `action=list` or by the ids of the other tools.
Positions and sizes are in points from the page's top-left corner. Delete and merge need `confirm=true`.

## Handwriting and drawing

| Action | What it does |
| --- | --- |
| `write_ink` | Writes text as pen strokes. `hand` is casual, print, cursive or own. `$...$` LaTeX becomes a handwritten formula: fractions, roots, sums, integrals, matrices and more. Latin letters with accents, Greek letters, digits and common signs work; other characters are refused by name. On ruled pages use the `line_spacing` of `page_style`. |
| `learn_hand` | Teaches `write_ink` your own handwriting. Give it a page of your notes. It returns numbered sheets of single letters, Claude reads them and passes `labels`, and `hand: "own"` works. Letters it has not seen come from `casual`. They are kept in `hand.json` in the settings folder; `confirm=true` forgets the old ones. |
| `sketch` | Draws function graphs, phasor diagrams with true angles and lengths, and simple circuits. Without `spec` it explains the format. |
| `draw_ink` | Draws free strokes. |
| `recognized_text` | Reads handwriting with Windows' recognizer (`language`, default `de`, must be installed in Windows) and text in images. It reads words, not formulas. For maths use `onenote_get_page_ink`, where Claude looks at the ink itself. |

## Page content

| Action | What it does |
| --- | --- |
| `add_text` | A text block at x/y with optional width, note tag, font size, highlight and color. `$...$` becomes a native equation. |
| `insert_image`, `insert_media`, `insert_pdf` | An image at x/y; an audio or video file with OneNote's player; a PDF with a printout of each page (up to 30). Media and PDFs must lie in an [allowed folder](configuration.md). |
| `objects`, `move_object`, `delete_object` | List the text, ink and image blocks of a page, move or resize one, remove one. |
| `page_style` | Page color (OneNote does not print it), ruled or grid lines, paper size, landscape. |

## Notebooks, sections and pages

| Action | What it does |
| --- | --- |
| `list`, `current`, `open` | The notebook tree, the page OneNote shows right now, and showing another one. |
| `create`, `rename`, `reorder`, `set_level`, `set_color` | Create a page, section, section group or local notebook; order, indent and color them. Renaming a notebook changes the name shown. |
| `copy_page` | A full copy of a page in another section, with ink, layout and files. |
| `merge_sections` | Copies all pages into another section. The source keeps its pages; delete it yourself after checking. |
| `delete`, `close_notebook` | Delete moves to the recycle bin. Notebooks can only be closed; their files stay. |
| `link`, `paragraphs` | The `onenote:` link of a page, section or paragraph; paragraph ids with last editor and time. |
| `backups`, `open_file` | OneNote's automatic backups, newest first. `open_file` opens a backup, a `.one` file or a folder of them as a copy, so the original never changes. To restore a page, `copy_page` it into a section, then `close_notebook`. |
| `publish` | OneNote's own export to PDF, XPS, Word or MHT. The path must end in the format's extension. |

Cloud sections with a comma in their name are listed with OneNote's file-name escape `^J`.

## Page templates

`onenote_templates` uses OneNote's own templates. What you save here appears under Insert > Page Templates > My Templates, and
templates made there work here. Text like `{{subject}}` in a template is a placeholder that `create` fills from `values`; `{{date}}`,
`{{time}}` and `{{title}}` fill themselves.

While it works, OneNote briefly lists a notebook called "Templates" or "Stationery", and the first call takes about 10 s. A section's
default template can only be set in OneNote itself.
