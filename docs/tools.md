# Tools

| Tool | What it does |
| --- | --- |
| `onenote_account` | `action`: status, sign_in, sign_out, list, select |
| `onenote_list_notebooks` / `_sections` / `_pages` | Browse every configured location; pages support `recent` and `include_preview` |
| `onenote_search` / `onenote_sync_index` | Local full-text index; `tag` filter; `action=list_tags`, `list_untranscribed` (handwriting without a transcript) |
| `onenote_get_page` | `mode`: text, images, full; `format=html_with_ids` for edits; ink tiles and cached transcripts |
| `onenote_get_page_image` / `onenote_get_page_ink` / `onenote_save_ink_transcript` | One image, ink tiles, store a transcript |
| `onenote_collect_pages` / `onenote_download_resources` | Reports and local copies |
| `onenote_create_page` / `onenote_update_page` / `onenote_edit_table` / `onenote_attach_file` | Write (Markdown with math, tags, Mermaid). `if_exists=append` adds to a page with the same title. Table cells take bold, links and math. Files are attached from [allowed folders](configuration.md) only. |
| `onenote_insert_image` | Insert an image before/after any element, replace, resize or edit it (crop, rotate, flip, grayscale, brightness, contrast); sources: file, https, `clipboard`, `screenshot`, another page's image (free x/y placement: `onenote_desktop action=insert_image`) |
| `onenote_create_section` | `kind`: section, section_group, notebook |
| `onenote_delete_page` | Needs `confirm` |
| `onenote_copy_move` | `action`: copy, move, move_all, status; falls back to a manual path where Graph returns 501 |
| `onenote_export` | md, docx, pdf, png (a section becomes one PDF) |
| `onenote_versions` | `action`: list, read, restore (as a new page), snapshot; on by default (`ONENOTE_VERSION_DAYS`) |
| `onenote_flashcards` | Saves cards as a file for Anki (File > Import) in the download folder, with formulas for MathJax |
| `onenote_templates` | Only with `ONENOTE_COM=on`: OneNote's page templates (your own and the built-in ones): list, create a page from one, save a page as one, delete |
| `onenote_desktop` | Only with `ONENOTE_COM=on` (see [Desktop OneNote](desktop.md)): hierarchy actions plus handwriting (also your own), sketches, drawings, positioned text with tags and math, page style, media and PDF printouts |

## Names instead of ids

You can ask in your own words, and Claude does not have to look up ids first. Every parameter for a notebook, section or page takes its name:

- `Monday`, `Meeting notes / Monday` or `Work / Meeting notes / Monday`. `>` works like `/`, and a title may contain a slash itself.
- Upper and lower case, accents, punctuation and emoji do not matter.
- Tools that only read also accept part of a name and small typing errors, as long as only one thing fits.
- Tools that change something need the full name. Before a change, a title from the search index is checked against OneNote.
- If nothing or more than one thing fits, nothing happens. The answer lists the closest ones with their place, and Claude picks the one you clearly
  meant or asks you.

Without a search index, a page is found quickest with its section, since Microsoft refuses to look for titles across large accounts.

## Reading a page

`onenote_get_page` returns the page as Markdown in the order you see it.

| You want | Use |
| --- | --- |
| Text and screenshots | `onenote_get_page` (the default, `mode=images`) |
| Only the text, quickly | `mode=text` |
| Handwriting, too | `mode=full`: the saved transcript, or the strokes as pictures that Claude reads |
| A small detail in a screenshot | `onenote_get_page_image` with a `region` |
| Text, pictures and ink where they are on the page | `onenote_get_page_ink` with `layout=positioned` (needs Chrome or Edge) |
| Many pages at once, for a summary | `onenote_collect_pages` with a section, a date or a part of the title |
| The latest pages | `onenote_list_pages` with `recent=true` |
| The files attached to a page | `onenote_download_resources` |

Long pages come in parts; the answer says how to get the next one. A page that has not changed is read from your disk, so it takes one short request
instead of a full download.

## Writing content

`content` is markdown by default. Headings, bold, italic, strikethrough, links, bullet and numbered
lists, task lists (these become OneNote to-do checkboxes), tables, code blocks and quotes are
converted to HTML that OneNote accepts. OneNote keeps tags only on paragraphs, so a task list item
becomes a paragraph with a checkbox. `$...$` and `$$...$$` become OneNote equations. OneNote's import loses parts of longer
formulas, so they are sent in pieces that OneNote joins again. Images can come from:

- a local file: `![Latency chart](/Users/me/Desktop/latency.png)`. Wrap paths that contain spaces
  in angle brackets: `![x](</Users/me/My Shots/a.png>)`
- another OneNote page: `![Dashboard](onenote-image://PAGE_ID/2)` copies image 2 from that page
- the web: `![Logo](https://example.com/logo.png)`, for new pages only

Images wider than 960 px are shown at 960 px on the page, and the full-resolution file is kept.

## Search index

Graph cannot search page text, and on accounts with many sections it refuses title queries across
everything (error 20266). Full-text search therefore uses a local SQLite index per account
(`~/.onenote-mcp/accounts/<id>/index.sqlite`), built by `onenote_sync_index`:

- Each call fetches up to `max_pages` changed pages and stops after about 40 seconds, so it never runs into a client timeout.
  Call it again until it reports `0 remaining` and no sections left; progress is kept between calls.
- Microsoft allows about **400 OneNote requests per hour** per user and app, and throttles bursts (HTTP 429). The server keeps its own
  count across restarts and stops a sync before the limit or at the first 429. Indexing a library of 1,000+ pages therefore takes
  several hours the first time; later syncs only re-read changed pages and are cheap.
- Graph does not notice edits that only change ink. With `ONENOTE_COM=on` the sync also compares the page times of desktop OneNote.
- Handwriting becomes searchable once Claude has transcribed it (`onenote_get_page_ink`, then `onenote_save_ink_transcript`; with `write_to_page` the formulas become real equations).
- After the first sync the index mostly keeps itself fresh: pages are indexed when they are read or created, and every half hour a small sync
  runs in the background with at most half of the hourly requests. It does not start desktop OneNote and never opens a sign-in window.
  Call `onenote_sync_index` for everything at once. `ONENOTE_AUTO_SYNC=off` turns the background sync off.
- Pages with all words come first, then pages that hold them inside longer words ("werte" in "Grenzwerte"). If there are none, pages with
  some of the words are listed.
- Without an index, `onenote_search` falls back to Graph's title filter and a scan of recently modified pages.

## Prompts

| Prompt | What it does |
| --- | --- |
| `onenote_report` | Builds a report from a notebook or section |
| `onenote_extract_screenshots` | Writes out the text and tables in a page's screenshots |
| `onenote_transcribe_handwriting` | Reads handwritten pages with formulas as LaTeX and saves searchable transcripts; `scope=pending` takes the pages that have none; `check=yes` also lists mistakes in the notes |
| `onenote_journal` | Writes what you tell about your day into the journal page of that day |
| `onenote_study` | Makes Anki cards, a formula sheet or practice questions from your notes, or compares them with the lecture script |
