# Changelog

## Unreleased

- Updated the Microsoft sign-in library, the MCP SDK, the XML and Markdown parsers, and Playwright.

## 0.10.0 (2026-12-30)

**Security**

- Cheerio, which reads the HTML of pages, is now part of the package, with domutils 4.1.2 and css-what 8.1.0. The versions that Cheerio asks for have
  known vulnerabilities, for example with deeply nested pages. `npm audit` finds nothing in an installed package any more.

**Installing**

- Mermaid is no longer installed with the server: it brought more than 100 packages that most people never use. For Mermaid diagrams, run
  `npm install -g mermaid@12.3.0`. The extension for Claude Desktop still brings it.

## 0.9.0 (2026-12-29)

**Everyday language**

- Every tool takes the names of notebooks, sections and pages instead of ids: "Work / Meeting notes / Monday", or just the title. If nothing or more
  than one thing fits, the answer lists the closest ones, so that Claude can choose or ask. Tools that change something need the full name.
- New instructions for the AI app: work out the place alone, ask only when it is unclear, answer without ids and technical terms.

**Installing**

- `onenote-mcp setup` saves the settings, signs in, and adds the server to Claude Desktop and Claude Code. Other servers in the file stay.
- An extension for Claude Desktop, `onenote-mcp.mcpb`, that is installed by a double click and brings everything it needs.
- `llms-install.md`: instructions with which Claude Code sets everything up. New guides for the app registration and for Claude Desktop.
- An icon and a display name, for apps that show them.

**Faster**

- Reading a page after listing it takes about 2 seconds instead of 6 to 8, because metadata is not asked for twice. Otherwise metadata and content are
  loaded at the same time. The list of notebooks is loaded when the server starts.

**Changed tools**

- `onenote_copy` and `onenote_move_page` are now `onenote_copy_move` (`action`: copy, move, move_all, status).
- `onenote_create_notebook` is now `onenote_create_section` with `kind=notebook`.

**Search**

- The index stays fresh without `onenote_sync_index`: pages are indexed when they are read or created, changed pages are read again by the
  next sync, and a small sync runs in the background. `ONENOTE_AUTO_SYNC=off` turns the background sync off. The first sync is still yours to start.
- Finds parts of words ("werte" in "Grenzwerte", "grenzwert satz" in "Grenzwertsatz"), and pages with some of the words if none has all.
- The snippet shows the match, not the start of the page, when the page text contains square brackets.
- `action=list_untranscribed` lists handwritten pages without a transcript; the prompt `onenote_transcribe_handwriting` takes `pending`.

**Writing**

- `onenote_create_page` with `if_exists=append` adds to the page with the same title instead of creating a second one. New prompt `onenote_journal`.
- Table cells take bold, links and formulas, and `set_cell` changes several cells in one call.

**Server**

- Cancelling a tool call stops its requests to Microsoft. A write that is already on its way is left to finish.
- The limit per minute is shared between all running servers, like the one per hour.
- `--version` is read from `package.json`.

- The server moved from `onenote-mcp-ultimate/` to the top of the repository. Change the path in your Claude settings to
  `<your clone>/dist/index.js`.
- Files can be attached only from the download folder. Allow more folders with `ONENOTE_ATTACH_DIRS` or `configure --attach-dirs`.
- Node.js 22.16 or newer is needed: older versions lack the full-text search that the index uses.
- PowerShell and pandoc are started by their full path, never from the working folder.
- Markdown goes through the same HTML cleaning as raw HTML; links to network shares are dropped.
- Pages that are nested too deeply or have too many elements are refused, and redirects to plain HTTP are not followed.
- `parse5` updated to a version without known advisories.
- New README with a screen recording, and a website; the manual is split into guides in `docs/`.

## 0.8.0 (2026-12-25)

- Links to pages, sections and paragraphs; last editor of a paragraph; unread marks.
- OneNote's backups and `.one` files can be opened as a copy.

## 0.7.0 (2026-12-25)

- Page templates, your own handwriting for `write_ink`, sketches of plots, phasors and circuits.
- Anki cards and study prompts.
- Equations and ink that Graph leaves out are read from OneNote desktop.
- Formulas survive Graph's import and export in many more cases.

## 0.6.0 (2026-12-23)

- `write_ink` writes Greek letters and LaTeX formulas by hand.
- HTML in a saved transcript stays text when it is written to a page.

## 0.5.0 (2026-12-23)

- Text as real handwriting, free drawing, page style, text and images at any position, media files and PDF printouts.
- Images can be inserted at any place in a page and edited there.

## 0.4.0 (2026-12-17)

- First version checked against a real account. Page versions, disk cache, positioned rendering of ink.
