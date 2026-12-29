# Architecture

A TypeScript program for Node.js that speaks MCP over stdio. `tsc` compiles `src` to `dist`; there is no bundler.

## Folders

| Folder | What is in it |
| --- | --- |
| `src/index.ts`, `setup.ts`, `config.ts`, `storage.ts` | Command line, `setup` for Claude Desktop and Claude Code, settings, the folder of each account |
| `src/instructions.ts`, `icon.ts` | What the server tells every AI app about itself |
| `src/auth` | Microsoft sign-in (browser or device code) and explanations for its error codes |
| `src/graph` | HTTP client for Microsoft Graph: retries, request budget, own/group/SharePoint locations, multipart |
| `src/onenote` | Notebooks, sections and pages on top of Graph, with memory and disk caches; `names.ts` finds them by name |
| `src/content` | OneNote HTML to Markdown and back, formulas, outgoing images and files |
| `src/ink` | Pen strokes: reading InkML, drawing tiles, handwriting fonts, formula layout, sketches |
| `src/images` | Scaling, cropping, editing, clipboard and screenshots, EMF/WMF |
| `src/search` | SQLite full-text index, its incremental sync, and `live.ts`, which updates it on reads and writes |
| `src/render` | PDF, PNG, Word and Mermaid through an installed Chrome or Edge |
| `src/com` | OneNote desktop through a PowerShell process |
| `src/versions` | Page copies taken before a change |
| `src/tools`, `prompts.ts` | The MCP tools and prompts; thin wrappers over the folders above |

## Reading a page

1. A name is turned into an id: from the index, else from Graph. The list of notebooks is loaded when the server starts and kept for half an hour.
2. Graph is asked for the page's metadata and, at the same time, for HTML and ink in one request (`includeInkML=true`). Metadata from a list of the
   last minute is used again. HTML that has not changed comes from the disk cache.
3. The HTML becomes Markdown in visual reading order. Images are marked `[Image N]`.
4. Ink with a saved transcript is returned as text. Otherwise the strokes are drawn as PNG tiles.
5. Images and tiles share one byte budget per response, so a page full of screenshots does not break the client.
6. With OneNote desktop on, equations and ink that Graph left out are filled in from there.

## Writing a page

1. Markdown becomes the HTML subset OneNote accepts; raw HTML is sanitised. Mermaid blocks are drawn as images.
2. LaTeX becomes MathML and is split where OneNote's import would cut it off.
3. Images are loaded, checked and shrunk until the request fits; the rest follows in further requests.
4. A copy of the page goes to `versions.sqlite`. If that fails, nothing is written.
5. Only the changed elements are sent. Replacing a whole body is refused while the page has ink or images that would be lost.

## Decisions worth knowing

- Writes are repeated only after 429 (throttled) and for a page created seconds ago. After a timeout or a 5xx answer the write may have
  happened, so the server says that instead of creating a second page.
- The request count is stored on disk, because Microsoft counts per user and not per process.
- An ink-only edit does not change a page's modified time in Graph. Transcripts are therefore tied to a hash of the strokes.
- SQLite is the one built into Node.js (`node:sqlite`). `sharp` is the only native dependency.
- The description of all tools together stays below 28 kB, since every client loads it into the conversation. A test checks this.
- `stdout` carries the protocol only. Logs go to `stderr`.

## The extension for Claude Desktop

`scripts/build-mcpb.mjs` packs the built server, its dependencies and `sharp` for Windows and macOS into `onenote-mcp.mcpb`. The release workflow
attaches the file to the GitHub release. It runs on the Node.js inside Claude Desktop.

## Tests

`npm test` builds the server and runs unit tests and an end-to-end suite that starts the real server against a local imitation of
Microsoft Graph. No test needs an account or the network. Tests for PDF export and EMF conversion are skipped where Chrome or Windows
is missing.
