# Configuration

Settings come from `~/.onenote-mcp/config.json` (written by `configure`). Environment variables
override it. See [.env.example](../.env.example) for the full list.

| Setting | `configure` option | Environment variable | Default |
| --- | --- | --- | --- |
| App (client) ID | `--client-id` | `ONENOTE_CLIENT_ID` | (required) |
| Tenant | `--tenant` | `ONENOTE_TENANT_ID` | `common` |
| Sign-in method | `--auth browser\|device` | `ONENOTE_AUTH_FLOW` | `browser` |
| Permissions | `--scopes` | `ONENOTE_SCOPES` | `Notes.ReadWrite` |
| OneNote location | `--locations` | `ONENOTE_LOCATIONS` | `me` |
| Download folder | `--download-dir` | `ONENOTE_DOWNLOAD_DIR` | `~/Downloads/OneNote MCP` |
| More folders to attach files from, separated by `;` | `--attach-dirs` | `ONENOTE_ATTACH_DIRS` | (only the download folder) |

These have no `configure` option:

| Environment variable | Meaning | Default |
| --- | --- | --- |
| `ONENOTE_COM` | `on` adds the [desktop tools](desktop.md) (Windows) | `off` |
| `ONENOTE_CACHE_DIR` | Folder for settings, tokens, index and versions | `~/.onenote-mcp` |
| `ONENOTE_VERSION_DAYS` | Days that page versions are kept, `0` turns them off | `30` |
| `ONENOTE_AUTO_SYNC` | `off` stops the small index sync in the background | `on` |
| `ONENOTE_NO_BROWSER` | `1` prints the sign-in link instead of opening a browser | |
| `ONENOTE_BROWSER` | Path to Chrome or Edge for PDF, PNG and Mermaid | the installed one |
| `ONENOTE_PANDOC` | Path to pandoc for Word export | pandoc on the `PATH` |
| `ONENOTE_METAFILE` | `off` stops the conversion of EMF/WMF images | `on` |
| `ONENOTE_MAX_IMAGES` | Images per response | `6` |
| `ONENOTE_MAX_IMAGE_PX` | Longest side of a zoomed image | `1568` |
| `ONENOTE_OVERVIEW_IMAGE_PX` | Longest side of images in the page view | `1024` |
| `ONENOTE_INK_TILE_PX` | Longest side of an ink tile | `1568` |
| `ONENOTE_MAX_RESPONSE_IMAGE_BYTES` | Image bytes per response | `700000` |
| `ONENOTE_MAX_UPLOAD_BYTES` | Size of one write request | `3500000` |
| `ONENOTE_CONCURRENCY` | Parallel requests to Graph | `5` |
| `ONENOTE_HOURLY_REQUEST_BUDGET` | Requests per hour before the server stops itself | `400` |
| `ONENOTE_ACCESS_TOKEN` | A ready token; no sign-in | |

## Response size

Image-heavy responses can hit client limits. Claude Code caps MCP output with
`MAX_MCP_OUTPUT_TOKENS` (default 25,000). Raise that, or lower `max_images` or `image_max_px` on the
call. The server keeps each response's images within `ONENOTE_MAX_RESPONSE_IMAGE_BYTES` and says
which images it skipped, so Claude can fetch them one at a time.

## Optional programs

The Graph tools need none of these.

- **PDF/PNG export and Mermaid diagrams:** need Google Chrome (or Edge, or `ONENOTE_BROWSER=<path to browser>`) and the optional
  `playwright-core` package (installed with `npm install`). No browser is downloaded. Without a browser the tools return a clear error.
- **Mermaid diagrams** also need `npm install -g mermaid@12.3.0`, next to a server that was installed with `-g`. The extension for Claude Desktop
  brings it.
- **Word export:** install [pandoc](https://pandoc.org) or set `ONENOTE_PANDOC`.
- **Smart App Control:** the only native dependency is `sharp` (image/ink rendering), pinned exactly. If Smart App Control blocks its
  binary after an update, stay on the pinned version.
