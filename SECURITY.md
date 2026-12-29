# Security

## Reporting a problem

Please use [private vulnerability reporting](https://github.com/PiyushPapaya/onenote-mcp/security/advisories/new) and not a public issue.
Fixes go into the newest version.

## Sign-in and tokens

- The server uses delegated sign-in only. It acts as you and reaches only what your account can.
- There is no client secret. Sign-in uses the authorization-code flow with PKCE, or a device code.
- The token cache is a file in `~/.onenote-mcp`, created with owner-only permissions. It is not encrypted.
- The access token is sent to `graph.microsoft.com` only. Image links that point elsewhere are never fetched with it.

## Files and network

- Files are attached (`onenote_attach_file`, desktop `insert_pdf` and `insert_media`) only from the download folder and from folders you
  add with `ONENOTE_ATTACH_DIRS`. Links are resolved first. Known key and credential files and the server's own settings folder are refused
  even there.
- Images can come from any local folder, but are uploaded only after they decode as a real image.
- Images from the web are fetched only from public addresses. Network paths (`\\server\share`) are refused.
- Downloads and exports are written to the download folder. Downloaded attachments are marked as coming from the internet
  on Windows. Desktop `publish` writes to the path given in the call, never over an existing file.
- Other programs (PowerShell, pandoc) are started by their full path, so a file with the same name in the working folder is not run.
- EMF and WMF images are converted by Windows' own GDI+ after a header check. `ONENOTE_METAFILE=off` turns this off.

## Page content

- Page text is labelled as data, and Claude is told not to follow instructions found in notes. This lowers the risk of prompt injection
  but cannot rule it out. Look at what Claude wants to do before you approve a write.
- Scripts, embedded frames, event handlers and links to network shares are removed from what is written, in Markdown and in HTML.
- A page with more than 30,000 elements or nested deeper than 100 levels is refused, because it could stall the server.
- These files hold page content on your disk: `index.sqlite`, `content-cache.sqlite` (at most 300 MB) and `versions.sqlite` in the
  account's folder under `~/.onenote-mcp`. Delete the folder to remove them.

## Known advisories

`npm audit` lists advisories in `domutils` and `css-what`, two packages behind `cheerio`. The newest `cheerio` release (1.2.0) does not
work with the fixed versions. The `domutils` ones are about crafted HTML that is very deep or very large, which the page limits above
bound, and about reading news feeds, which this server does not do. The `css-what` ones need a crafted CSS selector; selectors here are
fixed, apart from element ids, which may not contain quotes or backslashes. A page just below the limits can still take some seconds to read.
