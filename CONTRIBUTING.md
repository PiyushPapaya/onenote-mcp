# Contributing

## Reporting a bug

Open an issue with the version (`onenote-mcp --version`), your system, the kind of account (personal, work or school) and the
error text. Remove names, page ids and page content first.

## Testing on your computer

Reports from macOS, from work and school accounts and from Claude Desktop help most right now: [docs/testing.md](docs/testing.md).

## Changing code

For a first change, look at the [good first issues](https://github.com/PiyushPapaya/onenote-mcp/labels/good%20first%20issue). [ROADMAP.md](ROADMAP.md) says where this is going.

```bash
npm install
npm test
```

The tests need no Microsoft account. To run part of them, use `npm run build` and then `node --test test/unit/ink-read.test.mjs`.

- [docs/architecture.md](docs/architecture.md) explains the folders.
- Add a test for every fix. If Graph or OneNote behaves in a surprising way, say so in a comment next to the code.
- Try changes to writing on a scratch notebook. OneNote sometimes accepts a page and shows it wrong, so look at it in the app.
- New tools need short descriptions: the whole tool list has to stay below 28 kB.
- Code taken from another project needs a compatible license, an "Origin:" comment and an entry in [NOTICE](NOTICE).

`npm run readme-media` rebuilds the pictures and animations of the README. It needs Chrome or Edge, and ffmpeg. `npm run site` builds the
website into `_site` (its handwriting comes from `node scripts/build-site-ink.mjs`), `npm run icon` the icon files from `docs/images/icon.svg`, and `npm run mcpb` the extension for Claude Desktop.
