# For coding agents

OneNote MCP is a TypeScript MCP server (stdio, Node.js 22.16 or newer). To *install* it for a user, follow [llms-install.md](llms-install.md) instead.

- Build and test: `npm install`, `npm test`. No account and no network needed. One file: `npm run build && node --test test/unit/names.test.mjs`.
- Where things are: [docs/architecture.md](docs/architecture.md). Rules for changes: [CONTRIBUTING.md](CONTRIBUTING.md).
- Tools live in `src/tools`. Everything a model reads (descriptions, `src/instructions.ts`, error texts) is part of the product: short, plain, and
  saying what to do next. All tool descriptions together stay below 28 kB; `test/unit/tools-list.test.mjs` checks it.
- Parameters called `page_id`, `section_id`, `notebook_id` and so on also take names. `src/onenote/names.ts` does that for every tool.
- A tool that changes something must not guess. A name has to match fully, and what would be lost is refused without a `force` or `confirm`.
- `stdout` belongs to the protocol. Log to `stderr`.
- Never put real page ids, page content, names or tokens into tests, docs or commits.
