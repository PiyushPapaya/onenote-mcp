<p align="center"><img src="docs/images/icon.png" width="96" height="96" alt=""></p>
<h1 align="center">OneNote MCP</h1>

<p align="center">
  <b>Claude reads your Microsoft OneNote, handwriting included, and writes back in real ink.</b><br>
  A free, open-source MCP server that runs on your own computer.
</p>

<p align="center">
  <a href="https://github.com/PiyushPapaya/onenote-mcp/actions/workflows/test.yml"><img alt="Tests" src="https://github.com/PiyushPapaya/onenote-mcp/actions/workflows/test.yml/badge.svg"></a>
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-blue"></a>
  <img alt="Node.js 22.16 or newer" src="https://img.shields.io/badge/node-%E2%89%A5%2022.16-339933">
  <a href="https://modelcontextprotocol.io"><img alt="Model Context Protocol" src="https://img.shields.io/badge/MCP-server-7719aa"></a>
  <a href="https://glama.ai/mcp/servers/PiyushPapaya/onenote-mcp"><img alt="OneNote MCP on Glama" src="https://glama.ai/mcp/servers/PiyushPapaya/onenote-mcp/badges/score.svg"></a>
</p>

<p align="center">
  <a href="https://piyushpapaya.github.io/onenote-mcp/">Website</a> ·
  <a href="#quick-start">Quick start</a> ·
  <a href="#what-it-can-do">What it can do</a> ·
  <a href="#how-it-works">How it works</a> ·
  <a href="#other-onenote-servers">Comparison</a> ·
  <a href="#privacy-and-safety">Privacy</a> ·
  <a href="#questions">Questions</a> ·
  <a href="#documentation">Documentation</a>
</p>

![Screen recording: a sentence, a circuit, two formulas and a plot are written into OneNote as pen ink](docs/images/demo-live.gif)

<sub>A screen recording of OneNote on Windows, slowed down 2.4 times ([video](docs/images/demo-live.mp4)). The strokes are sent one after
the other so you can watch; normally each block appears at once. The chat line on top was added.</sub>

A lot of notes end up in OneNote, and few tools can follow them there. Half a page is typed, the rest is a pasted screenshot, a
formula and something scribbled with a pen. This server gives Claude access to all of it. It runs on your own computer, signs in as
you, and speaks the standard [Model Context Protocol](https://modelcontextprotocol.io), so that apps such as Claude Code and the Claude
desktop app can use it.

Once it is set up, say what you want in your own words:

- "Look in my *Work* notebook and add to Monday's notes that Anna takes over the budget."
- "Summarise everything in *Work / Meeting notes* from the last 7 days."
- "What does the error in the second screenshot on that page say?"
- "Read my handwritten page on limits and write it down with proper formulas."
- "Make Anki cards from the *Calculus* section."
- "Draw the phasor diagram for this circuit next to my solution."

You never need ids, tool names or exact spelling. Claude finds the notebook, section and page itself, and asks if two of them could be meant.

## See it work

### It reads your handwriting

Claude looks at the ink, writes it down with LaTeX formulas and saves the text. The next time the
search index is updated, the page can be found by what you wrote on it.

![A handwritten page becomes text with LaTeX formulas and is found by a search](docs/images/demo-read.gif)

### It writes real OneNote pages

Claude writes Markdown, and OneNote gets native equations, tables, diagrams and to-do boxes you can tick.

![Markdown on the left turns into a OneNote page on the right](docs/images/demo-report.gif)

### What ends up in OneNote

Both pages were made by the server and exported from OneNote. The one on the left is pen ink, the one on the right came from Markdown.

| Handwriting and sketches | Page from Markdown |
| --- | --- |
| ![OneNote page with a handwritten sentence, a circuit, formulas and a plot](docs/images/page-handwriting.png) | ![OneNote page with an equation, a table, a flowchart and to-dos](docs/images/page-from-markdown.png) |

<sub>The two animations above are sped-up illustrations. The ink picture, the search hit and the report page in them are real output.
As videos: <a href="docs/images/demo-read.mp4">reading</a>, <a href="docs/images/demo-report.mp4">Markdown</a>.</sub>

## What it can do

The first column does not depend on Windows. The second column needs the OneNote desktop app on Windows and is
off until you [turn it on](docs/desktop.md).

| | On any computer | With OneNote desktop on Windows |
| --- | --- | --- |
| Read | Text, tables, tags, equations, screenshots, handwriting | Equations and ink that Microsoft's API leaves out |
| Search | Full text, tags, transcribed handwriting | Notices pages where only the ink changed |
| Write | Pages from Markdown with formulas, images and Mermaid diagrams; edit text, tables and images | Handwriting (also in your own hand), circuits and plots, text and images at any position |
| Organise | Create, copy, move and delete pages | Rename, reorder, page templates, links to paragraphs |
| Export | Markdown, Word, PDF, PNG, Anki cards | OneNote's own PDF and Word export |
| Undo | A copy of the page before every change | OneNote's own backups |

All 25 tools are described in [docs/tools.md](docs/tools.md).

## Quick start

**1. Register your own Microsoft app.** This is free, takes five to ten minutes, and gives you an ID that lets the server sign in as you.
[Every step is described here](docs/register-app.md).

**2. Install,** in one of three ways.

- **Claude Desktop, by double click.** Download [onenote-mcp.mcpb](https://github.com/PiyushPapaya/onenote-mcp/releases/latest/download/onenote-mcp.mcpb),
  open it, and paste the ID. No terminal, no Node.js. This way is new and needs [testers](docs/testing.md). The [guide](docs/claude-desktop.md) helps if something does not work.

- **One command,** with [Node.js](https://nodejs.org) 22.16 or newer. It asks for the ID, signs you in, and adds the server to Claude Desktop and
  Claude Code.

  ```bash
  npm install -g @piyushpapaya/onenote-mcp
  onenote-mcp setup
  ```

  If npm answers 404, the package is not published yet: [run it from the source](#run-it-from-the-source) until then.

- **Let Claude Code do it.** Paste this into [Claude Code](https://claude.com/claude-code). It also helps with step 1.

  ```text
  Set up OneNote MCP for me, in Claude Desktop and in Claude Code.
  Follow https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/llms-install.md
  ```

**3. Try it.** Restart Claude and ask: "Which notebooks do I have in OneNote?"

On Windows with OneNote installed, say yes to the OneNote desktop app (`setup --onenote-app`) to get the second column of the table above. Other MCP apps
start the server with the command `onenote-mcp`. Single steps, work accounts and team notebooks are in the [setup guide](docs/setup.md).

<a id="run-it-from-the-source"></a>
<details>
<summary>Run it from the source instead</summary>

```bash
git clone https://github.com/PiyushPapaya/onenote-mcp.git
cd onenote-mcp
npm install
npm run build
```

Then use `node <path to the clone>/dist/index.js` wherever `onenote-mcp` stands above, for example `node dist/index.js setup`.

</details>

## How it works

```mermaid
flowchart LR
  C[Claude] <-->|MCP| S[OneNote MCP<br>on your computer]
  S <-->|Microsoft Graph| M[(Your notebooks<br>in OneDrive)]
  S <-.->|Windows, optional| D[OneNote desktop app]
  S <--> L[(Search index<br>and page versions)]
```

Claude calls a tool such as `onenote_get_page`. The server fetches the page from Microsoft, turns it into Markdown and adds the
screenshots as pictures Claude can look at. Pen strokes are drawn as images too, because Claude can read
formulas in them. Windows' own handwriting recognizer could not when we tried it on real maths notes.

Microsoft's API has gaps: it cannot write ink, rename a section or search inside pages. The server fills the first two through the
OneNote desktop app, and the last one with a search index on your disk. The [architecture notes](docs/architecture.md) have the details.

## Privacy and safety

- There is no server in between. Requests go from your computer to Microsoft, and what Claude reads goes to Claude like the rest of
  your conversation.
- It can only reach what your own account can. No password or client secret is stored, only Microsoft's sign-in token.
- The index, page versions and transcripts stay in `~/.onenote-mcp`. Delete that folder and they are gone.
- Before it changes or deletes a page, the server saves a copy, which can be restored as a new page. Through Microsoft's API a
  restored page has no ink. Deleting a page needs an explicit confirmation.

[SECURITY.md](SECURITY.md) lists the safeguards and how to report a problem.

## Good to know

- Microsoft allows about 400 OneNote requests an hour. Normal use stays below that, but the first index of a library with more than a
  thousand pages takes several hours. It continues where it stopped.
- It is developed and used on Windows with Claude Code. On macOS and Linux only the automatic tests have run; nobody has reported on daily use.
- Claude Desktop starts the server, but a full round of tests there is still open, and so is the double-click extension.
- Password-protected sections cannot be read.
- It has been checked by hand with a personal account. Work and school accounts are built in and tested against a simulated API only,
  so reports are very welcome: [how to test](docs/testing.md), 20 to 30 minutes.

The full list is in [docs/limits.md](docs/limits.md).

## Other OneNote servers

There are several, and for some needs another one fits better. This table comes from reading their documentation and code on 29 December 2026; we did
not run them. [Tell us](https://github.com/PiyushPapaya/onenote-mcp/issues) if something is wrong or out of date.

| | OneNote MCP (this one) | [Softeria/<br>ms-365-mcp-server](https://github.com/Softeria/ms-365-mcp-server) | [Peteroooooooo/<br>local-onenote-mcp](https://github.com/Peteroooooooo/local-onenote-mcp) | [jacob-hartmann/<br>onenote-mcp](https://github.com/jacob-hartmann/onenote-mcp) | [20001602056/<br>onenote-mcp](https://github.com/20001602056/onenote-mcp) |
| --- | --- | --- | --- | --- | --- |
| Shows handwriting to the AI | Yes, on any system | No | Yes, as a picture of the page | No | No |
| Writes handwriting as real ink | Yes, on Windows: text, formulas, circuits, plots | No | No tool for it | No | No |
| Finds handwriting by search | Yes, once transcribed | No | Not as a feature | No | No |
| Searches inside pages | Yes, local index | No OneNote tool for it | Yes, local index | Titles only | Yes, local index |
| Own Microsoft app needed | Yes | No | No | Yes, with a client secret | No |
| Runs on | Windows, macOS, Linux; ink writing on Windows | Windows, macOS, Linux | Windows with OneNote desktop | Windows, macOS, Linux | Windows, macOS, Linux |
| Also covers | | Mail, calendar, files, Teams and more | | | |

Take this one if you write with a pen, or want Claude to. Take Softeria's if you want all of Microsoft 365, and local-onenote-mcp if you are
on Windows and do not want to sign in anywhere.

## Questions

**Is there an official OneNote MCP server from Microsoft?** We know of none as of December 2026. This one is independent and uses
Microsoft Graph, Microsoft's official API, with your own account.

**Can Claude read handwriting in OneNote?** Yes. The server draws the pen strokes as an image, and Claude reads it, formulas included.

**Can Claude write handwriting into OneNote?** Yes, on Windows with the OneNote desktop app. It is real ink that you can select, erase
and edit.

**Does it work with other AI apps than Claude?** It speaks standard MCP over stdio, so any MCP client can start it. It has been used with
Claude Code. Screenshots and ink need a model that can see images.

**What if I do not want to register an app with Microsoft?** Then
[Softeria/ms-365-mcp-server](https://github.com/Softeria/ms-365-mcp-server), which signs in without your own registration, or
[Peteroooooooo/local-onenote-mcp](https://github.com/Peteroooooooo/local-onenote-mcp), which uses OneNote desktop only, may suit you better.

## Documentation

| | |
| --- | --- |
| [Register your Microsoft app](docs/register-app.md) | Step by step, for personal, work and school accounts |
| [Claude Desktop](docs/claude-desktop.md) | Three ways to install, how to talk to it, what to do if it does not work |
| [Setup](docs/setup.md) | Claude Code, company accounts, team notebooks, sign-in errors |
| [Tools](docs/tools.md) | Every tool, names instead of ids, reading, writing content, the search index, ready-made prompts |
| [OneNote desktop](docs/desktop.md) | Handwriting, sketches, templates and the rest of the Windows features |
| [Configuration](docs/configuration.md) | Settings and environment variables |
| [Limits](docs/limits.md) | What does not work, and why |
| [Testing](docs/testing.md) | Try it on your computer and tell us how it went |
| [Architecture](docs/architecture.md) | How the code is organised |
| [Roadmap](ROADMAP.md) | What comes next |
| [Changelog](CHANGELOG.md) | What changed in each version |
| [For AI agents](llms-install.md) | Instructions with which an agent installs the server for you |

## Contributing

Bug reports and pull requests are welcome. `npm test` runs without a Microsoft account; [CONTRIBUTING.md](CONTRIBUTING.md) has the rest.

## Credits and license

[MIT](LICENSE) © PiyushPapaya. The project started from [joshmaster2165/onenote-mcp](https://github.com/joshmaster2165/onenote-mcp), and
the ink reader follows [dovrosenberg/onenote-mcp](https://github.com/dovrosenberg/onenote-mcp). [NOTICE](NOTICE) names everyone whose work is in here.

This is an independent project and is not affiliated with Microsoft or Anthropic.
