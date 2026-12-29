# Claude Desktop

Claude Desktop is the Claude app for Windows and macOS. With OneNote MCP it can open your notebooks in a normal chat.

## Install

First [register your own Microsoft app](register-app.md). You need its Application (client) ID. Then take one of these three ways.

### The extension (no terminal)

This way is new. If it fails or works for you, a short [test report](testing.md) helps.

1. Download [onenote-mcp.mcpb](https://github.com/PiyushPapaya/onenote-mcp/releases/latest/download/onenote-mcp.mcpb).
2. Double-click it. If nothing happens, open **Settings → Extensions → Advanced settings → Install Extension…** in Claude and choose the file.
3. Paste the Application (client) ID. Leave **Account** at `consumers` for a personal account; for work or school enter the tenant ID.
   On Windows with OneNote installed, you can turn on **Use the OneNote desktop app** to let Claude write by hand.
4. Ask: "Which notebooks do I have in OneNote?" The first time, a Microsoft page opens in your browser. Sign in, agree, and ask again.

You do not need Node.js for this, because Claude Desktop brings its own.

### Let Claude Code do it

If you have [Claude Code](https://claude.com/claude-code), paste this into it:

> Set up OneNote MCP for me, in Claude Desktop and in Claude Code. Follow
> https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/llms-install.md

Claude Code installs the server, walks you through the Microsoft registration, and enters the server into both apps.

### One command

With [Node.js](https://nodejs.org) 22.16 or newer:

```bash
npm install -g @piyushpapaya/onenote-mcp
onenote-mcp setup
```

`setup` asks for the ID, opens the Microsoft sign-in, and adds the server to Claude Desktop and Claude Code. Your other servers stay, and the old
file is kept next to the new one as `claude_desktop_config.before-onenote.json`. Then quit Claude completely, also in the tray or menu bar, and
open it again.

## How to talk to it

Say what you want, as you would to a person who has your notebooks open. You never need ids, tool names or exact spelling.

| You say | What happens |
| --- | --- |
| "Look in my Work notebook and add to Monday's notes that Anna takes over the budget." | Finds the page, adds the line at the end |
| "Note down: call the dentist, as a to-do." | Adds a to-do box to a page that fits, or asks where to put it |
| "What did I write about filters last week?" | Searches, reads the pages, answers with the page names |
| "Make a page in Ideas with a table of these three offers." | Creates the page and says where it is |
| "Read my handwritten page on limits and type it up underneath." | Reads the ink, appends text with real formulas |

If two pages have the same name, Claude asks which one you mean. For changes, a page name has to match fully; when Claude only reads, part of the
name is enough. Before every change, a copy of the page is saved, so you can say "undo that" and get the old version back as a new page.

Claude Desktop asks for permission before it uses a tool. For reading, you can choose to always allow it.

**A tip for daily use:** in a Claude project, write one line into the instructions, for example "My journal is in *Personal / Journal*, one page
per day." Then "add to my journal" is enough.

## Add it by hand

Open **Settings → Developer → Edit Config**. The file is `claude_desktop_config.json`, in `%APPDATA%\Claude` on Windows and in
`~/Library/Application Support/Claude` on macOS. Add the server next to the ones you have:

```json
{
  "mcpServers": {
    "onenote": {
      "command": "C:\\Program Files\\nodejs\\node.exe",
      "args": ["C:\\Users\\you\\AppData\\Roaming\\npm\\node_modules\\@piyushpapaya\\onenote-mcp\\dist\\index.js"],
      "env": { "ONENOTE_COM": "on" }
    }
  }
}
```

`npm root -g` prints the folder that `@piyushpapaya` is in. Use full paths, because the app does not know the `PATH` of your terminal. Leave out
`env` if you do not use the OneNote desktop app.

## If it does not work

| Problem | Do this |
| --- | --- |
| Claude says it has no access to OneNote | Quit Claude completely and open it again. Then look in **Settings → Developer** (or **Extensions**) whether `onenote` is running |
| `onenote` shows an error there | Look at `mcp-server-onenote.log` in `%APPDATA%\Claude\logs` or `~/Library/Logs/Claude` |
| The sign-in page does not open | Ask Claude: "Sign in to OneNote with a code instead." This needs **Allow public client flows** in your app registration |
| The first answer takes long | Microsoft needs a few seconds for each request. Later answers are quicker, since pages are kept on your disk |
