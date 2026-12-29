# Test OneNote MCP on your computer

Thank you for trying this. It takes 20 to 30 minutes. We mainly need reports from three setups: a Mac, a work or school account, and a Windows PC
that has never had this server.

You need a Microsoft account with OneNote and the Claude desktop app with your own Claude account. Node.js is not needed.

**Please use a scratch notebook.** Create a notebook called `MCP test` in OneNote with one section and one page with a few lines of text. If
you can, also write a line on it with a pen or the mouse.

| | Do this | It should |
| --- | --- | --- |
| 1 | [Register your own Microsoft app](register-app.md) and copy the Application (client) ID | end with an ID like `12345678-abcd-...` |
| 2 | Download [onenote-mcp.mcpb](https://github.com/PiyushPapaya/onenote-mcp/releases/latest/download/onenote-mcp.mcpb), double-click it, paste the ID. Work or school: put the tenant ID into **Account** | show OneNote under **Settings → Extensions** |
| 3 | Ask Claude: "Which notebooks do I have in OneNote?" Sign in in the browser, then ask again | list your notebooks |
| 4 | "Read the page in my MCP test notebook." | give the text of the page |
| 5 | "What is written by hand on that page?" | read your handwriting |
| 6 | "Add a to-do to that page: water the plants." Look in OneNote | show a box you can tick, with the rest of the page unchanged |
| 7 | "Make a new page there with a table of three fruits and their colors." | create the page |
| 8 | Windows with the OneNote desktop app only: turn on **Use the OneNote desktop app** in the extension's settings, then "Write hello by hand on that page." | write in pen ink |

If a step fails, write down the error text and go on with the next one if you can. "Need admin approval" with a work or school account is a
useful result too: please report it and stop there. Do not try to get around your organisation's rules.

## Report

Open a [test report](https://github.com/PiyushPapaya/onenote-mcp/issues/new?template=test_report.md). Leave out names, page ids, e-mail addresses
and page content, and look at screenshots before you post them. The log is `mcp-server-OneNote.log` or a similar name in `%APPDATA%\Claude\logs`
or `~/Library/Logs/Claude`; read it before you share it.

## Remove it again

Remove the extension under **Settings → Extensions**, delete the folder `.onenote-mcp` in your home folder, and delete the app registration at
<https://entra.microsoft.com>. You can also withdraw its access at <https://account.live.com/consent/Manage> (personal) or
<https://myapps.microsoft.com> (work or school).
