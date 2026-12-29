# Install OneNote MCP (instructions for AI agents)

You are setting up OneNote MCP for a user, normally from Claude Code. Do the steps yourself. Ask the user only where it says so, one thing at a
time and without technical words. Do not print tokens, and do not change other MCP servers.

## 1. Check Node.js

`node --version` must be 22.16 or newer. If it is missing or older, tell the user and offer to install it (Windows: `winget install OpenJS.NodeJS.LTS`,
macOS: `brew install node`, or https://nodejs.org).

## 2. Install the server

```bash
npm install -g @piyushpapaya/onenote-mcp
onenote-mcp status
```

If npm says 404, the package is not published yet. Clone https://github.com/PiyushPapaya/onenote-mcp to a folder that stays, run `npm install` and
`npm run build` there, and use `node <folder>/dist/index.js` in place of `onenote-mcp`.

`status` shows whether a client ID and a signed-in account exist already. Skip what is done.

## 3. Get the Application (client) ID

Ask: "Is your OneNote in a personal Microsoft account (Outlook, Hotmail), or in one from work or school?"

Then ask whether they already have a client ID for this. If not, use one of these:

- **`az` is installed:** offer to register the app for them. After a yes, run the two commands in
  https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/docs/register-app.md under "With the Azure CLI". The user signs in in the browser.
- **Otherwise:** read that page and guide the user through "Step by step", a few steps at a time. Wait for them to paste the ID. It looks like
  `12345678-abcd-1234-abcd-1234567890ab`. Never ask for a password or a client secret.

## 4. Run setup

```bash
onenote-mcp setup --client-id <id> --tenant consumers
```

- Work or school account: the tenant ID or domain instead of `consumers`.
- Windows with the OneNote desktop app: ask "May Claude also use the OneNote app on this computer? It is needed to write by hand." If yes, add `--onenote-app`.
- Only one of the two apps: `--for claude-desktop` or `--for claude-code`.

The command opens the browser and waits until the user has signed in, so allow it at least five minutes and tell the user to look at the browser.
It then adds the server to Claude Desktop and to Claude Code. Settings that are there already are kept, with a copy of the old file.

If the sign-in fails, look the `AADSTS` code up in https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/docs/setup.md under
"Troubleshooting sign-in", explain it in plain words, and run setup again.

## 5. Check

`onenote-mcp status` must show the account. Then tell the user:

- to quit Claude Desktop completely (also in the tray or menu bar) and open it again, and to start a new Claude Code session,
- to try "Which notebooks do I have in OneNote?",
- that they can talk normally, for example "Look in my Work notebook and add this to Monday's notes."
