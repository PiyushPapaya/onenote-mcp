# Setup

The short way is `onenote-mcp setup`, which does everything on this page in one go. For the Claude app with a double click instead of a terminal,
see [Claude Desktop](claude-desktop.md). To have Claude Code do it for you, paste this into it:

> Set up OneNote MCP for me, in Claude Desktop and in Claude Code. Follow
> https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/llms-install.md

You need Node.js 22.16 or newer and a Microsoft account.

## 1. Register an app in Microsoft Entra

This is free and gives you the **Application (client) ID**. [Register your own Microsoft app](register-app.md) shows every step. In many companies
only IT can do it; see [Company accounts](#company-accounts) for a request you can send them.

## Which account type?

- **Personal (Outlook, Hotmail):** register the app with *any organizational directory and personal Microsoft accounts* and sign in
  with `--tenant consumers`. The scope `Notes.ReadWrite` is enough.
- **School or university:** the organisation may not let you approve an app yourself (error AADSTS65001, 90094 or 90095, or a page that
  says "admin approval required"). Ask your IT department for consent, or skip Graph for that account and use
  [desktop OneNote](desktop.md), which needs no app registration.
- **Two accounts:** call `onenote_account` with `action=sign_in`, `tenant_id` and `client_id` for the second one, then
  `action=select` to switch. Each account has its own folder under `~/.onenote-mcp/accounts/`.

## 2. Configure and sign in

Install the server:

```bash
npm install -g @piyushpapaya/onenote-mcp
```

To run it from the source instead, use `npm install && npm run build` in the project folder and write `node dist/index.js` wherever
`onenote-mcp` stands below.

Then let `setup` do the rest. It asks for the ID, opens the Microsoft sign-in, and adds the server to Claude Desktop and Claude Code:

```bash
onenote-mcp setup
```

To answer everything in advance: `onenote-mcp setup --client-id <application-client-id> --tenant consumers --onenote-app`. The last option is for
Windows with the OneNote desktop app. `--for claude-code` or `--for claude-desktop` limits it to one app.

### The same in single steps

Save the app details:

```bash
onenote-mcp configure --client-id <application-client-id> --tenant <directory-tenant-id> --scopes Notes.ReadWrite.All
```

This writes `~/.onenote-mcp/config.json`, which is readable only by you. You can use your company
domain, such as `contoso.com`, instead of the tenant ID. Personal accounts use `--tenant consumers`.

```bash
onenote-mcp login
```

A browser window opens. Sign in and approve the permissions. The token is
cached in `~/.onenote-mcp/accounts/<id>/msal-cache.json` and refreshes automatically. You can skip this step: the
first OneNote request in Claude opens the same browser sign-in.

If your computer can't open a browser, use device-code sign-in instead. It shows a code to enter at
<https://microsoft.com/devicelogin> on any device:

```bash
onenote-mcp login --device
```

Check your setup at any time:

```bash
onenote-mcp status
```

## 3. Add it to Claude

`onenote-mcp setup` has done this already. By hand:

**Claude Code and the Code tab of the Claude app:**

```bash
claude mcp add onenote --scope user -- onenote-mcp
```

On Windows with the OneNote desktop app, put `-e ONENOTE_COM=on` before the `--`.

**Chats in the Claude app:** see [Claude Desktop](claude-desktop.md#add-it-by-hand). The app details are in the settings file, so the entry needs no
secrets. There is also an [example file](../examples/claude_desktop_config.json).

## Company accounts

### What to ask IT for

If you can't register apps yourself, send your IT or Microsoft 365 admin something like this:

> Please create an app registration for a local OneNote tool I use with Claude:
> - Supported account types: this organization only
> - Redirect URI: Public client/native (mobile & desktop), `http://localhost`
> - Allow public client flows: Yes
> - Microsoft Graph delegated permission: `Notes.ReadWrite.All` (or `Notes.ReadWrite`), with admin
>   consent if our tenant requires it
> - No client secret or certificate is needed. It signs in as me and can reach only what I can.
>
> Please send me the Application (client) ID and Directory (tenant) ID.

### Notebooks in Teams or SharePoint

By default the server reads notebooks in your own OneDrive (`me/onenote`). Team notebooks live in
a SharePoint site or a Microsoft 365 group, so you point the server at that location:

```bash
onenote-mcp configure --locations "sites/<site-id>"
```

To find the IDs, sign in to [Graph Explorer](https://developer.microsoft.com/graph/graph-explorer)
with your work account and run one of these:

- `GET https://graph.microsoft.com/v1.0/me/joinedTeams` lists your Teams. Each `id` is a group ID,
  used as `groups/<group-id>/onenote`.
- `GET https://graph.microsoft.com/v1.0/sites/contoso.sharepoint.com:/sites/Engineering` returns the
  site's `id`, used as `sites/<site-id>/onenote`. Change the host and path to match the notebook's
  SharePoint address.

To use your own notebooks and a team notebook together, add the server to Claude twice with
different names. The second one sets its location with an environment variable:

```bash
claude mcp add onenote-team --scope user -e ONENOTE_LOCATIONS=sites/<site-id> -- onenote-mcp
```

Both share one sign-in. Use the `Notes.ReadWrite.All` permission for notebooks you don't own.

## Troubleshooting sign-in

Errors show Microsoft's `AADSTS` code and a suggested fix. The common ones:

| Error | Meaning and fix |
| --- | --- |
| AADSTS700016, AADSTS50059 | Wrong client ID or tenant. Check both with `onenote-mcp status`. |
| AADSTS50011, AADSTS500113 | Redirect URI missing. Add `http://localhost` under Mobile and desktop applications. |
| AADSTS7000218 | Public client flows are off. Turn on "Allow public client flows". |
| AADSTS53003 | Blocked by a Conditional Access policy. Use browser sign-in (the default) on a company-managed device, or ask IT. |
| AADSTS65001, AADSTS90094 | Admin consent required. Ask IT to grant consent for the Notes permission. |
| AADSTS50105 | You aren't assigned to the app. Ask IT to assign you. |
| 403 from Graph | The permission is missing or not consented, or the notebook isn't shared with you. |
