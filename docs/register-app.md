# Register your own Microsoft app

Microsoft lets a program into your OneNote only if it is registered. You register your own, free of charge, and get an ID that you
give to OneNote MCP. No server, no code and no password is involved, and nobody else can use your registration to see your notes.

It takes about five minutes, or about ten if you need a directory first.

## Before you start: a directory

An app registration lives in a *directory* (also called a tenant).

- **Work or school account:** you have one. Many organisations let only IT register apps; see [Company accounts](setup.md#company-accounts).
- **Personal account (Outlook, Hotmail, Live):** since June 2024 you need a directory of your own. If Microsoft says *"The ability to create
  applications outside of a directory has been deprecated"* or shows error AADSTS16000, create a
  [free Azure account](https://azure.microsoft.com/free) with the same Microsoft account. That makes a "Default Directory" for you.
  Microsoft may ask for a phone number and a payment card to check who you are; the app registration itself costs nothing.

## Step by step

Microsoft renames things here now and then. Where two names are given, you see one of them.

1. Open <https://entra.microsoft.com> and sign in.
2. In the menu on the left, open **Entra ID** (or **Identity → Applications**), then **App registrations**, then **New registration**.
3. **Name:** `OneNote MCP`. Only you will see it.
4. **Supported account types:**

   | Your OneNote is in | Choose |
   | --- | --- |
   | a personal account | **Any Entra ID Tenant + Personal Microsoft accounts** (or **Accounts in any organizational directory and personal Microsoft accounts**) |
   | a work or school account | **Single tenant only** (or **Accounts in this organizational directory only**) |

5. **Redirect URI:** choose **Public client/native (mobile & desktop)** in the list and type `http://localhost`. No `https`, no slash at the end.
6. Click **Register**.
7. You are on the **Overview** page. Copy the **Application (client) ID**. For a work or school account, copy the **Directory (tenant) ID** too.

For a personal account that is all: Microsoft asks you for the OneNote permission when you sign in.

**For a work or school account**, also open **API permissions → Add a permission → Microsoft Graph → Delegated permissions** and tick
**Notes.ReadWrite**, or **Notes.ReadWrite.All** if you want notebooks that others share with you. If your organisation requires it, an admin
then clicks **Grant admin consent**.

**Only if you want to sign in with a code** (on a computer without a browser): open **Authentication**, set **Allow public client flows** to
**Yes** and save.

You do not need a client secret or a certificate. If a page offers you one, skip it.

## What to do with the ID

- Claude Desktop extension: paste it into the field **Application (client) ID**.
- Everything else: `onenote-mcp setup` asks for it.

The ID is not a password. It is still yours, so there is no reason to publish it.

## With the Azure CLI

If you have the [Azure CLI](https://learn.microsoft.com/cli/azure/install-azure-cli), two commands replace the clicks. The second one prints the
Application (client) ID.

```bash
az login --allow-no-subscriptions
az ad app create --display-name "OneNote MCP" --sign-in-audience AzureADandPersonalMicrosoftAccount --public-client-redirect-uris http://localhost --is-fallback-public-client true --query appId --output tsv
```

For a work or school account, use `--sign-in-audience AzureADMyOrg`.

## If something goes wrong

| You see | Do this |
| --- | --- |
| "The ability to create applications outside of a directory has been deprecated", or AADSTS16000 | Create a free Azure account first, as described at the top |
| AADSTS50011, AADSTS500113 | The redirect URI is missing. **Authentication → Add a platform** (or **Add Redirect URI**) **→ Mobile and desktop applications**, custom URI `http://localhost` |
| AADSTS700016 | The ID has a typing error, or the account does not match: personal accounts need `consumers` |
| "Personal Microsoft accounts are not supported for this application" | Wrong choice in step 4. Register a new app and delete the old one |
| "Need admin approval", AADSTS65001, AADSTS90094 | Your organisation wants an admin to agree. There is [a request you can send](setup.md#what-to-ask-it-for) |

More errors are in [Setup](setup.md#troubleshooting-sign-in). Microsoft's own guide: [Register an application](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app).
