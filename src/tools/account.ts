import { describeLogin, type AccountProfile, type Auth } from "../auth/msal.js";
import type { AuthFlow } from "../config.js";

export const ACCOUNT_ACTIONS = ["status", "sign_in", "sign_out", "list", "select"] as const;

export interface AccountArgs {
  action: (typeof ACCOUNT_ACTIONS)[number];
  /** select / sign_out: home account id or user name. */
  account?: string;
  method?: AuthFlow;
  /** sign_in: app registration and tenant for this account (e.g. "consumers" for a personal account). */
  client_id?: string;
  tenant_id?: string;
}

type AccountAuth = Pick<
  Auth,
  "status" | "accounts" | "selected" | "select" | "signOut" | "startLogin" | "usesStaticToken" | "flow"
>;

const line = (a: AccountProfile, selectedId?: string) =>
  `${a.homeAccountId === selectedId ? "* " : "  "}${a.username}  [${a.homeAccountId}]  tenant ${a.tenantId ?? "default"}`;

/** Runs one onenote_account action and returns the text for the model. */
export async function runAccountAction(auth: AccountAuth, args: AccountArgs, onSwitch: () => void = () => {}): Promise<string> {
  if (auth.usesStaticToken && args.action !== "status" && args.action !== "list") {
    return "Using ONENOTE_ACCESS_TOKEN from the environment; account actions do nothing.";
  }

  switch (args.action) {
    case "status": {
      const s = await auth.status();
      const n = auth.accounts().length;
      const who = s.signedIn ? `Signed in as ${s.username}.` : "Not signed in.";
      const pending = s.pending ? `\n\nSign-in in progress:\n${describeLogin(s.pending)}` : "";
      const last = s.lastError ? `\n\nLast sign-in attempt failed: ${s.lastError}` : "";
      return `${who} ${n} account(s) known (action=list shows them).${pending}${last}`;
    }
    case "list": {
      const all = auth.accounts();
      if (auth.usesStaticToken) return "Using ONENOTE_ACCESS_TOKEN from the environment (one static account).";
      if (!all.length) return "No accounts yet. Use action=sign_in.";
      const sel = auth.selected()?.homeAccountId;
      return `Accounts (* = active):\n${all.map((a) => line(a, sel)).join("\n")}`;
    }
    case "select": {
      if (!args.account) return "select needs `account` (user name or id from action=list).";
      const hit = auth.select(args.account);
      if (!hit) return `No account matches "${args.account}". Use action=list.`;
      onSwitch();
      return `Active account is now ${hit.username}.`;
    }
    case "sign_out": {
      const removed = await auth.signOut(args.account);
      onSwitch();
      return removed ? `Signed out (${removed} cached account removed).` : "No matching signed-in account.";
    }
    case "sign_in": {
      const s = await auth.status();
      const adding = Boolean(args.client_id || args.tenant_id);
      if (s.signedIn && !adding) return `Signed in as ${s.username}. OneNote tools are ready. To add another account pass tenant_id (and client_id if it uses a different app registration).`;
      onSwitch();
      const prompt = await auth.startLogin(args.method ?? auth.flow, { clientId: args.client_id, tenantId: args.tenant_id });
      const last = s.lastError ? `\n\n(Previous sign-in attempt failed: ${s.lastError})` : "";
      return describeLogin(prompt) + last;
    }
  }
}
