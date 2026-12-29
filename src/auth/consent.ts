// Origin: joshmaster2165/onenote-mcp src/auth.ts AAD_HINTS (MIT, joshmaster2165), extended for school/work tenants.

/** Plain-language advice for Microsoft identity platform errors, keyed by AADSTS code or message pattern. */
const ORG_CONSENT =
  "Many schools and companies block students and staff from approving apps themselves. ";

const AAD_HINTS: [RegExp, string][] = [
  [
    /AADSTS65001/,
    "Nobody has approved this app for your account yet. Sign in again and accept the permission screen. " +
      "If there is no accept button or it says approval is needed, your organisation requires an admin to approve it: " +
      ORG_CONSENT +
      "Send your IT service desk the app (client) ID and ask for admin consent for the delegated permission Notes.ReadWrite.",
  ],
  [
    /AADSTS90094|AADSTS90008|AADSTS650056|admin consent|needs admin approval/i,
    "An administrator must approve this app first. " +
      ORG_CONSENT +
      "Ask your IT service desk for admin consent for the app (client ID) with the delegated permission Notes.ReadWrite. " +
      "Until then, use a personal Microsoft account: onenote_account action=sign_in with tenant_id=consumers.",
  ],
  [
    /AADSTS65004|AADSTS65005/,
    "The permission request was declined, or the app asks for a permission that is not configured on the app registration. " +
      "Add Notes.ReadWrite (delegated) to the app registration and sign in again, accepting the prompt.",
  ],
  [
    /AADSTS700016|AADSTS50059/,
    "The app ID was not found for this tenant. Check the client ID, and set the tenant to your organisation's tenant ID or domain (onenote_account sign_in tenant_id=...).",
  ],
  [
    /AADSTS7000218|client_assertion|client_secret/,
    "Enable \"Allow public client flows\" in the app registration (Authentication page), then try again.",
  ],
  [
    /AADSTS50011|AADSTS500113|redirect/i,
    "Add the redirect URI http://localhost under \"Mobile and desktop applications\" in the app registration (Authentication page).",
  ],
  [
    /AADSTS53003|AADSTS530033|AADSTS50076|AADSTS50079|conditional access/i,
    "Blocked or extra verification required by your organisation's Conditional Access policy. If you used device-code sign-in, switch to browser sign-in. Otherwise ask IT to allow this app or device.",
  ],
  [
    /AADSTS50105/,
    "Your account is not assigned to this app. Ask the app owner or IT to assign you, or turn off \"Assignment required\" on the enterprise app.",
  ],
  [
    /AADSTS50020|AADSTS50194|AADSTS9002331|AADSTS500200/,
    "This account type is not allowed by the app registration. Use the tenant that owns the app, or change the app's supported account types (personal accounts need \"Accounts in any organizational directory and personal Microsoft accounts\").",
  ],
  [
    /AADSTS70011|invalid_scope/i,
    "A requested scope is invalid. Check the scopes setting (default Notes.ReadWrite).",
  ],
  [/expired_token|code_expired/i, "The sign-in code expired before it was used. Start sign-in again."],
  [/authorization_declined|access_denied/i, "Sign-in was declined."],
  [/consent/i, "Consent is required for this app. " + ORG_CONSENT + "Ask IT for admin consent, or use a personal Microsoft account."],
];

export function hintFor(text: string): string | undefined {
  return AAD_HINTS.find(([re]) => re.test(text))?.[1];
}

/** The AADSTS code in an error text, e.g. "AADSTS65001". */
export function aadCode(text: string): string | undefined {
  return /AADSTS\d+/.exec(text)?.[0];
}

/** Message plus advice, ready to show the user. */
export function explainAuthError(text: string): string {
  const hint = hintFor(text);
  return hint ? `${text}\n${hint}` : text;
}
