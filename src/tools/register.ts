import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { registerWriteTools } from "./write.js";
import { registerReadTools } from "./read.js";
import { comEnabled, registerDesktopTools } from "./desktop.js";
import { registerVersionTools } from "./versions.js";
import path from "node:path";
import { comRunner, type ComRunner } from "../com/bridge.js";
import { openIndex } from "../search/db.js";
import { connectIndex, indexedTitles } from "../search/live.js";
import { accountDir } from "../storage.js";
import { registerTemplateTools } from "./templates.js";
import { registerStudyTools } from "./study.js";
import { desktopPageTimes, graphPageIds, toComId } from "../com/hierarchy.js";
import { ACCOUNT_ACTIONS, runAccountAction } from "./account.js";
import { AuthRequiredError, ConfigError, type Auth } from "../auth/msal.js";
import type { Config } from "../config.js";
import type { OneNote } from "../onenote/pages.js";
import { GraphError } from "../graph/client.js";
import { Names, resolveNames } from "../onenote/names.js";
import { withSignal } from "./signal.js";

type Block = CallToolResult["content"][number];
type Shape = Record<string, z.ZodType>;

const txt = (text: string): Block => ({ type: "text", text });

function describeError(err: unknown): string {
  if (err instanceof AuthRequiredError || err instanceof ConfigError) return err.message;
  if (err instanceof GraphError) {
    return `Microsoft Graph error: ${err.message}${err.requestId ? ` (request-id ${err.requestId})` : ""}`;
  }
  if (err instanceof Error) return err.message;
  return String(err);
}

function webUrl(x: { links?: { oneNoteWebUrl?: { href?: string } } }): string | undefined {
  return x.links?.oneNoteWebUrl?.href;
}

export function registerTools(server: McpServer, deps: { cfg: Config; auth: Auth; onenote: OneNote }): void {
  const { cfg, auth, onenote } = deps;
  const names = new Names(onenote, () => indexedTitles(cfg, auth));

  function tool<S extends Shape>(
    name: string,
    config: {
      title: string;
      description: string;
      inputSchema: S;
      annotations: { readOnlyHint?: boolean; destructiveHint?: boolean; idempotentHint?: boolean };
    },
    handler: (args: z.infer<z.ZodObject<S>>) => Promise<CallToolResult>,
  ): void {
    server.registerTool(
      name,
      {
        title: config.title,
        description: config.description,
        inputSchema: config.inputSchema,
        annotations: config.annotations, // openWorldHint defaults to true in MCP
      },
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      (async (args: any, extra?: { signal?: AbortSignal }) => {
        try {
          return await withSignal(extra?.signal, async () => {
            // Reading may guess from part of a name; a tool that changes something needs the full name.
            const used = await resolveNames(names, args, config.annotations.readOnlyHint === true);
            const result = await handler(args);
            if (used.length) result.content.push(txt(`Found by name: ${used.join("; ")}`));
            return result;
          });
        } catch (err) {
          return { content: [txt(describeError(err))], isError: true };
        }
      }) as never,
    );
  }

  // ------------------------------------------------------------------ auth

  tool(
    "onenote_account",
    {
      title: "OneNote account and sign-in",
      description:
        "Microsoft account. action=status | sign_in (browser or device code; relay the instructions exactly; for a 2nd account pass tenant_id, e.g. consumers, and client_id if needed) | sign_out | list | select (`account` = name or id).",
      inputSchema: {
        action: z.enum(ACCOUNT_ACTIONS),
        account: z.string().optional().describe("select / sign_out: user name or id from action=list."),
        method: z.enum(["browser", "device"]).optional(),
        client_id: z.string().optional().describe("sign_in: app ID"),
        tenant_id: z.string().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
    },
    async (args) => ({ content: [txt(await runAccountAction(auth, args, () => onenote.clearCaches()))] }),
  );

  if (comEnabled()) {
    // Reads must not hang on a busy OneNote: Graph's answer is used without it.
    // OneNote needs about 17 ms per ink drawing: 11 s for a page with 660 of them.
    const read = async (op: "get_page" | "page_ink", pageId: string) => comRunner(op, { id: await toComId(comRunner, pageId, true) }, op === "page_ink" ? 45_000 : 20_000);
    onenote.desktopXml = (pageId) => read("get_page", pageId);
    onenote.desktopInk = (pageId) => read("page_ink", pageId);
    onenote.desktopPageTimes = () => desktopPageTimes(comRunner);
  }
  connectIndex(cfg, auth, onenote);
  registerWriteTools(server, { cfg, onenote, names }, { tool, txt, webUrl });
  registerReadTools({ cfg, auth, onenote }, { tool, txt, webUrl, describeError });
  // A page changed over COM: forget its stored copies and index it again (Graph and OneNote keep its modified time).
  const run: ComRunner = async (op, args, timeoutMs) => {
    const out = await comRunner(op, args, timeoutMs);
    const page = op === "delete_object" ? String(args.id) : op === "update_page" ? /<one:Page\b[^>]*\bID="([^"]+)"/.exec(String(args.xml))?.[1] : undefined;
    for (const id of page ? await graphPageIds(comRunner, page).catch(() => []) : []) {
      onenote.invalidate(id);
      openIndex(accountDir(cfg, auth.accountId)).prepare("UPDATE pages SET desktop_modified = '' WHERE id = ?").run(id);
    }
    return out;
  };
  registerDesktopTools({ tool, txt }, run, false, path.join(cfg.cacheDir, "hand.json"), path.join(cfg.downloadDir, "Opened files"), cfg);
  if (comEnabled()) registerTemplateTools({ tool, txt }, run);
  registerStudyTools(cfg, { tool, txt });
  registerVersionTools({ cfg, auth, onenote }, { tool, txt, webUrl });
}
