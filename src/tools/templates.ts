// onenote_templates: OneNote's own page templates (desktop OneNote over COM).
import { z } from "zod";
import type { ComRunner } from "../com/bridge.js";
import { graphPageIds, toComId } from "../com/hierarchy.js";
import { deleteTemplate, listTemplates, pageFromTemplate, saveTemplate, templateFolders } from "../com/templates.js";
import type { WriteHelpers } from "./write.js";

export function registerTemplateTools({ tool, txt }: Pick<WriteHelpers, "tool" | "txt">, run: ComRunner): void {
  tool(
    "onenote_templates",
    {
      title: "Page templates",
      description:
        "Desktop OneNote's page templates: the user's own and the built-in ones. action=list | create (new page: name, section_id, title, values) | save (page_id as own template name; replace) | delete (own; confirm). {{key}} in a template is filled from values; {{date}}, {{time}}, {{title}} by itself. New design: create a page, save it here, delete the page.",
      inputSchema: {
        action: z.enum(["list", "create", "save", "delete"]),
        name: z.string().min(1).max(100).optional(),
        section_id: z.string().optional(),
        title: z.string().optional(),
        values: z.record(z.string(), z.string()).optional(),
        page_id: z.string().optional(),
        replace: z.boolean().optional(),
        confirm: z.boolean().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      const need = (v: string | undefined, what: string): string => {
        if (!v?.trim()) throw new Error(`${what} is required for action=${a.action}.`);
        return v;
      };
      const dirs = await templateFolders();
      switch (a.action) {
        case "list": {
          const all = await listTemplates(run, dirs);
          const groups = [...new Set(all.filter((t) => !t.own).map((t) => t.group))];
          const own = all.filter((t) => t.own).map((t) => t.name);
          return {
            content: [txt([
              `Own templates: ${own.join(" | ") || "none"}`,
              ...groups.map((g) => `Built-in, ${g}: ${all.filter((t) => !t.own && t.group === g).map((t) => t.name).join(" | ")}`),
            ].join("\n"))],
          };
        }
        case "create": {
          const name = need(a.name, "name");
          const title = need(a.title, "title");
          const section = await toComId(run, need(a.section_id, "section_id"));
          const { id, open } = await pageFromTemplate(run, dirs, name, section, title, a.values ?? {});
          const graph = (await graphPageIds(run, id).catch(() => []))[0];
          return {
            content: [txt([
              `Created "${title}" from the template "${name}".`,
              `Desktop id: ${id}`,
              ...(graph ? [`Page id: ${graph} (known to the other tools once OneNote has synced)`] : []),
              ...(open.length ? [`Placeholders left empty: ${open.join(", ")}`] : []),
            ].join("\n"))],
          };
        }
        case "save": {
          const name = need(a.name, "name").trim();
          await saveTemplate(run, dirs, name, await toComId(run, need(a.page_id, "page_id")), a.replace === true);
          return { content: [txt(`Saved the template "${name}". OneNote lists it under Insert > Page Templates > My Templates.`)] };
        }
        case "delete": {
          if (a.confirm !== true) throw new Error("Deleting a template needs confirm=true; it does not go to a recycle bin.");
          await deleteTemplate(run, dirs, need(a.name, "name"));
          return { content: [txt(`Deleted the template "${a.name}".`)] };
        }
      }
    },
  );
}
