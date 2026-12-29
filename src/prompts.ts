import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";

export function registerPrompts(server: McpServer): void {
  server.registerPrompt(
    "onenote_report",
    {
      title: "Build a report from OneNote",
      description: "Gathers notes (text and screenshots) from a notebook or section and turns them into a report.",
      argsSchema: {
        scope: z.string().describe('Notebook and/or section to report on, e.g. "Work / Weekly status".'),
        period: z.string().optional().describe('Time window, e.g. "last 7 days" or "September 2026".'),
        focus: z.string().optional().describe("What the report should emphasise or answer."),
        destination: z
          .string()
          .optional()
          .describe('Where to put the report: "chat" (default) or a OneNote "Notebook / Section" to create a page in.'),
      },
    },
    ({ scope, period, focus, destination }) => ({
      messages: [
        {
          role: "user",
          content: {
            type: "text",
            text: [
              `Create a report from my OneNote notes.`,
              `Scope: ${scope}`,
              `Period: ${period ?? "all recent notes"}`,
              focus ? `Focus: ${focus}` : "",
              `Destination: ${destination ?? "chat"}`,
              "",
              "Steps:",
              "1. The tools take names, so pass the scope as it is (notebook_id, section_id). If it is not found, look with onenote_list_notebooks.",
              `2. Use onenote_collect_pages with that scope${period ? " and a modified_since date matching the period" : ""} to read the pages.`,
              "3. For pages whose screenshots matter (dashboards, tables, error messages, charts), read them with onenote_get_page, " +
                "and zoom into dense screenshots with onenote_get_page_image and a region. Pull exact figures from them.",
              "4. Write the report: a short executive summary, key findings with figures, decisions and action items " +
                "(owner and date where known), risks or open questions, and a sources list naming each page title " +
                "(and image number for facts taken from screenshots). Flag anything you could not read clearly.",
              destination && destination.toLowerCase() !== "chat"
                ? `5. Save it with onenote_create_page in "${destination}" (use notebook_name/section_name; ask before creating a new section). ` +
                  "Use markdown with tables for figures, and embed key screenshots with ![caption](onenote-image://PAGE_ID/N)."
                : "5. Show the report here in chat, then ask whether to save it to OneNote.",
            ]
              .filter(Boolean)
              .join("\n"),
          },
        },
      ],
    }),
  );

  server.registerPrompt(
    "onenote_extract_screenshots",
    {
      title: "Extract data from OneNote screenshots",
      description: "Reads every screenshot on a page and transcribes the text, tables and figures in them.",
      argsSchema: {
        page: z.string().describe("Page title (or page ID) to process."),
        instructions: z.string().optional().describe("What to extract, e.g. 'all error codes' or 'the KPI table'."),
      },
    },
    ({ page, instructions }) => ({
      messages: [
        {
          role: "user",
          content: {
            type: "text",
            text: [
              `Extract the information in the screenshots on my OneNote page "${page}".`,
              instructions ? `Focus on: ${instructions}` : "",
              "",
              "Steps:",
              "1. Find the page with onenote_search (or use it directly if it is an ID).",
              "2. Read it with onenote_get_page. For each image, if any text is too small to read with certainty, " +
                "call onenote_get_page_image with a region (e.g. quadrants) to zoom in.",
              "3. For each image, give: what it shows, a faithful transcription of its text, and any tables as markdown tables.",
              "4. Mark uncertain readings with [?] rather than guessing. Finish with a short summary of the key facts.",
            ]
              .filter(Boolean)
              .join("\n"),
          },
        },
      ],
    }),
  );

  server.registerPrompt(
    "onenote_study",
    {
      title: "Study material from OneNote notes",
      description: "Makes Anki cards, a formula sheet per chapter, practice questions, or a comparison of the notes with the script.",
      argsSchema: {
        scope: z.string().describe('Notebook, section or pages, e.g. "Calculus 1 / Sequences and series".'),
        kind: z.string().optional().describe("cards (default), formulas, questions, compare, or all."),
        script: z.string().optional().describe("compare: the page that holds the script (default: a page in the same section with many printout images)."),
        destination: z.string().optional().describe('Where pages go: "chat" (default) or a OneNote "Notebook / Section".'),
      },
    },
    ({ scope, kind, script, destination }) => {
      const wanted = (kind ?? "cards").toLowerCase();
      const has = (k: string) => wanted === "all" || wanted.includes(k);
      return {
        messages: [
          {
            role: "user",
            content: {
              type: "text",
              text: [
                `Make study material from my OneNote notes: ${scope}`,
                "",
                "Steps:",
                "1. Find the pages with onenote_list_notebooks and onenote_list_pages. Read each with onenote_get_page mode=full. " +
                  "Handwriting without a transcript: read the ink tiles and save a transcript first (onenote_save_ink_transcript).",
                "2. Use only what the notes (and the script, if there is one) say. Correct obvious slips of the pen and list each correction. Mark what you add yourself.",
                has("cards")
                  ? "- Cards: one fact per card (definition, theorem with its conditions, formula, typical trap), question in front, short answer behind, formulas as $LaTeX$, chapter as tag. Save with onenote_flashcards."
                  : "",
                has("formulas") ? "- Formula sheet: per chapter a table with name, formula and conditions." : "",
                has("questions") ? "- Practice questions: per chapter 5 to 8 from easy to exam level, worked solutions separate at the end. Check every result by calculating it again." : "",
                has("compare")
                  ? `- Comparison with the script (${script ?? "find the page with the printed script in the section"}): list per section of the script what the notes lack, what they state differently, and mistakes, each with page title and script page.`
                  : "",
                destination && destination.toLowerCase() !== "chat"
                  ? `3. Save each result except the cards with onenote_create_page in "${destination}".`
                  : "3. Show the results here, then ask whether to save them to OneNote.",
              ]
                .filter(Boolean)
                .join("\n"),
            },
          },
        ],
      };
    },
  );

  server.registerPrompt(
    "onenote_journal",
    {
      title: "Write a journal entry in OneNote",
      description: "Turns what you tell about your day into today's journal page; a second entry on the same day is added to that page.",
      argsSchema: {
        section: z.string().describe('Notebook and section, e.g. "Journal 2026 / December".'),
        text: z.string().optional().describe("What happened. Left out: Claude asks."),
        date: z.string().optional().describe("Day of the entry (default today)."),
        template: z.string().optional().describe("Page whose headings the entry follows."),
      },
    },
    ({ section, text, date, template }) => ({
      messages: [
        {
          role: "user",
          content: {
            type: "text",
            text: [
              `Write a journal entry in my OneNote section ${section} for ${date ?? "today"}.`,
              text ? `What happened:\n${text}` : "First ask me about the day.",
              "",
              "Steps:",
              "1. Look at the newest pages of the section (onenote_list_pages, order=created_desc) and use the same title pattern and language.",
              template
                ? `2. Read the page "${template}" and use its headings. Leave out a heading I said nothing about.`
                : "2. Read the newest entry and use its headings. Leave out a heading I said nothing about.",
              "3. Write only what I told you, in the first person. Add nothing.",
              "4. Save it with onenote_create_page and if_exists=append, with created set to the day of the entry. " +
                "If the page is already there, send only what is new, not the headings again.",
            ].join("\n"),
          },
        },
      ],
    }),
  );

  server.registerPrompt(
    "onenote_transcribe_handwriting",
    {
      title: "Transcribe handwritten OneNote pages",
      description: "Reads handwritten pages (text, formulas, Greek letters), saves searchable transcripts, and can check the content for mistakes.",
      argsSchema: {
        scope: z.string().describe('Page, section or notebook, e.g. "Calculus 1 / Sequences and series", or "pending" for pages without a transcript.'),
        check: z.string().optional().describe('"yes" also lists mistakes and gaps in the notes.'),
        write_to_page: z.string().optional().describe('"yes" also appends each transcript to its page.'),
      },
    },
    ({ scope, check, write_to_page }) => {
      const yes = (v?: string) => /^(y|j|true)/i.test(v?.trim() ?? "");
      return {
        messages: [
          {
            role: "user",
            content: {
              type: "text",
              text: [
                `Transcribe the handwriting in my OneNote: ${scope}`,
                "",
                "Steps:",
                /^pending$/i.test(scope.trim())
                  ? "1. List the pages with onenote_search action=list_untranscribed (limit=10). Do these, say how many are left, and ask whether to go on."
                  : "1. Find the pages with onenote_list_notebooks and onenote_list_pages (section_id).",
                "2. Read each page with onenote_get_page_ink. Use layout=positioned when the ink belongs to a printout or image " +
                  "(exercise sheets, slides). Fetch all tiles, and zoom into dense or unclear parts with region.",
                "3. Transcribe as Markdown in reading order; a separate column at the side is its own block. Formulas and Greek " +
                  "letters are LaTeX in $...$. Write what is there, even where it is wrong, and [?] where you cannot read it.",
                `4. Save each transcript with onenote_save_ink_transcript (page_id, ink_hash from the read, write_to_page=${yes(write_to_page)}).`,
                yes(check)
                  ? "5. Then check the content: list wrong or incomplete formulas and statements with page title, what is written, and the correction. Keep this apart from the transcripts."
                  : "5. Finish with a short list: page title, one line of content, and the parts you could not read.",
              ].join("\n"),
            },
          },
        ],
      };
    },
  );
}
