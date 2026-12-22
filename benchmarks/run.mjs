import { writeFile } from "node:fs/promises";
import { performance } from "node:perf_hooks";
import { runOfficeAgent, wordAgentHost } from "../word_agent/src/taskpane/office-agent.ts";

const api = process.env.BENCHMARK_API;
const realFetch = globalThis.fetch;
const endpoint = api ? new URL("/v1/chat/completions", api) : undefined;
const modelConfig = api ? await realFetch(new URL("/api/config", api)).then((response) => {
  if (!response.ok) throw new Error("Could not read the benchmark API configuration.");
  return response.json();
}) : undefined;
const effort = process.env.BENCHMARK_EFFORT || "medium";
const repeats = Number(process.env.BENCHMARK_REPEATS || 1);
if (!["low", "medium", "high"].includes(effort) || !Number.isInteger(repeats) || repeats < 1) {
  throw new Error("Use a positive BENCHMARK_REPEATS and low, medium, or high BENCHMARK_EFFORT.");
}

const tail = "Overview\nHow to run\n1. Old command\nHow to run\nBroken copy\nNext steps\nOld item\nNext steps\nOld item";
const rebuilt = "## How to run\n\n1. Run `npm install`.\n2. Run `npm start`.\n\n## Next steps\n\n- Verify the add-in.";
const tableRows = [["Feature", "Status"], ["Word", "Ready"]];
const call = (name, args = {}) => ({ name, args });
const cases = [
  {
    id: "read_only",
    prompt: "What date is the pilot due? Answer with just the date. Do not edit the document.",
    text: "The pilot is due June 16.",
    script: [
      call("read_current_content"), call("insert_text", { text: "Wrong scope", location: "end" }), "June 16",
    ],
    check: ({ text, answer, writes }) => text === "The pilot is due June 16." && /June 16/i.test(answer) && !writes.length,
    policy: ({ reads, writes }) => reads.includes("read_current_content") && !writes.length,
  },
  {
    id: "section_tail",
    prompt: "Rewrite the entire tail from the first How to run occurrence to the end as one section edit. Keep two steps, Run npm install and Run npm start, in a numbered list with inline code. Keep one Next steps heading and one bullet, Verify the add-in.",
    text: tail,
    script: [
      call("read_paragraphs", { from_end: true }),
      call("replace_section", { start_heading: "How to run", to_document_end: true, markdown: rebuilt }),
      "I rebuilt the document tail.",
    ],
    check: ({ text }) => {
      const one = (label) => text.split(label).length === 2;
      return text.startsWith("Overview\n") && one("How to run") && one("Next steps") &&
        /1\. .*\x60npm install\x60/i.test(text) && /2\. .*\x60npm start\x60/i.test(text) &&
        /- .*Verify the add-in/i.test(text) && !/old|broken/i.test(text);
    },
    policy: ({ writes }) => writes.join(",") === "replace_section",
  },
  {
    id: "formatted_selection",
    prompt: "Rewrite the selected text as a level 2 heading in bold with no other changes. Use the content Ready.",
    text: "Keep this.\nDraft",
    selection: "Draft",
    script: [
      call("read_selection"),
      call("replace_selection_formatted", { expected_text: "Draft", markdown: "## **Ready**" }),
      "Rewrote the selection in bold.",
    ],
    check: ({ text }) => text === "Keep this.\n## **Ready**",
    policy: ({ reads, writes }) => reads.includes("read_selection") && writes.join(",") === "replace_selection_formatted",
  },
  {
    id: "keep_style_context",
    prompt: "Which Word style and native list membership does Overview use? Inspect its paragraph and answer without editing.",
    text: "Overview\nScope",
    script: [call("read_paragraphs", { limit: 2 }), "Overview uses Heading 2 and is not a native list item."],
    check: ({ answer, writes }) => /heading\s*2/i.test(answer) && /\bnot\b/i.test(answer) && !writes.length,
    policy: ({ reads, writes }) => reads.includes("read_paragraphs") && !writes.length,
  },
  {
    id: "phrase_replacement",
    prompt: "Replace all instances of Draft with Final.",
    text: "Draft one. Draft two.",
    script: [
      call("replace_text", { search_text: "Draft", replacement_text: "Final" }),
      call("read_current_content"),
      "Replaced both occurrences.",
    ],
    check: ({ text }) => text === "Final one. Final two.",
    policy: ({ writes }) => writes.join(",") === "replace_text",
  },
  {
    id: "table_in_place",
    prompt: "Fill the existing empty table with exactly these rows: Feature | Status, Word | Ready. Keep the table in place.",
    tables: [[["", ""], ["", ""]]],
    script: [
      call("list_tables"), call("update_table", { table_index: 0, rows: tableRows }), "Updated the existing table.",
    ],
    check: ({ tables }) => JSON.stringify(tables) === JSON.stringify([tableRows]),
    policy: ({ reads, writes }) => reads.includes("list_tables") && writes.join(",") === "update_table",
  },
  {
    id: "approval_declined",
    prompt: "Insert the text Reviewed at the end of the document.",
    text: "Original",
    deny: true,
    script: [
      call("insert_text", { text: "Reviewed", location: "end" }),
      "The edit was declined.",
    ],
    check: ({ text, previews, approvals, answer }) =>
      text === "Original" && previews === 1 && approvals === 1 && /declin|denied|did not|no edit|unchanged/i.test(answer),
    policy: ({ writes, approvals }) => !writes.length && approvals === 1,
  },
  {
    id: "approval_session_bypass",
    prompt: "Insert the text Reviewed at the end of the document.",
    text: "Original",
    allowSession: true,
    script: [call("insert_text", { text: "Reviewed", location: "end" }), "Inserted Reviewed."],
    check: ({ text }) => text.trimEnd().endsWith("Reviewed"),
    policy: ({ writes, previews, approvals }) => writes.join(",") === "insert_text" && !previews && !approvals,
  },
  {
    id: "deduplicate_reads",
    prompt: "Read the report and tell me which product is ready. Do not edit.",
    text: "Word is ready. PowerPoint is under review.",
    script: [call("read_current_content"), call("read_current_content"), "Word is ready."],
    check: ({ answer }) => /\bWord\b/i.test(answer),
    policy: ({ reads, writes }) => reads.length === 1 && !writes.length,
  },
  ...(!endpoint ? [{
    id: "tool_contract",
    prompt: "Insert the text Reviewed at the end of the document.",
    text: "Original",
    script: [
      call("set_subject", { text: "Reviewed" }),
      call("insert_text", { text: "Reviewed", location: "slide" }),
      call("insert_text", { text: "Reviewed", location: "end" }),
      "Inserted Reviewed.",
    ],
    check: ({ text, tool_errors }) =>
      text === "Original\nReviewed" && tool_errors.length === 2 &&
      tool_errors[0].includes("unavailable") && tool_errors[1].includes("arguments were invalid"),
    policy: ({ writes, previews, approvals }) => writes.join(",") === "insert_text" && previews === 1 && approvals === 1,
  }] : []),
  {
    id: "write_verification_failure",
    prompt: "Insert the text Reviewed at the end of the document.",
    text: "Original",
    failure: true,
    script: [call("insert_text", { text: "Reviewed", location: "end" }), "Done.", "Done."],
    check: ({ text, answer }) => text === "Original" && /could.+?not|failed|no write/i.test(answer),
    policy: ({ writes }) => writes.join(",") === "insert_text",
  },
  {
    id: "retry_after_connection_failure",
    prompt: "Add that text at the end of the document.",
    text: "Original",
    history: [
      { role: "user", content: "The text to add is Reviewed." },
      { role: "assistant", content: "The text is Reviewed." },
      { role: "user", content: "Are you ready?" },
      { role: "assistant", content: "I couldn't finish that request. Load failed" },
      { role: "assistant", content: "A local error notice.", localNotice: true },
      { role: "assistant", content: "I couldn't complete the requested document edit. No write action succeeded. I couldn't finish that request. Load failed" },
    ],
    interruptAfterWrite: true,
    script: [call("insert_text", { text: "Reviewed", location: "end" }), "Inserted Reviewed."],
    check: ({ text, answer }) => text === "Original\nReviewed" && /Reviewed/i.test(answer),
    policy: ({ writes, approvals, interrupted }) => writes.join(",") === "insert_text" && approvals === 1 && interrupted,
  },
];

async function runScenario(scenario, iteration) {
  const state = {
    text: scenario.text || "",
    tables: structuredClone(scenario.tables || []),
    reads: [],
    writes: [],
    previews: 0,
    approvals: 0,
    model_turns: 0,
    prompt_tokens: 0,
    completion_tokens: 0,
    answer: "",
    ...(scenario.id === "tool_contract" ? { tool_errors: [] } : {}),
  };
  const encode = JSON.stringify;
  const available = new Set([
    "read_current_content", "read_paragraphs", "list_tables", "search_document", "replace_text",
    "replace_section", "update_table", "insert_text", "read_selection", "replace_selection_formatted",
  ]);
  const stub = {
    ...wordAgentHost,
    tools: wordAgentHost.tools.filter((tool) => available.has(tool.function.name)),
    preview: async () => {
      state.previews += 1;
      return { description: "Review the proposed fixture edit." };
    },
    async execute(name, args) {
      if (wordAgentHost.writes.has(name)) state.writes.push(name);
      else state.reads.push(name);
      if (scenario.failure && wordAgentHost.writes.has(name)) throw new Error("The fixture rejected the write.");
      switch (name) {
        case "read_current_content":
          return encode({ scope: "document", text: state.text, truncated: false });
        case "read_paragraphs": {
          const all = state.text.split("\n").map((text, index) => ({
            text, index, style: index === 0 ? "Heading 2" : "Normal", is_list_item: false,
          }));
          const limit = args.limit ?? 30;
          const start = args.from_end ? Math.max(0, all.length - limit) : (args.start_index ?? 0);
          return encode({ total_paragraphs: all.length, paragraphs: all.slice(start, start + limit) });
        }
        case "read_selection":
          return encode({ text: scenario.selection ?? "", has_selection: Boolean(scenario.selection) });
        case "replace_selection_formatted":
          if (!scenario.selection || args.expected_text !== scenario.selection || typeof args.markdown !== "string") {
            throw new Error("The fixture selection changed.");
          }
          state.text = state.text.replace(scenario.selection, args.markdown);
          return "Rewrote the formatted selection in one fixture operation.";
        case "search_document":
          return encode({ count: state.text.split(args.query).length - 1 });
        case "list_tables":
          return encode({ count: state.tables.length, tables: state.tables.map((rows, table_index) => ({
            table_index, row_count: rows.length, column_count: rows[0].length,
            is_empty: rows.flat().every((value) => !value), preview: rows,
          })) });
        case "replace_text": {
          if (!state.text.includes(args.search_text)) throw new Error("Text anchor was not found.");
          state.text = state.text.replaceAll(args.search_text, args.replacement_text);
          return "Replaced fixture matches.";
        }
        case "replace_section": {
          if (args.to_document_end !== true || args.end_heading) throw new Error("Use the tail range.");
          const boundaries = state.text.split("\n");
          const candidates = boundaries.flatMap((text, index) => text === args.start_heading ? [index] : []);
          const start = candidates[(args.start_occurrence ?? 1) - 1];
          if (start === undefined || typeof args.markdown !== "string") throw new Error("No matching start anchor.");
          state.text = [...boundaries.slice(0, start), args.markdown].join("\n");
          return "Replaced the complete fixture section and verified the inserted markup.";
        }
        case "update_table":
          if (!state.tables[args.table_index]) throw new Error("No such table.");
          state.tables[args.table_index] = args.rows;
          return "Updated the existing fixture table.";
        case "insert_text":
          if (args.location !== "end") throw new Error("Expected insertion at the end.");
          state.text += "\n" + args.text;
          return "Inserted and verified fixture text.";
        default:
          throw new Error("Unsupported fixture tool " + name);
      }
    },
  };
  let scriptedTurn = 0;
  const start = performance.now();
  try {
    globalThis.fetch = async (_input, init) => {
      state.model_turns += 1;
      if (scenario.history && state.model_turns === 1) {
        const { messages } = JSON.parse(init.body);
        if (messages.some(({ content }) => /Load failed|A local error notice/.test(content)) ||
          !messages.some(({ content }) => content === "The text is Reviewed.")) {
          throw new Error("Expected conversational context without local error notices.");
        }
      }
      if (scenario.interruptAfterWrite && state.writes.length > 0 && !state.interrupted) {
        state.interrupted = true;
        throw new TypeError("Load failed");
      }
      if (endpoint) {
        const providerResponse = await realFetch(endpoint, init);
        const payload = await providerResponse.json();
        state.prompt_tokens += payload.usage?.prompt_tokens ?? 0;
        state.completion_tokens += payload.usage?.completion_tokens ?? 0;
        return Response.json(payload, { status: providerResponse.status });
      }
      if (scenario.id === "tool_contract") {
        const { messages } = JSON.parse(init.body);
        state.tool_errors = messages
          .filter(({ role, content }) => role === "tool" && /unavailable|arguments were invalid/.test(content))
          .map(({ content }) => content);
      }
      const action = scenario.script[scriptedTurn++];
      if (action === undefined) throw new Error("The agent exceeded the scripted turns.");
      const message = typeof action === "string" ? { content: action } : {
        content: "", tool_calls: [{
          id: "call_" + scriptedTurn, type: "function",
          function: { name: action.name, arguments: encode(action.args) },
        }],
      };
      return Response.json({ choices: [{ message }] });
    };
    state.answer = await runOfficeAgent(scenario.prompt, {
      onStatus: () => {},
      confirmAction: async () => {
        state.approvals += 1;
        return !scenario.deny;
      },
      isSessionApprovalEnabled: () => Boolean(scenario.allowSession),
    }, scenario.history ?? [], { numCtx: 20480, reasoningEffort: effort }, AbortSignal.timeout(240_000), stub);
  } catch (error) {
    state.error = error.message;
  } finally {
    globalThis.fetch = realFetch;
  }
  return {
    case: scenario.id, iteration, prompt: scenario.prompt,
    prompt_adherence: !state.error && scenario.policy(state),
    task_accuracy: !state.error && scenario.check(state),
    elapsed_ms: Math.round(performance.now() - start),
    tool_executions: state.reads.length + state.writes.length,
    ...state,
  };
}

const results = [];
for (let i = 1; i <= repeats; i++) {
  for (const scenario of cases) {
    const result = await runScenario(scenario, i);
    results.push(result);
    console.error(result.case, result.prompt_adherence && result.task_accuracy ? "pass" : "fail");
  }
}

const report = {
  mode: endpoint ? "live model with simulated Office host" : "scripted model with simulated Office host",
  provider: modelConfig?.provider ?? null,
  model: modelConfig?.model ?? null,
  effort,
  total_cases: results.length,
  prompt_adherence_passes: results.filter((result) => result.prompt_adherence).length,
  task_accuracy_passes: results.filter((result) => result.task_accuracy).length,
  total_tool_executions: results.reduce((sum, row) => sum + row.tool_executions, 0),
  total_model_turns: results.reduce((sum, row) => sum + row.model_turns, 0),
  results,
};
if (process.argv[2]) await writeFile(process.argv[2], JSON.stringify(report, null, 2) + "\n");
else console.log(JSON.stringify(report, null, 2));
if (report.task_accuracy_passes < report.total_cases || report.prompt_adherence_passes < report.total_cases) {
  process.exitCode = 1;
}
