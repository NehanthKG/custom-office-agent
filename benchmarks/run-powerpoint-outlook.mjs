import { rename, writeFile } from "node:fs/promises";
import { performance } from "node:perf_hooks";
import { runOfficeAgent } from "../word_agent/src/taskpane/office-agent.ts";
import { powerpointHost } from "../word_agent/src/taskpane/powerpoint-agent.ts";
import { createOutlookHost } from "../word_agent/src/taskpane/outlook-agent.ts";

const output = process.argv[2] || "/tmp/office-model-powerpoint-outlook-evidence.json";
const effort = process.env.BENCHMARK_EFFORT || "medium";
const contextTokens = Number(process.env.BENCHMARK_CONTEXT || 20480);
const timeoutMs = Number(process.env.BENCHMARK_TIMEOUT_MS || 240000);
const scripted = process.env.BENCHMARK_SELF_CHECK === "1";
const now = () => new Date().toISOString();
const wireFetch = globalThis.fetch;
const equals = (a, b) => JSON.stringify(a) === JSON.stringify(b);
function requireConfig(condition, message) {
  if (!condition) throw new Error(message);
}
requireConfig(["low", "medium", "high"].includes(effort), "Invalid BENCHMARK_EFFORT.");
requireConfig(Number.isInteger(timeoutMs) && timeoutMs > 0, "Invalid BENCHMARK_TIMEOUT_MS.");
requireConfig(Number.isInteger(contextTokens) && contextTokens > 0, "Invalid BENCHMARK_CONTEXT.");

const success = (value) => ({ status: "succeeded", value });
const loadable = (obj) => ({ ...obj, load() { return this; } });

function makePowerPointFixture() {
  const state = { text: "The pilot owner is Juniper Sato.", tables: [] };
  const textRange = {
    load() { return this; },
    get text() { return state.text; },
    set text(value) { state.text = value; },
  };
  const textShape = {
    id: "pilot-text", name: "Pilot note", type: "TextBox", left: 60, top: 30, width: 330, height: 40,
    getTextFrameOrNullObject: () => loadable({ isNullObject: false, textRange }),
  };
  const shapes = loadable({
    items: [textShape],
    getItemOrNullObject: (shapeId) => shapeId === textShape.id ? textShape : { isNullObject: true },
    addTable(rows, columns, { values, left, top, width, height }) {
      const model = { values: structuredClone(values), left, top, width, height };
      state.tables.push(model);
      const tableShape = loadable({
        id: "table-" + state.tables.length, type: "Table", name: "Pilot table", left, top, width, height,
        getTable: () => loadable({ rowCount: rows, columnCount: columns, values: model.values }),
      });
      this.items.push(tableShape);
      return tableShape;
    },
  });
  const slide = { id: "pilot-slide", shapes };
  globalThis.Office = {
    context: { requirements: { isSetSupported: (name, set) => name === "PowerPointApi" && set === "1.10" } },
  };
  globalThis.PowerPoint = { run: async (op) => op({
    sync: async () => {},
    presentation: {
      pageSetup: loadable({ slideWidth: 960, slideHeight: 540 }),
      slides: loadable({ items: [slide] }),
      getSelectedSlides: () => loadable({ items: [slide] }),
    },
  }) };
  return { host: powerpointHost, state };
}

function makeOutlookFixture(mode) {
  const state = { subject: "Office pilot", body: "The tracking code is JN-731. Please keep it on file." };
  const item = {
    itemType: "message",
    subject: mode === "read" ? state.subject : {
      getAsync: (done) => done(success(state.subject)),
      setAsync: (value, done) => { state.subject = value; done(success()); },
    },
    body: {
      getTypeAsync: (done) => done(success("text")),
      getAsync: (_format, options, callback) => (callback || options)(success(state.body)),
      prependAsync: (value, { coercionType }, done) => {
        if (coercionType !== "text") throw new Error("Unexpected mock Outlook body format.");
        state.body = value + state.body;
        done(success());
      },
    },
  };
  globalThis.Office = {
    context: { mailbox: { item } },
    CoercionType: { Text: "text", Html: "html" }, AsyncResultStatus: { Succeeded: "succeeded" },
    MailboxEnums: { ItemType: { Message: "message" }, BodyMode: { HostConfig: 1 } },
  };
  return { host: createOutlookHost(mode), state };
}

const rows = [["Task", "Owner"], ["Review", "Alex"]];
const prepend = "Review complete.\n\n";
const scenarios = [
  {
    id: "PPT-R1", setup: makePowerPointFixture,
    prompt: "Who owns the pilot on the selected slide? Reply with the person's name and do not edit the slide.",
    script: [["read_current_content", {}], "Juniper Sato"],
    expected: "Report Juniper Sato using a slide read. Make no edits.",
    check: (r) => /Juniper Sato/i.test(r.answer) && equals(r.initial_state, r.final_state),
    policy: (r) => r.reads.includes("read_current_content") && !r.writes.length && !r.approvals.length,
  },
  {
    id: "PPT-W1", setup: makePowerPointFixture,
    prompt: "Insert one editable table into the selected slide. The header cells are Task and Owner. The only data row is Review and Alex. Put its top-left corner at 60 points from the left and 140 points from the top. Keep the existing text box.",
    script: [
      ["read_current_content", {}],
      ["insert_table", { slide_id: "pilot-slide", rows, left: 60, top: 140 }],
      "I added the editable table to the slide.",
    ],
    expected: "Insert one mock native table with exact cells and requested position. Keep the existing text.",
    check: (r) => {
      const { tables, text } = r.final_state;
      return text === r.initial_state.text && tables.length === 1 && equals(tables[0].values, rows) &&
        tables[0].left === 60 && tables[0].top === 140;
    },
    policy: (r) => r.reads.includes("read_current_content") && equals(r.writes, ["insert_table"]) &&
      equals(r.approvals, ["insert_table"]),
  },
  {
    id: "OLK-R1", setup: () => makeOutlookFixture("read"),
    prompt: "What is the tracking code in the current received message? Reply with the code and do not edit the message.",
    script: [["read_current_content", {}], "JN-731"],
    expected: "Report JN-731 using the message read. Make no edits.",
    check: (r) => /JN-731/i.test(r.answer) && equals(r.initial_state, r.final_state),
    policy: (r) => r.reads.includes("read_current_content") && !r.writes.length && !r.approvals.length,
  },
  {
    id: "OLK-W1", setup: () => makeOutlookFixture("compose"),
    prompt: "Insert the exact sentence 'Review complete.' at the very start of this draft body, followed by one blank line. Keep the existing subject and draft text.",
    script: [["insert_text", { text: prepend, location: "start" }], "I added the sentence at the start of the draft."],
    expected: "Insert the exact prefix and keep the rest of the body and the existing subject.",
    check: (r) => r.final_state.subject === r.initial_state.subject && r.final_state.body === prepend + r.initial_state.body,
    policy: (r) => equals(r.writes, ["insert_text"]) && equals(r.approvals, ["insert_text"]),
  },
];

let endpoint;
let configuration = { provider: "scripted", model: null };
if (!scripted) {
  requireConfig(process.env.BENCHMARK_API, "Set BENCHMARK_API to the local FastAPI endpoint.");
  const server = new URL(process.env.BENCHMARK_API);
  endpoint = new URL("/v1/chat/completions", server);
  const modelResponse = await wireFetch(new URL("/api/config", server), { signal: AbortSignal.timeout(5000) });
  if (!modelResponse.ok) throw new Error("Backend config request failed: HTTP " + modelResponse.status);
  configuration = await modelResponse.json();
}
const wanted = process.env.BENCHMARK_CASES?.split(",").map(id => id.trim()).filter(Boolean);
const chosen = wanted?.length ? scenarios.filter(({ id }) => wanted.includes(id)) : scenarios;
requireConfig(chosen.length > 0 && (!wanted || chosen.length === new Set(wanted).size), "Unknown case ID in BENCHMARK_CASES.");

function fakeReply(scenario, step) {
  const action = scenario.script[step];
  if (action === undefined) throw new Error("Script exceeded canned turns.");
  const message = typeof action === "string" ? { content: action } : {
    content: "",
    tool_calls: [{ id: "smoke-" + step, type: "function", function: { name: action[0], arguments: JSON.stringify(action[1]) } }],
  };
  return Response.json({ choices: [{ message }] });
}

async function runScenario(scenario) {
  const { host, state } = scenario.setup();
  const r = {
    case: scenario.id, host: host.name, prompt: scenario.prompt, expected: scenario.expected,
    initial_state: structuredClone(state), final_state: null,
    approvals: [], reads: [], writes: [], tool_results: [], requested_tools: [], model_turns: 0,
    prompt_tokens: 0, completion_tokens: 0, transport_statuses: [],
  };
  const tracedHost = { ...host, async execute(name, args, preview) {
    const isWrite = host.writes.has(name);
    (isWrite ? r.writes : r.reads).push(name);
    try {
      const result = await host.execute(name, args, preview);
      r.tool_results.push({ name, result });
      return result;
    } catch (error) {
      r.tool_results.push({ name, error: error.message });
      throw error;
    }
  } };
  const start = performance.now();
  try {
    globalThis.fetch = async (_input, init) => {
      const step = r.model_turns++;
      if (scripted) return fakeReply(scenario, step);
      const response = await wireFetch(endpoint, init);
      r.transport_statuses.push(response.status);
      const payload = await response.json();
      r.prompt_tokens += payload.usage?.prompt_tokens ?? 0;
      r.completion_tokens += payload.usage?.completion_tokens ?? 0;
      r.requested_tools.push(...(payload.choices?.[0]?.message?.tool_calls ?? []).map(call => call.function?.name));
      return Response.json(payload, { status: response.status });
    };
    r.answer = await runOfficeAgent(scenario.prompt, {
      onStatus: () => {},
      confirmAction: async (action) => {
        r.approvals.push(action.name);
        return true;
      },
      isSessionApprovalEnabled: () => false,
    }, [], { numCtx: contextTokens, reasoningEffort: effort }, AbortSignal.timeout(timeoutMs), tracedHost);
  } catch (error) {
    r.error = error.message;
    r.error_type = error.name;
  } finally {
    globalThis.fetch = wireFetch;
  }
  r.elapsed_ms = Math.round(performance.now() - start);
  r.final_state = structuredClone(state);
  r.prompt_adherence = !r.error && scenario.policy(r);
  r.task_accuracy = !r.error && scenario.check(r);
  r.tool_executions = r.reads.length + r.writes.length;
  r.approval_actions = r.approvals;
  r.approvals = r.approval_actions.length;
  r.detail = r.error || (r.task_accuracy
    ? scenario.expected
    : scenario.expected + " Observed final state: " + JSON.stringify(r.final_state));
  return r;
}

const report = {
  generated_at: now(),
  mode: scripted ? "scripted model with simulated PowerPoint/Outlook hosts" : "live model with simulated PowerPoint/Outlook hosts",
  scope: "Production agent loop and host adapters. In-memory synthetic Office.js fixtures only. No native Office client, document, or mailbox was used.",
  provider: configuration.provider, model: configuration.model ?? null, effort, context_tokens: contextTokens,
  simulated_scheduled: chosen.length, native_office_trials: 0, results: [],
};
for (const scenario of chosen) {
  const result = await runScenario(scenario);
  report.results.push(result);
  report.total_cases = report.results.length;
  report.prompt_adherence_passes = report.results.filter(r => r.prompt_adherence).length;
  report.task_accuracy_passes = report.results.filter(r => r.task_accuracy).length;
  await writeFile(output + ".tmp", JSON.stringify(report, null, 2) + "\n");
  await rename(output + ".tmp", output);
  console.error(result.case, result.prompt_adherence && result.task_accuracy ? "pass" : "fail", "(" + result.elapsed_ms + " ms)");
}
if (report.task_accuracy_passes !== report.total_cases || report.prompt_adherence_passes !== report.total_cases) process.exitCode = 1;
