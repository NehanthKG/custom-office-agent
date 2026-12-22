# Office Agent

Ask questions about an open Word document, PowerPoint slide or Outlook message.
The React task pane sends prompts and any content read by tools to a FastAPI
gateway, which calls the model you configure. Office.js applies edits in the
active application. By default, you review each proposed edit before it runs.

## 1. Set up a clean checkout

These commands use a Mac terminal. You need repository access, Git, [uv](https://docs.astral.sh/uv/getting-started/installation/)
and [Node.js with npm](https://nodejs.org/). Use Node 22.18+ with native TypeScript
support for the benchmark scripts. A tested combination is Python 3.12.15,
uv 0.13.0, Node 26.8.2 and npm 12.0.2.

```bash
git clone https://github.com/NehanthKG/custom-office-agent.git
cd custom-office-agent
git rev-parse HEAD
uv sync --locked --python 3.12
npm --prefix word_agent ci
```

Run the remaining commands from this folder, which contains `main.py`.
The nested `word_agent/` folder contains the frontend. The two lockfiles
recreate the dependencies in `.venv/` and `word_agent/node_modules/`.
Keep these generated folders and your private `.env` out of Git.

### Check the installation without Office or model credentials

```bash
uv run --locked python -m unittest discover -s tests -v
npm --prefix word_agent run build:dev
env -u BENCHMARK_API node benchmarks/run.mjs /tmp/word-scripted.json
BENCHMARK_SELF_CHECK=1 node benchmarks/run-powerpoint-outlook.mjs /tmp/office-scripted.json
```

Expect seven passing API tests, a successful webpack build, 12 passing Word
cases and four passing PowerPoint/Outlook cases. The two JSON reports include
the tool calls and final state for each simulated case. If the second script
is missing, check your revision. Commit `49fdb35` includes ten Word cases and
predates the Outlook adapter and the combined runner.

## 2. Connect a model

Copy the template once. The `-n` flag protects an existing configuration.

```bash
cp -n .env.example .env
```

For local inference, start [Ollama](https://ollama.com/download) on this Mac.
The example uses [qwen3.5:4b](https://ollama.com/library/qwen3.5:4b).
Run these checks on the model host.

```bash
ollama pull qwen3.5:4b
ollama list
curl -fsS http://127.0.0.1:11434/api/tags
```

For a separate model host, set `OLLAMA_BASE_URL` in `.env` to its reachable
base URL, without an API path. Check `/api/tags` from the Mac and set
`OLLAMA_MODEL` to the exact installed tag. Pick a model that supports tool
calls. The default context is 20,480 tokens. For a hosted model, follow the
[DeepSeek](#optional-deepseek-api-provider) or [Vertex AI](#optional-vertex-ai-provider)
instructions below and skip the Ollama commands.

## 3. Run both services

**Terminal 1** — start FastAPI from the repository root. Use the alternate
command in the Vertex section if you selected that provider.

```bash
uv run --locked --env-file .env python -m uvicorn main:app --reload
```

**Terminal 2** — start in the same repository root. The install command checks
for an existing certificate and generates one if needed. Review the macOS
Keychain prompt for the Office Add-ins development CA. Confirm that the
verification reports trusted access before starting webpack.

```bash
cd word_agent
npx office-addin-dev-certs install
npx office-addin-dev-certs verify
npm run dev-server
```

Leave both terminals running. Webpack serves the pane over HTTPS on port 3001
and proxies `/api` to FastAPI on port 8000. The local manifests use port 3001.
Use the source manifests below for development. The production build substitutes
a placeholder deployment URL.

### Check each connection

Run these in a third terminal after webpack finishes compiling.

```bash
curl -fsS http://127.0.0.1:8000/health
curl -fsS https://localhost:3001/api/config
curl -fsS https://localhost:3001/api/chat/completions \
  -H 'Content-Type: application/json' \
  -d '{"messages":[{"role":"user","content":"Reply with OK"}]}'
```

The first check should return `status` equal to `ok`. The second should show
your provider and model. Only the third sends a prompt to the provider. Look
for an answer in `choices[0].message.content`.

| Symptom | What to check |
| --- | --- |
| Office cannot load the add-in | Open `https://localhost:3001/taskpane.html` in a browser to check HTTPS. The pane needs Office to initialize. After renewing the certificate, restart webpack and reopen the add-in. |
| Model configuration unavailable | Check both GET requests above. If only the second fails, check the webpack terminal, certificate and proxy target. |
| Port 8000 is busy | Append `--port 8001` to the API command. In Terminal 2 use `OFFICE_AGENT_API_URL=http://127.0.0.1:8001 npm run dev-server`. Use 8001 for direct API checks and benchmarks. |
| Chat fails after configuration loads | Check the API terminal and the selected provider. For Ollama, verify the host is awake, the URL still works and the model tag matches. Restart FastAPI after editing `.env`. |

## 4. Load the add-in on a Mac

Open each Office app once, then quit it. In Finder press **Shift + Command + G**
and paste the appropriate folder path. Create the `wef` folder if needed.
Copy the XML file into that folder. Reopen the app, open a test file, and
select **Home → Add-ins**. See [Microsoft’s Mac sideload guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac).

| App | Manifest in this repository | Destination |
| --- | --- | --- |
| Word | [manifest.xml](word_agent/manifest.xml) | `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` |
| PowerPoint | [manifest-powerpoint.xml](word_agent/manifest-powerpoint.xml) | `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/` |

In Word, choose **word_agent** and use **Show Task Pane** on the Home ribbon
if prompted. Type “The review is due Friday.” in a new document and select
that sentence. Ask “Replace the selected sentence with ‘The review is due
Monday.’” Verify the preview, approve it, save and reopen the document.
Check that the sentence appears once with the new date. For slide and email
examples, see the [PowerPoint](#powerpoint-pilot) and [Outlook](#outlook-pilot) sections.


## Agent behavior

The model receives tools for reading the document or selection, searching, and
editing, including inspecting existing tables, updating one in place, and
inserting a new native Word table at the current cursor when appropriate. Table
updates and insertion use the Office.js Word table APIs (WordApi 1.3) and show
the existing and proposed cells for approval. Assistant replies render Markdown
headings, emphasis, lists, code, and tables in the task pane. The browser executes
Office.js tools so the agent works against the
currently open Word document rather than a copied document on the server. The
conversation is kept for follow-up prompts in browser session storage. The agent
can take up to 16 model turns or 18 tool executions per request; if it reaches that limit, it returns
a summary of confirmed work and remaining work. Large document reads and search
results are capped. By default, each write opens a confirmation dialog showing the proposed change. “Allow all this session” can auto-approve later edits until it is turned
off or the pane is closed.

Ollama defaults to a 20K token context. The tool caps
one document read at 20,000 characters (roughly 5,000 tokens), leaving context
for the request, tool definitions, and conversation. Very long documents or long
chat histories may need a larger context and more memory on the Ollama PC.

The completion endpoint accepts OpenAI-style tool definitions and translates
messages to Ollama's `/api/chat` tool-calling format:

- `POST /api/chat/completions` or `POST /v1/chat/completions`
- `POST /api/analyze` remains available for a simple one-shot analysis
- `GET /health` reports API availability and provider
- `GET /api/config` returns the active model and context settings

Document text is sent to the configured provider when the agent invokes
the document-read tool. Keep the API and Ollama server on trusted networks.

## PowerPoint pilot

Sideload the separate manifest at word_agent/manifest-powerpoint.xml in a
PowerPoint client that supports PowerPointApi 1.10. Run the same FastAPI service
and webpack development server. Select one slide and ask for a summary or a
rewrite of a text box. You can also ask the agent to append a slide, add a shape
or text box, or insert an editable PowerPoint table. A new slide uses a blank
layout when available and is selected so the agent can add content to it.
Shape and table previews show the target slide, placement, and proposed text.

Example prompt: “Add a blank slide with a rectangle labeled Ready at the top
and a two-column table below it. Use Feature and Status as the headers, and
put Export and Ready in the first data row.”

## Outlook pilot

Run the same local API and HTTPS development server as for Word. In a supported
Outlook client with a test mailbox, open the [custom add-ins dialog](https://aka.ms/olksideload).
Under **My add-ins**, choose **Add a custom add-in** → **Add from File** and select
[word_agent/manifest-outlook.xml](word_agent/manifest-outlook.xml). Open a received
message or a message compose window and select **Outlook Agent** from the add-ins menu.
Sideloading depends on the mailbox provider and tenant policy.
See [Microsoft's Outlook sideload instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing).

In read mode, ask for a summary of the current message. In compose mode, try
“Set the subject to Pilot review” or “Insert ‘Thanks for the update.’ at the start of this draft.”
The pane shows the proposed draft edit and checks the result against Outlook after applying it.
The pilot's mail tools cover the open item. Mail sending, mailbox search, attachments and
recipient changes are outside this tool set. Read requests can include quoted email in the
body sent to the configured model. Use synthetic mail for benchmark runs.

## Shared tool schema

All three apps use the same model completion endpoint and agent loop. The active
host advertises its tools as function names with JSON Schema argument definitions.
The loop validates tool requests before approval or execution. The host adapter
resolves the target and calls the relevant Office.js API.

| Shared tool | Hosts | Contract |
| --- | --- | --- |
| `read_current_content` | Word, PowerPoint, Outlook | No arguments. Returns `scope`, `text`, and `truncated`. Hosts can add fields such as slide shape IDs or the mail subject. |
| `insert_text` | Word, Outlook compose | Takes `text` and `location`. The advertised locations depend on the host. Both support `start`. |
| `insert_table` | Word, PowerPoint | Takes a rectangular string matrix in `rows`. PowerPoint also requires a slide ID and accepts optional geometry. |

Use [tool-schema.ts](word_agent/src/taskpane/tool-schema.ts) when defining tools.
Operations such as continuing a Word list, adding a PowerPoint slide, and setting
an Outlook subject remain host-specific. The adapter marks which tools require
write approval and which verify their own writes.

## Optional Vertex AI provider

Install the extra with `uv sync --locked --extra vertex`. Configure Google Cloud
Application Default Credentials, enable Vertex AI in the target project, and
give the credential access to invoke the selected model. For local development,
Application Default Credentials can be set up with
`gcloud auth application-default login`. Set `LLM_PROVIDER=vertex`,
`VERTEX_PROJECT`, `VERTEX_LOCATION`, and `VERTEX_MODEL` in `.env`. Start the API with
`uv run --locked --extra vertex --env-file .env python -m uvicorn main:app --reload`
so uv retains the optional dependencies. Select a Gemini model supported by the Vertex Chat Completions API in
that location. When enabled, requests and retrieved Office text go to that
Google Cloud project. Ollama is the default provider.

## Optional DeepSeek API provider

Create an API key in the [DeepSeek platform](https://platform.deepseek.com/).
Set these values in the backend `.env` file next to `main.py` and restart the
API with `uv run --locked --env-file .env python -m uvicorn main:app --reload`.

```dotenv
LLM_PROVIDER=deepseek
DEEPSEEK_API_KEY=your-key-here
DEEPSEEK_MODEL=deepseek-flash
```

Reload the Office task pane to see the model name. For a quick test, select a
sentence in a sample document and ask the agent to summarize the selection.
DeepSeek runs with native thinking disabled and supports the Office tool loop.
Prompts and document text fetched by tools are sent to the hosted DeepSeek API.

## Reproduce the benchmarks

The installation checks use scripted replies. To evaluate model decisions
on the same simulated hosts, start FastAPI, then run these from the repository
root with `BENCHMARK_SELF_CHECK` unset.

```bash
BENCHMARK_API=http://127.0.0.1:8000 node benchmarks/run.mjs /tmp/word-model.json
BENCHMARK_API=http://127.0.0.1:8000 node benchmarks/run-powerpoint-outlook.mjs /tmp/office-model.json
```

The live model handles 11 Word cases and four PowerPoint/Outlook cases.
The scripted Word suite adds one invalid-tool test (`tool_contract`).
The [Word runner](benchmarks/run.mjs) and [PowerPoint and Outlook runner](benchmarks/run-powerpoint-outlook.mjs)
score prompt adherence and task accuracy separately. A failed check returns a
nonzero exit code. Inspect the saved JSON for the failed case and its tool
calls. Record the commit, provider, exact model tag, context and effort with
each result. The original desktop pilot used `smtek/Qwen3.8-27B:Q3_K_XL-16gb`,
20,480 tokens and medium effort. The quick-start model is smaller, and model
responses can vary between runs.

For a desktop comparison with Spark SIA, follow the [Word test plan](benchmarks/word-live-test-plan.md).
It links to a sample document, the prompts and a blank results workbook.

The [compact KPI workbook](benchmarks/word-live-results-kpis-compact.xlsx)
keeps Word, PowerPoint and Outlook cases and results on one **Runs** tab.
Filter **addin** for Custom Office Agent or Spark SIA, **Office application
used** for the host, and **Evaluation group** for Desktop. **Setup**,
**Exact prompt** and **Pass condition** define the case. **Observed outcome**
describes each record, and **Case outcome by add-in** reports whether at least
one execution was verified. **Evidence source** distinguishes the earlier SIA
Word pilot from the SIA follow-up. The same sheet records simulated and adapter
checks under their own evaluation groups. Outlook has no recorded desktop
results, and the SIA Word approval-decline case remains inconclusive.

Use the same starting file, selection
and prompt in each add-in. Start a new chat for every attempt, save a separate
copy and inspect the result alongside the reply. For example, create an empty
two-column Word table and ask “Fill the existing table with headers Feature
and Status and one row containing Word Agent and Ready.” Check that the
original table has the four requested cells and the table count is unchanged.
Record the number of attempts per add-in. The scripts above only simulate Office.
