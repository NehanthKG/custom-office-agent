# Word Document Agent

This project contains a Microsoft Word task-pane add-in and a FastAPI service. The
task pane gives the model a small set of Office.js tools so it can inspect the
open document, search it, and propose edits. Read and search tools run directly
through Office.js. By default, each edit is paused for explicit user approval.
The task pane also offers an optional session-wide approval mode that can be
turned off at any time.

## Configure the model

Copy `.env.example` to `.env`, then replace `OLLAMA_BASE_URL` with the address
of the Ollama server when available. The example intentionally uses a placeholder.
The value must be reachable from the machine running this API; the Word add-in
does not connect directly to Ollama.

```bash
cp .env.example .env
```

Install the configured model on the Ollama server. The default model is
`qwen3.5:4b`; change `OLLAMA_MODEL` in `.env` if needed. The model must support
Ollama tool calling for the agent to use Word operations. `OLLAMA_NUM_CTX`
defaults to 20,480 tokens and is passed to the runtime for each request.

## Run locally

Start the API from this directory:

```bash
uv sync
uv run --env-file .env python -m uvicorn main:app --reload
```

The API listens at `http://127.0.0.1:8000`. Interactive API documentation is at
`http://127.0.0.1:8000/docs`.

In another terminal, start the Word add-in from `word_agent/`:

```bash
npm ci
npm run dev-server
```

The webpack dev server proxies `/api/*` requests to the FastAPI service. Sideload
`word_agent/manifest.xml` into Word to use the task pane.

If port 8000 is in use, add `--port 8001` to the FastAPI command and start the
add-in with `OFFICE_AGENT_API_URL=http://127.0.0.1:8001 npm run dev-server`.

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
- `GET /health` reports API availability and the configured model

Document text is sent to the configured Ollama endpoint when the agent invokes
the document-read tool. Keep the API and Ollama server on trusted networks.

## API test

```bash
uv run python -m unittest discover -s tests -v
```

## PowerPoint pilot

Sideload the separate manifest at word_agent/manifest-powerpoint.xml in a
PowerPoint client that supports PowerPointApi 1.10. Run the same FastAPI service
and webpack development server. Select one slide and ask for a summary or a
rewrite of a text box. The pilot checks the selected slide and previous shape
text before writing and reads the new text back after the change.

## Optional Vertex AI provider

Install the extra with `uv sync --extra vertex`. Configure Google Cloud
Application Default Credentials, enable Vertex AI in the target project, and
give the credential access to invoke the selected model. For local development,
Application Default Credentials can be set up with
`gcloud auth application-default login`. Set `LLM_PROVIDER=vertex`,
`VERTEX_PROJECT`, `VERTEX_LOCATION`, and `VERTEX_MODEL` in .env, then restart
the API. Select a Gemini model supported by the Vertex Chat Completions API in
that location. When enabled, requests and retrieved Office text go to that
Google Cloud project. Ollama is the default provider.

## Optional DeepSeek API provider

Create an API key in the [DeepSeek platform](https://platform.deepseek.com/).
Set these values in the backend `.env` file next to `main.py` and restart the
API with `uv run --env-file .env python -m uvicorn main:app --reload`.

```dotenv
LLM_PROVIDER=deepseek
DEEPSEEK_API_KEY=your-key-here
DEEPSEEK_MODEL=deepseek-flash
```

Reload the Office task pane to see the model name. For a quick test, select a
sentence in a sample document and ask the agent to summarize the selection.
DeepSeek runs with native thinking disabled and supports the Office tool loop.
Prompts and document text fetched by tools are sent to the hosted DeepSeek API.

## Benchmark

Run `node benchmarks/run.mjs` with Node 22.18 or newer and the add-in packages
installed to check the agent loop against scripted fixtures. Set `BENCHMARK_API`
to the FastAPI server URL to exercise a live model against the same fixtures.
The [benchmark runner](benchmarks/run.mjs) defines each scenario's expected
tool behavior and output. It reports prompt adherence, task accuracy, tool
use, and elapsed time. Pass a file path as the first argument to save the
JSON results. The benchmark uses a simulated Office host, so verify formatting
in Word and PowerPoint separately.
