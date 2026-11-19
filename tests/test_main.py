import json
import unittest
from unittest.mock import ANY, AsyncMock, patch

import httpx
from fastapi.testclient import TestClient

from main import app


class ApiTests(unittest.TestCase):
    def setUp(self):
        self.client = TestClient(app)


    def test_openai_compatible_chat_completion_forwards_to_ollama(self):
        ollama_result = {
            "answer": "A short summary.",
            "model": "qwen3.5:4b",
            "prompt_tokens": 12,
            "completion_tokens": 4,
        }
        with patch("main.chat_with_ollama", new=AsyncMock(return_value=ollama_result)) as chat:
            response = self.client.post(
                "/v1/chat/completions",
                json={
                    "model": "Qwen-3",
                    "messages": [{"role": "user", "content": "Summarize this document."}],
                    "temperature": 0.2,
                    "max_tokens": 64,
                },
            )

        self.assertEqual(response.status_code, 200)
        body = response.json()
        self.assertEqual(body["choices"][0]["message"]["content"], "A short summary.")
        self.assertEqual(body["usage"]["total_tokens"], 16)
        chat.assert_awaited_once_with(
            "qwen3.5:4b",
            [{"role": "user", "content": "Summarize this document."}],
            0.2,
            64,
            None,
            None,
            False,
            ANY,
        )

    def test_chat_completion_forwards_tool_definitions_and_tool_results(self):
        ollama_result = {
            "answer": "",
            "tool_calls": [{
                "function": {
                    "name": "read_document",
                    "arguments": {},
                },
            }],
            "model": "qwen3.5:4b",
            "prompt_tokens": 12,
            "completion_tokens": 4,
        }
        tool_definition = {
            "type": "function",
            "function": {
                "name": "read_document",
                "description": "Read the current document.",
                "parameters": {"type": "object", "properties": {}},
            },
        }
        with patch("main.chat_with_ollama", new=AsyncMock(return_value=ollama_result)) as chat:
            response = self.client.post(
                "/api/chat/completions",
                json={
                    "messages": [
                        {"role": "assistant", "content": "", "tool_calls": [{
                            "id": "call_1",
                            "type": "function",
                            "function": {
                                "name": "read_document",
                                "arguments": "{}",
                            },
                        }]},
                        {
                            "role": "tool",
                            "tool_call_id": "call_1",
                            "name": "read_document",
                            "content": "{\"text\":\"Hello\"}",
                        },
                        {"role": "user", "content": "Summarize it."},
                    ],
                    "tools": [tool_definition],
                },
            )

        self.assertEqual(response.status_code, 200)
        body = response.json()
        self.assertEqual(body["choices"][0]["finish_reason"], "tool_calls")
        self.assertEqual(
            body["choices"][0]["message"]["tool_calls"][0]["function"],
            {"name": "read_document", "arguments": "{}"},
        )
        messages, forwarded_tools = chat.await_args.args[1], chat.await_args.args[4]
        self.assertEqual(messages[0]["tool_calls"][0]["function"]["arguments"], {})
        self.assertEqual(messages[1]["tool_name"], "read_document")
        self.assertEqual(forwarded_tools, [tool_definition])

    def test_chat_completion_returns_tool_call_as_openai_compatible_json(self):
        ollama_result = {
            "answer": "",
            "tool_calls": [{
                "function": {
                    "name": "search_document",
                    "arguments": {"query": "deadline"},
                },
            }],
            "model": "qwen3.5:4b",
            "prompt_tokens": 7,
            "completion_tokens": 3,
        }
        with patch("main.chat_with_ollama", new=AsyncMock(return_value=ollama_result)):
            response = self.client.post(
                "/v1/chat/completions",
                json={"messages": [{"role": "user", "content": "Find deadlines"}]},
            )

        self.assertEqual(response.status_code, 200)
        body = response.json()
        self.assertEqual(body["choices"][0]["finish_reason"], "tool_calls")
        function = body["choices"][0]["message"]["tool_calls"][0]["function"]
        self.assertEqual(function["name"], "search_document")
        self.assertEqual(function["arguments"], "{\"query\":\"deadline\"}")


    def test_document_analysis_includes_document_and_question(self):
        ollama_result = {
            "answer": "The document is about quarterly results.",
            "model": "qwen3.5:4b",
            "prompt_tokens": 20,
            "completion_tokens": 8,
        }
        with patch("main.chat_with_ollama", new=AsyncMock(return_value=ollama_result)) as chat:
            response = self.client.post(
                "/api/analyze",
                json={"document_text": "Quarterly sales increased.", "question": "Summarize it."},
            )

        self.assertEqual(response.status_code, 200)
        self.assertEqual(
            response.json(),
            {
                "answer": "The document is about quarterly results.",
                "model": "qwen3.5:4b",
            },
        )
        messages = chat.await_args.args[1]
        self.assertIn("Summarize it.", messages[1]["content"])
        self.assertIn("Quarterly sales increased.", messages[1]["content"])


    def test_vertex_preserves_tool_id_and_thought_signature_on_round_trip(self):
        signature = {"google": {"thought_signature": "fixture-signature"}}
        tool_call = {
            "id": "provider-call-1",
            "type": "function",
            "function": {"name": "read_document", "arguments": "{}"},
            "extra_content": signature,
        }
        upstream = {"choices": [{"message": {"role": "assistant", "tool_calls": [tool_call]}}]}
        with patch("main.LLM_PROVIDER", "vertex"), patch("main.VERTEX_MODEL", "google/gemini-fixture"), \
                patch("main.chat_with_vertex", new=AsyncMock(return_value=upstream)) as chat:
            config = self.client.get("/api/config").json()
            response = self.client.post("/v1/chat/completions", json={
                "model": "ignored-client-model",
                "reasoning_effort": "low",
                "messages": [
                    {"role": "user", "content": "Read it."},
                    {"role": "assistant", "tool_calls": [tool_call]},
                    {"role": "tool", "tool_call_id": "provider-call-1", "content": "{}"},
                ],
            })
        self.assertEqual(config["provider"], "vertex")
        self.assertEqual(config["model"], "google/gemini-fixture")
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json(), upstream)
        payload = chat.await_args.args[0]
        self.assertEqual(payload["model"], "google/gemini-fixture")
        self.assertEqual(payload["reasoning_effort"], "low")
        self.assertEqual(payload["messages"][1]["tool_calls"][0], tool_call)
        self.assertEqual(payload["messages"][2]["tool_call_id"], "provider-call-1")


    def test_deepseek_round_trips_a_word_tool_call(self):
        tool = {"type": "function", "function": {
            "name": "read_selection",
            "description": "Read the selected Word text.",
            "parameters": {"type": "object", "properties": {}},
        }}
        tool_call = {"id": "deepseek-call-1", "type": "function", "function": {
            "name": "read_selection", "arguments": "{}",
        }}
        result = {"role": "tool", "tool_call_id": "deepseek-call-1", "content": "Quarterly sales grew."}
        sent = []

        def respond(request):
            self.assertEqual(str(request.url), "https://api.deepseek.com/chat/completions")
            self.assertEqual(request.headers["Authorization"], "Bearer fixture-key")
            body = json.loads(request.content)
            sent.append(body)
            self.assertEqual(body["model"], "deepseek-flash")
            self.assertEqual(body["thinking"], {"type": "disabled"})
            if len(sent) == 1:
                self.assertEqual(body["tools"], [tool])
                message = {"role": "assistant", "content": None, "tool_calls": [tool_call]}
            else:
                self.assertEqual(body["messages"][-2]["tool_calls"], [tool_call])
                self.assertEqual(body["messages"][-1], result)
                message = {"role": "assistant", "content": "Sales increased this quarter."}
            return httpx.Response(200, json={"choices": [{"message": message}]})

        async_client = httpx.AsyncClient
        messages = [{"role": "user", "content": "Summarize my selection."}]
        with patch("main.LLM_PROVIDER", "deepseek"), patch("main.DEEPSEEK_MODEL", "deepseek-flash"), \
                patch.dict("os.environ", {"DEEPSEEK_API_KEY": "fixture-key"}), \
                patch("deepseek.httpx.AsyncClient", side_effect=lambda **options: async_client(
                    transport=httpx.MockTransport(respond), **options
                )):
            config = self.client.get("/api/config").json()
            first = self.client.post("/api/chat/completions", json={"messages": messages, "tools": [tool]})
            self.assertEqual(first.status_code, 200)
            assistant = first.json()["choices"][0]["message"]
            second = self.client.post("/api/chat/completions", json={
                "messages": [*messages, {**assistant, "content": ""}, {**result, "name": "read_selection"}],
                "tools": [tool],
            })
        self.assertEqual(config["model"], "deepseek-flash")
        self.assertEqual(config["provider"], "deepseek")
        self.assertEqual(second.status_code, 200)
        self.assertEqual(second.json()["choices"][0]["message"]["content"], "Sales increased this quarter.")


    def test_chat_completion_rejects_streaming_requests(self):
        response = self.client.post(
            "/v1/chat/completions",
            json={"messages": [{"role": "user", "content": "Hello"}], "stream": True},
        )

        self.assertEqual(response.status_code, 400)


if __name__ == "__main__":
    unittest.main()
