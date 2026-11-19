"""Vertex AI transport for the agent's OpenAI-shaped chat messages."""

import asyncio
import os
import re
from contextlib import suppress
from functools import lru_cache
from threading import Lock
from typing import Any, Dict
from urllib.parse import quote

import httpx
from fastapi import HTTPException, Request

_auth_lock = Lock()
_cloud_scope = "https://www.googleapis.com/auth/cloud-platform"


@lru_cache(maxsize=1)
def _credentials():
    from google.auth import default

    credentials, _ = default(scopes=[_cloud_scope])
    return credentials


def _access_token() -> str:
    from google.auth.transport.requests import Request as AuthRequest

    with _auth_lock:
        credentials = _credentials()
        if not credentials.valid:
            request = AuthRequest()
            credentials.refresh(lambda *args, **kwargs: request(*args, **{**kwargs, "timeout": 10}))
        return credentials.token


async def chat_with_vertex(payload: Dict[str, Any], request: Request) -> Dict[str, Any]:
    project = os.getenv("VERTEX_PROJECT", "").strip()
    location = os.getenv("VERTEX_LOCATION", "global").strip()
    if not project or not re.fullmatch(r"[a-z0-9-]+", location) or not payload.get("model"):
        raise HTTPException(503, "Set VERTEX_PROJECT, VERTEX_LOCATION and VERTEX_MODEL.")

    hostname = "aiplatform.googleapis.com" if location == "global" else f"{location}-aiplatform.googleapis.com"
    endpoint = (
        f"https://{hostname}/v1/projects/{quote(project, safe='')}"
        f"/locations/{location}/endpoints/openapi/chat/completions"
    )

    async def generate():
        try:
            token = await asyncio.to_thread(_access_token)
        except ImportError as error:
            raise HTTPException(503, "Install the Vertex extra with uv sync --extra vertex.") from error
        except Exception as error:
            raise HTTPException(503, "Vertex authentication failed. Check Application Default Credentials.") from error
        async with httpx.AsyncClient(timeout=float(os.getenv("VERTEX_TIMEOUT_SECONDS", "180"))) as client:
            response = await client.post(endpoint, json=payload, headers={"Authorization": f"Bearer {token}"})
            response.raise_for_status()
            return response.json()

    task = asyncio.create_task(generate())
    try:
        while not task.done():
            await asyncio.wait({task}, timeout=0.2)
            if not task.done() and await request.is_disconnected():
                raise HTTPException(499, "Generation stopped by the user.")
        result = await task
        message = result["choices"][0]["message"]
        if not isinstance(message, dict) or not (message.get("content") or message.get("tool_calls")):
            raise ValueError("Missing completion content")
        return result
    except httpx.TimeoutException as error:
        raise HTTPException(504, "Vertex AI timed out while generating a response.") from error
    except httpx.HTTPStatusError as error:
        raise HTTPException(502, f"Vertex AI returned HTTP {error.response.status_code}. Check the model, region, and project permissions.") from error
    except httpx.RequestError as error:
        raise HTTPException(503, "Could not connect to Vertex AI.") from error
    except (KeyError, IndexError, TypeError, ValueError) as error:
        raise HTTPException(502, "Vertex AI returned an invalid or empty completion.") from error
    finally:
        if not task.done():
            task.cancel()
            with suppress(asyncio.CancelledError):
                await task
