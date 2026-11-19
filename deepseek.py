"""Send the agent's chat completions to the hosted DeepSeek API."""

import asyncio
import os
from contextlib import suppress
from typing import Any, Dict

import httpx
from fastapi import HTTPException, Request


async def chat_with_deepseek(payload: Dict[str, Any], request: Request) -> Dict[str, Any]:
    api_key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    if not api_key:
        raise HTTPException(503, "Set DEEPSEEK_API_KEY in the backend environment.")
    if not payload.get("model"):
        raise HTTPException(503, "Set DEEPSEEK_MODEL to a DeepSeek chat model.")

    # DeepSeek thinking mode requires reasoning_content on replayed tool calls.
    # Non-thinking mode accepts the agent's existing tool-call history.
    body = {**payload, "thinking": {"type": "disabled"}}
    try:
        async with httpx.AsyncClient(timeout=180) as client:
            task = asyncio.create_task(client.post(
                "https://api.deepseek.com/chat/completions",
                json=body,
                headers={"Authorization": f"Bearer {api_key}"},
            ))
            try:
                while not task.done():
                    await asyncio.wait({task}, timeout=0.2)
                    if not task.done() and await request.is_disconnected():
                        raise HTTPException(499, "Generation stopped by the user.")
                response = await task
            finally:
                if not task.done():
                    task.cancel()
                    with suppress(asyncio.CancelledError):
                        await task
        response.raise_for_status()
        result = response.json()
        message = result["choices"][0]["message"]
        if not isinstance(message, dict) or not (message.get("content") or message.get("tool_calls")):
            raise ValueError("Missing completion content")
        return result
    except httpx.TimeoutException as error:
        raise HTTPException(504, "DeepSeek timed out while generating a response.") from error
    except httpx.HTTPStatusError as error:
        status = error.response.status_code
        detail = {
            401: "Check DEEPSEEK_API_KEY.",
            402: "Check your DeepSeek API balance.",
            429: "The API rate limit was reached. Try again later.",
        }.get(status, "Check DEEPSEEK_MODEL and the DeepSeek API status.")
        raise HTTPException(502, f"DeepSeek returned HTTP {status}. {detail}") from error
    except httpx.RequestError as error:
        raise HTTPException(503, "Could not connect to DeepSeek.") from error
    except (KeyError, IndexError, TypeError, ValueError) as error:
        raise HTTPException(502, "DeepSeek returned an invalid or empty completion.") from error
