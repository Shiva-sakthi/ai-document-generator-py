"""Shared Gemini API helper for Practical 1 and Practical 2."""

import getpass
import os
import sys
from google import genai
from google.genai import types

DEFAULT_MODEL = "gemini-3.5-flash-lite"


def resolve_api_key(offline: bool = False) -> str | None:
    """Return a Gemini API key from the environment or prompt, or None in offline mode."""
    if offline:
        return None

    env_key = (
        os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or ""
    ).strip()
    if env_key:
        return env_key

    if not sys.stdin.isatty():
        return None

    try:
        entered = getpass.getpass(
            "Enter Gemini API key (input hidden, or press Enter for offline demo mode): "
        ).strip()
    except (EOFError, KeyboardInterrupt):
        return None

    return entered or None


def generate_text(
    prompt: str,
    api_key: str,
    *,
    model: str = DEFAULT_MODEL,
    response_mime_type: str | None = None,
) -> str:
    """Send a prompt to Gemini and return the non-empty response text."""
    client = genai.Client(api_key=api_key)
    config = (
        types.GenerateContentConfig(response_mime_type=response_mime_type)
        if response_mime_type
        else None
    )
    response = client.models.generate_content(
        model=model,
        contents=prompt,
        config=config,
    )
    text = (response.text or "").strip()
    if not text:
        raise RuntimeError("Gemini returned an empty response.")
    return text
