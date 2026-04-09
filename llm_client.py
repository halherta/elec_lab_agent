"""
llm_client.py
Multi-provider LLM client with streaming support.
Providers: Anthropic (Claude), OpenAI (ChatGPT), Google (Gemini),
           Jan (local OpenAI-compatible), Ollama (local)
All raw I/O is logged to .log/<timestamp>.log
"""

import os
import json
import time
import datetime
from pathlib import Path
from typing import Generator
from dotenv import load_dotenv

load_dotenv()

_here_llm = Path(__file__).resolve().parent

def _resolve_log_dir() -> Path:
    raw = os.getenv("LOG_DIR", "").strip()
    if raw:
        p = Path(raw)
        d = p if p.is_absolute() else _here_llm / p
    else:
        d = _here_llm / ".log"
    d.mkdir(parents=True, exist_ok=True)
    return d

LOG_DIR = _resolve_log_dir()


# ─── Logger ────────────────────────────────────────────────────────────────────

def _log(session_id: str, role: str, content: str, provider: str, model: str):
    log_file = LOG_DIR / f"{session_id}.log"
    ts = datetime.datetime.now().isoformat()
    with open(log_file, "a", encoding="utf-8") as f:
        f.write(f"\n{'='*70}\n")
        f.write(f"[{ts}]  PROVIDER={provider}  MODEL={model}  ROLE={role}\n")
        f.write(f"{'='*70}\n")
        f.write(content)
        f.write("\n")


# ─── Provider definitions ──────────────────────────────────────────────────────

PROVIDERS = {
    "Anthropic – Claude Sonnet 4.6": {
        "provider": "anthropic",
        "model":    "claude-sonnet-4-6", #-20250514",
    },
    "Anthropic – Claude Opus 4.6": {
        "provider": "anthropic",
        "model":    "claude-opus-4-6", #-20250514",
    },
    "OpenAI – GPT-4o": {
        "provider": "openai",
        "model":    "gpt-4o",
    },
    "OpenAI – GPT-4o mini": {
        "provider": "openai",
        "model":    "gpt-4o-mini",
    },
    "Google – Gemini 1.5 Pro": {
        "provider": "gemini",
        "model":    "gemini-1.5-pro",
    },
    "Google – Gemini 2.0 Flash": {
        "provider": "gemini",
        "model":    "gemini-2.0-flash",
    },
    "Jan (local) – Custom model": {
        "provider": "jan",
        "model":    "custom",
    },
    "Ollama (local) – Custom model": {
        "provider": "ollama",
        "model":    "custom",
    },
}


def provider_list() -> list[str]:
    return list(PROVIDERS.keys())


# ─── Streaming generators ──────────────────────────────────────────────────────

def _stream_anthropic(system: str, user: str, model: str,
                      session_id: str) -> Generator[str, None, None]:
    import anthropic
    api_key = os.getenv("ANTHROPIC_API_KEY", "")
    client  = anthropic.Anthropic(api_key=api_key)
    _log(session_id, "system", system, "anthropic", model)
    _log(session_id, "user",   user,   "anthropic", model)
    collected = []
    with client.messages.stream(
        model      = model,
        max_tokens = 16000,
        system     = system,
        messages   = [{"role": "user", "content": user}],
    ) as stream:
        for text in stream.text_stream:
            collected.append(text)
            yield text
    full = "".join(collected)
    _log(session_id, "assistant", full, "anthropic", model)


def _stream_openai(system: str, user: str, model: str, base_url: str | None,
                   api_key: str, session_id: str) -> Generator[str, None, None]:
    from openai import OpenAI
    client = OpenAI(api_key=api_key, base_url=base_url)
    _log(session_id, "system", system, base_url or "openai", model)
    _log(session_id, "user",   user,   base_url or "openai", model)
    collected = []
    stream = client.chat.completions.create(
        model    = model,
        messages = [
            {"role": "system",  "content": system},
            {"role": "user",    "content": user},
        ],
        stream   = True,
        max_tokens = 16000,
    )
    for chunk in stream:
        delta = chunk.choices[0].delta.content or ""
        if delta:
            collected.append(delta)
            yield delta
    full = "".join(collected)
    _log(session_id, "assistant", full, base_url or "openai", model)


def _stream_gemini(system: str, user: str, model: str,
                   session_id: str) -> Generator[str, None, None]:
    import google.generativeai as genai
    api_key = os.getenv("GOOGLE_API_KEY", "")
    genai.configure(api_key=api_key)
    gmodel = genai.GenerativeModel(
        model_name        = model,
        system_instruction= system,
        generation_config = genai.GenerationConfig(max_output_tokens=8192),
    )
    _log(session_id, "system", system, "gemini", model)
    _log(session_id, "user",   user,   "gemini", model)
    collected = []
    response  = gmodel.generate_content(user, stream=True)
    for chunk in response:
        text = chunk.text if hasattr(chunk, "text") else ""
        if text:
            collected.append(text)
            yield text
    full = "".join(collected)
    _log(session_id, "assistant", full, "gemini", model)


def _stream_ollama(system: str, user: str, model: str,
                   session_id: str) -> Generator[str, None, None]:
    import requests
    base_url = os.getenv("OLLAMA_API_BASE", "http://localhost:11434")
    url      = f"{base_url.rstrip('/')}/api/chat"
    payload  = {
        "model":    model,
        "messages": [
            {"role": "system", "content": system},
            {"role": "user",   "content": user},
        ],
        "stream": True,
    }
    _log(session_id, "system", system, "ollama", model)
    _log(session_id, "user",   user,   "ollama", model)
    collected = []
    with requests.post(url, json=payload, stream=True, timeout=120) as resp:
        resp.raise_for_status()
        for line in resp.iter_lines():
            if line:
                data  = json.loads(line)
                token = data.get("message", {}).get("content", "")
                if token:
                    collected.append(token)
                    yield token
    full = "".join(collected)
    _log(session_id, "assistant", full, "ollama", model)


# ─── Public streaming function ─────────────────────────────────────────────────

def stream_llm(
    provider_name: str,
    system_prompt: str,
    user_prompt:   str,
    custom_model:  str = "",
    session_id:    str = "",
) -> Generator[str, None, None]:
    """
    Unified streaming function. Yields text tokens as they arrive.
    `provider_name` must be one of the keys in PROVIDERS dict,
    or a raw "provider:model" string for custom configurations.
    """
    if not session_id:
        session_id = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    cfg      = PROVIDERS.get(provider_name, {})
    provider = cfg.get("provider", "anthropic")
    model    = custom_model if custom_model else cfg.get("model", "")

    if provider == "anthropic":
        yield from _stream_anthropic(system_prompt, user_prompt, model, session_id)

    elif provider == "openai":
        api_key = os.getenv("OPENAI_API_KEY", "")
        yield from _stream_openai(system_prompt, user_prompt, model, None, api_key, session_id)

    elif provider == "gemini":
        yield from _stream_gemini(system_prompt, user_prompt, model, session_id)

    elif provider == "jan":
        base_url = os.getenv("JAN_API_BASE", "http://localhost:1337/v1")
        api_key  = os.getenv("JAN_API_KEY", "jan-local")
        if not model or model == "custom":
            model = custom_model or "llama3"
        yield from _stream_openai(system_prompt, user_prompt, model, base_url, api_key, session_id)

    elif provider == "ollama":
        if not model or model == "custom":
            model = custom_model or "llama3"
        yield from _stream_ollama(system_prompt, user_prompt, model, session_id)

    else:
        raise ValueError(f"Unknown provider: {provider}")


def collect_stream(generator: Generator[str, None, None]) -> str:
    """Collect a stream generator into a single string."""
    return "".join(generator)
