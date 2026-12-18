# -*- coding: utf-8 -*-
"""Minimal OpenAI-compatible chat client for template batch generation.

Configuration is read from environment variables (or an optional JSON file
pointed to by ATF_LLM_CONFIG):

    ATF_LLM_BASE_URL   e.g. https://api.deepseek.com/v1
    ATF_LLM_API_KEY    bearer token (optional for local endpoints)
    ATF_LLM_MODEL      model id
    ATF_LLM_TIMEOUT    request timeout seconds (default 300)
    ATF_LLM_MAX_TOKENS max output tokens, 0 disables the field (default 32768)

OPENAI_* / DEEPSEEK_API_KEY are accepted as fallbacks. No credentials are
written to logs or generated files.
"""
from __future__ import annotations

import copy
import json
import os
import re
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path


class ChatError(RuntimeError):
    pass


@dataclass
class ChatResult:
    text: str
    finish_reason: str = ""
    usage: dict | None = None
    model: str = ""
    raw: dict | None = None


def _env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def _read_json_config() -> dict:
    path = _env("ATF_LLM_CONFIG")
    if not path:
        return {}
    try:
        payload = json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception as exc:  # noqa: BLE001
        raise ChatError(f"cannot read ATF_LLM_CONFIG: {exc}") from exc
    if not isinstance(payload, dict):
        raise ChatError("ATF_LLM_CONFIG must contain a JSON object")
    inner = payload.get("llm")
    return dict(inner) if isinstance(inner, dict) else payload


def _as_int(value, default: int) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return default


def load_config(override: dict | None = None, model_id: str = "") -> dict:
    file_cfg = _read_json_config()
    base_url = (
        _env("ATF_LLM_BASE_URL")
        or _env("OPENAI_BASE_URL")
        or str(file_cfg.get("base_url") or "")
        or ("https://api.deepseek.com/v1" if _env("DEEPSEEK_API_KEY") else "")
    ).rstrip("/")
    api_key = (
        _env("ATF_LLM_API_KEY")
        or _env("OPENAI_API_KEY")
        or _env("DEEPSEEK_API_KEY")
        or str(file_cfg.get("api_key") or "")
    )
    model = (
        model_id
        or _env("ATF_LLM_MODEL")
        or _env("OPENAI_MODEL")
        or str(file_cfg.get("model") or "")
    )
    timeout = _as_int(
        _env("ATF_LLM_TIMEOUT") or file_cfg.get("timeout") or 300, 300)
    max_tokens = _as_int(
        _env("ATF_LLM_MAX_TOKENS") or file_cfg.get("max_tokens") or 32768, 32768)
    llm = {
        "configured": bool(base_url and model),
        "base_url": base_url,
        "api_key": api_key,
        "model": model,
        "timeout": max(1, timeout),
        "max_tokens": max(0, max_tokens),
    }
    cfg = {"llm": llm}
    if override:
        merged = copy.deepcopy(cfg)
        llm_override = override.get("llm") if isinstance(override, dict) else None
        if isinstance(llm_override, dict):
            merged["llm"].update(llm_override)
        elif isinstance(override, dict):
            merged["llm"].update(override)
        return merged
    return cfg


def chat(prompt: str, cfg: dict | None = None, timeout: int | None = None,
         return_metadata: bool = False, **kwargs) -> ChatResult | str:
    cfg = copy.deepcopy(cfg if cfg is not None else load_config())
    llm = cfg.get("llm") if isinstance(cfg, dict) else None
    if not isinstance(llm, dict) or not llm.get("base_url") or not llm.get("model"):
        raise ChatError("LLM is not configured (set ATF_LLM_BASE_URL and ATF_LLM_MODEL)")
    base_url = str(llm["base_url"]).rstrip("/")
    url = base_url if base_url.endswith("/chat/completions") else base_url + "/chat/completions"
    body = {
        "model": llm["model"],
        "messages": [{"role": "user", "content": prompt}],
        "stream": False,
    }
    if "temperature" in llm and llm.get("temperature") is not None:
        body["temperature"] = llm["temperature"]
    max_tokens = _as_int(llm.get("max_tokens"), 0)
    if max_tokens > 0:
        body["max_tokens"] = max_tokens
    headers = {"Content-Type": "application/json", "Accept": "application/json"}
    if llm.get("api_key"):
        headers["Authorization"] = f"Bearer {llm['api_key']}"
    request = urllib.request.Request(
        url, data=json.dumps(body).encode("utf-8"), headers=headers, method="POST")
    effective_timeout = timeout or _as_int(llm.get("timeout"), 300)
    try:
        with urllib.request.urlopen(request, timeout=effective_timeout) as response:
            raw = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            detail = exc.read().decode("utf-8", errors="replace")[:1000]
        except Exception:  # noqa: BLE001
            pass
        raise ChatError(f"LLM HTTP {exc.code}: {detail}") from exc
    except Exception as exc:  # noqa: BLE001
        raise ChatError(f"LLM request failed: {exc}") from exc

    try:
        choice = raw["choices"][0]
        message = choice.get("message") or {}
        text = message.get("content") or ""
        if isinstance(text, list):
            text = "".join(str(part.get("text") or "") for part in text if isinstance(part, dict))
        result = ChatResult(
            text=str(text),
            finish_reason=str(choice.get("finish_reason") or ""),
            usage=raw.get("usage"),
            model=str(raw.get("model") or llm.get("model") or ""),
            raw=raw,
        )
    except Exception as exc:  # noqa: BLE001
        raise ChatError(f"unexpected LLM response shape: {exc}") from exc
    return result if return_metadata else result.text


def robust_json_parse(raw: str):
    """Parse JSON from a model response that may include markdown fences/prose."""
    if isinstance(raw, (dict, list)):
        return raw
    if not isinstance(raw, str):
        return None
    text = raw.strip().lstrip("\ufeff")
    if not text:
        return None
    candidates = [text]
    for match in re.finditer(r"```(?:json)?\s*([\s\S]*?)```", text, re.IGNORECASE):
        block = match.group(1).strip()
        if block:
            candidates.append(block)
    for source in (text, *candidates[1:]):
        for start_ch, end_ch in (("{", "}"), ("[", "]")):
            start = source.find(start_ch)
            if start < 0:
                continue
            candidate = _first_balanced(source, start, start_ch, end_ch)
            if not candidate:
                continue
            try:
                return json.loads(candidate, strict=False)
            except json.JSONDecodeError:
                continue
    for candidate in candidates:
        try:
            return json.loads(candidate, strict=False)
        except json.JSONDecodeError:
            continue
    return None


def _first_balanced(text: str, start: int, open_ch: str, close_ch: str) -> str | None:
    depth = 0
    in_string = False
    escaped = False
    for idx in range(start, len(text)):
        ch = text[idx]
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return text[start:idx + 1]
    return None
