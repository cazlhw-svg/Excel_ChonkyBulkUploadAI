from __future__ import annotations
import json, os, re
from typing import Any
from urllib.parse import urlparse

DEFAULT_HOST = "http://localhost:11434"

def _validated_host(host: str | None) -> str:
    host = (host or os.environ.get("AI_BASE_URL") or os.environ.get("OLLAMA_BASE_URL") or DEFAULT_HOST).strip()
    p = urlparse(host)
    if p.scheme not in ("http", "https") or not p.netloc:
        raise ValueError("OLLAMA_BASE_URL must be an http(s) URL")
    return host.rstrip("/")

def get_default_host() -> str:
    return _validated_host(None)

def get_default_model() -> str:
    return (os.environ.get("AI_MODEL") or os.environ.get("OLLAMA_MODEL") or "").strip()


def get_provider() -> str:
    v=(os.environ.get("AI_PROVIDER") or "ollama").strip().lower()
    return v if v in ("ollama","openai_compatible") else "ollama"

def is_local_host(host: str) -> bool:
    h=(urlparse(_validated_host(host)).hostname or "").lower()
    return h in ("localhost","127.0.0.1","::1") or h.endswith(".local")

def _openai_request(host, path, payload=None):
    import urllib.request
    url=_validated_host(host).rstrip("/") + path
    data=json.dumps(payload).encode() if payload is not None else None
    req=urllib.request.Request(url, data=data, headers={"Content-Type":"application/json", **({"Authorization":"Bearer "+os.environ["AI_API_KEY"]} if os.environ.get("AI_API_KEY") else {})})
    with urllib.request.urlopen(req, timeout=120) as r:
        return json.loads(r.read().decode("utf-8","replace"))

def get_client(host: str = DEFAULT_HOST):
    try:
        from ollama import Client
        return Client(host=_validated_host(host))
    except Exception:
        return None

def list_models(host: str = DEFAULT_HOST) -> list[dict]:
    if get_provider()=="openai_compatible":
        try:
            res=_openai_request(host,"/models")
            return [{"name":m.get("id"),"family":""} for m in res.get("data",[]) if m.get("id")]
        except Exception:
            return []
    client = get_client(host)
    if not client:
        return []
    try:
        res = client.list()
        models = res.get("models", []) if isinstance(res, dict) else getattr(res, "models", [])
        out = []
        for m in models:
            if isinstance(m, dict):
                name = m.get("name") or m.get("model")
                details = m.get("details", {}) or {}
            else:
                name = getattr(m, "model", None) or getattr(m, "name", None)
                details = getattr(m, "details", None) or {}
                if not isinstance(details, dict):
                    details = getattr(details, "__dict__", {}) if details else {}
            fam = ""
            if isinstance(details, dict):
                fam = (details.get("family") or details.get("families") or "")
                if isinstance(fam, list): fam = ",".join(fam)
            out.append({"name": name, "family": str(fam)})
        return [m for m in out if m.get("name")]
    except Exception:
        return []

def is_available(host: str = DEFAULT_HOST) -> bool:
    return len(list_models(host)) > 0 or _ping(host)

def _ping(host: str) -> bool:
    try:
        import urllib.request
        path="/models" if get_provider()=="openai_compatible" else "/api/tags"
        with urllib.request.urlopen(_validated_host(host) + path, timeout=1.5) as r:
            return r.status == 200
    except Exception:
        return False

def chat(host: str, model: str, messages: list[dict], format_schema: dict | None = None) -> str:
    if get_provider()=="openai_compatible":
        payload={"model":model,"messages":messages}
        if format_schema:
            payload["response_format"]={"type":"json_object"}
        res=_openai_request(host,"/chat/completions",payload)
        return ((res.get("choices") or [{}])[0].get("message") or {}).get("content","")
    client = get_client(host)
    if not client:
        raise RuntimeError("Ollama Python SDK not available")
    kwargs = {"model": model, "messages": messages}
    if format_schema:
        kwargs["format"] = format_schema
    res = client.chat(**kwargs)
    if isinstance(res, dict):
        return (res.get("message") or {}).get("content", "")
    msg = getattr(res, "message", None)
    return getattr(msg, "content", "") if msg else str(res)

ACTION_SCHEMA = {
    "type": "object",
    "properties": {
        "actions": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "action": {"type": "string"},
                    "params": {"type": "object"}
                },
                "required": ["action", "params"]
            }
        },
        "explanation": {"type": "string"}
    },
    "required": ["actions", "explanation"]
}

SYSTEM_PROMPT = """You convert user requests about an Excel/image bulk editor into structured actions.
Return ONLY JSON matching the schema. Use these actions and params:
- match_images: {id_column, name_column(optional), threshold(0-100), image_name_mode:"stem"|"full"}
- embed_images: {image_column, anchor_mode:"one_cell"|"stack", image_width_px(int)}
- resize_images: {max_size(int,optional), width(int,optional), height(int,optional), fit:"contain"|"cover"|"stretch", format:"JPEG"|"PNG"|"WEBP", quality(int)}
- rename_images: {pattern} (supports {id},{row},{filename},{ext})
- find_missing_photos: {}
- find_duplicates: {}
- replace_text: {column, find, replace}
- set_cell: {column, row_excel(int), value}
- filter_rows: {column, contains}
- export_workbook: {filename(optional)}
- export_package: {filename(optional)}
- undo_last: {}
Rules: never invent destructive actions. If request is unclear, return actions=[] and explain what is missing. Prefer safe defaults."""

def parse_command(host: str, model: str, user_text: str, context: dict) -> dict:
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT + "\nContext:\n" + json.dumps(context, ensure_ascii=False)},
        {"role": "user", "content": user_text},
    ]
    try:
        content = chat(host, model, messages, format_schema=ACTION_SCHEMA)
    except Exception:
        # fallback without schema
        content = chat(host, model, messages, format_schema=None)
    return _extract_json(content)

def _extract_json(text: str) -> dict:
    text = (text or "").strip()
    try:
        return json.loads(text)
    except Exception:
        pass
    m = re.search(r"\{.*\}", text, re.S)
    if m:
        try:
            return json.loads(m.group(0))
        except Exception:
            pass
    return {"actions": [], "explanation": text or "Could not parse response."}

def describe_image(host: str, model: str, image_path: str, prompt: str = "Describe this product/material image briefly.") -> str:
    if get_provider()=="openai_compatible":
        import base64, mimetypes
        mime=mimetypes.guess_type(image_path)[0] or "image/jpeg"
        with open(image_path,"rb") as fh: b64=base64.b64encode(fh.read()).decode()
        return chat(host, model, [{"role":"user","content":[{"type":"text","text":prompt},{"type":"image_url","image_url":{"url":f"data:{mime};base64,{b64}"}}]}])
    client = get_client(host)
    if not client:
        raise RuntimeError("Ollama not available")
    with open(image_path, "rb") as f:
        data = f.read()
    # ollama python accepts bytes or base64 depending version; try bytes
    res = client.chat(model=model, messages=[{"role":"user","content":prompt,"images":[data]}])
    if isinstance(res, dict):
        return (res.get("message") or {}).get("content","")
    msg = getattr(res, "message", None)
    return getattr(msg, "content", "") if msg else str(res)
