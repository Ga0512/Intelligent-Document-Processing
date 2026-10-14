import json
import os
import re
import time
from pathlib import Path
from openai import OpenAI, RateLimitError, APIStatusError
from ..cost import track as track_cost


def _load_key(path: Path) -> str:
    text = path.read_text()
    m = re.search(r"OPENROUTER_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("OPENROUTER_API_KEY not found in .env")
    return m.group(1)


_DEFAULT_MODEL = "google/gemini-2.5-flash"


def run(pages: list[dict], system_prompt: str,
        model: str | None = None, doc_path: str = None) -> list[dict]:
    api_key = _load_key(Path(".env"))
    client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=api_key)
    model = model or _DEFAULT_MODEL

    partial_path = Path(doc_path + ".run") if doc_path else None

    results = []
    for i, pg in enumerate(pages):
        print(f"  Classifying page {pg['index']+1}...", flush=True)
        parsed = _classify_with_retry(client, pg, system_prompt, model, 0)
        results.append(parsed)
        if partial_path:
            partial_path.write_text(json.dumps(results, indent=2))
    return results


def _classify_with_retry(client: OpenAI, pg: dict, base_prompt: str,
                          model: str, depth: int = 0) -> dict:
    prompt = base_prompt
    if depth > 0:
        prompt += ("\n\nRETRY: Last attempt returned 0 elements. "
                   "You MUST include ALL content. Return a flat JSON "
                   'with key "elements" containing a list of typed blocks. '
                   "Do NOT return empty elements.")
    for attempt in range(5):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "user", "content": f"{prompt}\n\nPAGE:\n{pg['markdown']}"},
                ],
                temperature=0.0,
                max_tokens=16384,
            )
            text = resp.choices[0].message.content or ""
            usage = getattr(resp, "usage", None)
            if usage:
                track_cost().add_classify(usage.prompt_tokens, usage.completion_tokens)
            parsed = _parse_json(text)
            if _has_elements(parsed) or depth >= 2:
                return parsed
            print(f"    -> 0 elements, retrying (attempt {depth+1})...", flush=True)
            return _classify_with_retry(client, pg, base_prompt, model, depth + 1)
        except RateLimitError as e:
            if attempt < 4:
                wait = 2 ** attempt
                print(f"  Page {pg['index']+1}: rate limited, retrying in {wait}s... (attempt {attempt+1}/5)")
                time.sleep(wait)
                continue
            raise e
        except (APIStatusError, Exception) as e:
            status = getattr(e, 'status_code', 0) or getattr(e, 'code', 0)
            if status == 402:
                raise
            if status in (500, 502, 503) and attempt < 4:
                wait = 2 ** attempt
                print(f"  Page {pg['index']+1}: {status}, retrying in {wait}s... (attempt {attempt+1}/5)")
                time.sleep(wait)
                continue
            raise e
    return {"elements": []}


def _has_elements(parsed: dict) -> bool:
    if "elements" in parsed and len(parsed["elements"]) > 0:
        return True
    if "sections" in parsed and len(parsed["sections"]) > 0:
        return True
    return False


def extract(system_prompt: str, user_prompt: str, doc_path: str = "",
            model: str | None = None) -> str:
    api_key = _load_key(Path(".env"))
    client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=api_key)
    model = model or _DEFAULT_MODEL
    for attempt in range(3):
        try:
            resp = client.chat.completions.create(
                model=model,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0.0,
                max_tokens=4096,
            )
            usage = getattr(resp, "usage", None)
            if usage:
                track_cost().add_extract(usage.prompt_tokens, usage.completion_tokens)
            return resp.choices[0].message.content or "{}"
        except APIStatusError as e:
            if e.status_code == 402:
                raise
            if attempt < 2:
                time.sleep(2 ** attempt)
                continue
            raise
    return "{}"


def _parse_json(text: str) -> dict:
    text = re.sub(r"^```json\s*|\s*```$", "", text, flags=re.MULTILINE)
    text = re.sub(r"^```\s*|\s*```$", "", text, flags=re.MULTILINE)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return {"elements": []}
