import json
import re
import time
from pathlib import Path
from google import genai
from google.genai import types, errors
from ..cost import track as track_cost


def _load_key(path: Path) -> str:
    text = path.read_text()
    m = re.search(r"GOOGLE_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("GOOGLE_API_KEY not found in .env")
    return m.group(1)


def run(pages: list[dict], system_prompt: str,
        model: str = "gemini-2.5-flash-lite", doc_path: str = None) -> list[dict]:
    client = genai.Client(api_key=_load_key(Path(".env")))

    results = []
    for pg in pages:
        for attempt in range(15):
            try:
                resp = client.models.generate_content(
                    model=model,
                    contents=[system_prompt, pg["markdown"]],
                    config=types.GenerateContentConfig(
                        temperature=0.05,
                        max_output_tokens=8192,
                    ),
                )
                text = resp.text or ""
                usage = getattr(resp, "usage_metadata", None)
                if usage:
                    track_cost().add_classify(usage.prompt_token_count, usage.candidates_token_count)
                results.append(_parse_json(text) if text.strip() else {})
                break
            except errors.ServerError as e:
                if e.code == 503 and attempt < 14:
                    wait = min(2 ** attempt, 60)
                    print(f"  Page {pg['index']+1}: 503, retrying in {wait}s... (attempt {attempt+1}/15)")
                    time.sleep(wait)
                    continue
                raise
            except errors.ClientError as e:
                if e.code == 429 and attempt < 14:
                    if "RESOURCE_EXHAUSTED" in str(e):
                        print(f"  Page {pg['index']+1}: Daily quota exhausted for {model}")
                        raise
                    wait = 60
                    match = re.search(r'Please retry in ([\d.]+)s', str(e))
                    if match:
                        wait = float(match.group(1)) + 5
                    print(f"  Page {pg['index']+1}: 429 rate limit, waiting {wait:.0f}s... (attempt {attempt+1}/15)")
                    time.sleep(wait)
                    continue
                raise
    return results


def extract(system_prompt: str, user_prompt: str, doc_path: str = "",
            model: str | None = None) -> str:
    model = model or "gemini-2.5-flash-lite"
    client = genai.Client(api_key=_load_key(Path(".env")))
    for attempt in range(3):
        try:
            resp = client.models.generate_content(
                model=model,
                contents=[system_prompt, user_prompt],
                config=types.GenerateContentConfig(
                    temperature=0.05,
                    max_output_tokens=8192,
                ),
            )
            usage = getattr(resp, "usage_metadata", None)
            if usage:
                track_cost().add_extract(usage.prompt_token_count, usage.candidates_token_count)
            return resp.text or "{}"
        except errors.ServerError as e:
            if e.code == 503 and attempt < 2:
                wait = 2 ** attempt
                print(f"  503 unavailable, retrying in {wait}s... (attempt {attempt+1}/3)")
                time.sleep(wait)
                continue
            raise
        except errors.ClientError as e:
            if e.code == 429:
                if "RESOURCE_EXHAUSTED" in str(e) and "PerMinute" not in str(e):
                    raise
                wait = 60
                match = re.search(r'Please retry in ([\d.]+)s', str(e))
                if match:
                    wait = float(match.group(1)) + 5
                print(f"  429 rate limit, waiting {wait:.0f}s... (attempt {attempt+1}/3)")
                time.sleep(wait)
                continue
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
