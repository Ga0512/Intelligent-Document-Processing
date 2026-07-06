import os
import time
import json
import re
from pathlib import Path
from typing import List, Dict
from openai import OpenAI, InternalServerError


ENDPOINT_ID = os.getenv("RUNPOD_ENDPOINT_ID")
API_KEY = os.getenv("RUNPOD_API_KEY")
MODEL_NAME = os.getenv("RUNPOD_MODEL_NAME", "qwen/qwen2.5-14b-instruct")


def run(pages: List[Dict], system_prompt: str, doc_path: str = None) -> List[Dict]:
    if not ENDPOINT_ID or not API_KEY:
        raise RuntimeError("RUNPOD_ENDPOINT_ID and RUNPOD_API_KEY must be set")

    client = OpenAI(
        api_key=API_KEY,
        base_url=f"https://api.runpod.ai/v2/{ENDPOINT_ID}/openai/v1",
    )

    all_results: list[dict] = []

    for pg in pages:
        print(f"  RunPod: processing page {pg['index'] + 1}")

        user_prompt = pg['markdown']

        for attempt in range(5):
            try:
                resp = client.chat.completions.create(
                    model=MODEL_NAME,
                    messages=[
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": user_prompt}
                    ],
                    temperature=0,
                    max_tokens=8192,
                )
                break
            except InternalServerError:
                if attempt < 4:
                    wait = 2 ** attempt
                    print(f"    500 error, retrying in {wait}s... (attempt {attempt+1}/5)")
                    time.sleep(wait)
                    continue
                raise

        text = resp.choices[0].message.content
        result = _parse_json(text)
        all_results.append(result)

        if doc_path:
            _save_incremental(all_results, doc_path, pg['index'] + 1)

    return all_results


def _save_incremental(all_results: List[Dict], doc_path: str, current_page: int):
    from src.models import Document, Page, element_from_dict

    doc_pages = []
    for i, raw in enumerate(all_results):
        raw_elements = raw.get("elements", []) if isinstance(raw, dict) else []
        parsed = [e for e in (element_from_dict(el) for el in raw_elements) if e is not None]
        doc_pages.append(Page(page=i, elements=parsed))

    doc = Document(pages=doc_pages)
    Path(doc_path).write_text(doc.model_dump_json(indent=2, exclude_none=True))
    print(f"    Saved: {doc_path} (page {current_page}/{len(all_results)})")


def extract(system_prompt: str, user_prompt: str, doc_path: str = "") -> str:
    if not ENDPOINT_ID or not API_KEY:
        raise RuntimeError("RUNPOD_ENDPOINT_ID and RUNPOD_API_KEY must be set")
    client = OpenAI(
        api_key=API_KEY,
        base_url=f"https://api.runpod.ai/v2/{ENDPOINT_ID}/openai/v1",
    )
    for attempt in range(3):
        try:
            resp = client.chat.completions.create(
                model=MODEL_NAME,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                temperature=0,
                max_tokens=8192,
            )
            return resp.choices[0].message.content or "{}"
        except InternalServerError:
            if attempt < 2:
                time.sleep(2 ** attempt)
                continue
            raise
    return "{}"


def _parse_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```json\s*|\s*```$", "", text, flags=re.MULTILINE)
    text = re.sub(r"^```\s*|\s*```$", "", text, flags=re.MULTILINE)

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r'\{.*"elements"\s*:\s*\[.*?\]\s*\}', text, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                pass
        return {"elements": []}
