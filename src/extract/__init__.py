import json
import re
from importlib import import_module
from typing import Any

from ..models import Document
from .schema import SchemaDef, schema_to_text

_PROVIDER_MAP = {"openrouter": "src.llm.openrouter", "google": "src.llm.gemini", "runpod": "src.llm.runpod"}

_SYSTEM_PROMPT = """\
You are a data extraction assistant. Extract structured data from the provided document following the schema below.

Rules:
- Extract only what is explicit in the document. Never invent, infer, or extrapolate.
- Transcribe numbers exactly as written. NEVER convert units (feet to meters, etc.),
  never rescale, and never compute a value the document does not state.
- If a field is not found, use null (never the string "null").
- Include ONLY the fields listed in the schema. Do NOT add extra fields.
- One record per entity per page — deduplicate if the same record appears multiple times.
- Do not generate empty or null-only records.
- Never invent a furo name. If the furo number is not present, use null.
- If the first depth interval starts at the top of the hole (0.0), use De=0.0 explicitly.
- Return only valid JSON, no markdown, no explanations."""


def _call_llm(system_prompt: str, user_prompt: str, provider: str,
              doc_path: str = "", model: str | None = None) -> str:
    mod = import_module(_PROVIDER_MAP.get(provider, provider))
    return mod.extract(system_prompt, user_prompt, doc_path=doc_path, model=model)


def _format_document(doc: Document) -> str:
    lines = []
    for p in doc.pages:
        lines.append(f"--- PAGE {p.page + 1} ---")
        for e in p.elements:
            tag = e.type
            content = e.content if hasattr(e, "content") else ""
            if tag == "table":
                lines.append("[TABLE]")
                if hasattr(e, "headers") and e.headers:
                    lines.append("Colunas: " + " | ".join(e.headers))
                    for i, row in enumerate(e.rows, 1):
                        lines.append(f"Linha {i}: " + " | ".join(row))
                else:
                    lines.append(content)
                lines.append("[/TABLE]")
            else:
                lines.append(f"[{tag.upper()}] {content}")
        lines.append("")
    return "\n".join(lines)


def run_extraction(
    doc: Document,
    schemas: list[SchemaDef],
    pydantic_models: dict[str, type] | None,
    provider: str,
    context: str = "",
    model: str | None = None,
    doc_path: str = "",
) -> dict[str, dict[str, list[dict[str, Any]]]]:
    """Extract per page. Returns {page_n: {EntityName: [records]}}."""
    schema_text = schema_to_text(schemas)
    result: dict[str, dict[str, list[dict[str, Any]]]] = {}

    for page in doc.pages:
        page_key = f"page_{page.page + 1}"
        single = Document(pages=[page])
        doc_text = _format_document(single)

        system_prompt = _SYSTEM_PROMPT + "\n\n" + schema_text
        user_parts = [f"--- PAGE {page.page + 1} ---"]
        if context:
            user_parts.append(f"\nDocument context:\n{context}")
        user_parts.append(f"\nDocument:\n{doc_text}")
        user_prompt = "\n".join(user_parts)

        raw = _call_llm(system_prompt, user_prompt, provider, doc_path=doc_path, model=model)
        parsed = _parse_json(raw)
        if isinstance(parsed, list):
            parsed = parsed[0] if parsed else {}

        for s in schemas:
            raw = parsed.get(s.name, parsed.get(s.name.lower(), {}))
            schema_fields = {f.name for f in s.fields}
            is_tabular = any(f.is_list for f in s.fields)
            if is_tabular:
                rows = raw if isinstance(raw, list) else []
            else:
                rows = [raw] if isinstance(raw, dict) else []
            # Strip fields not in schema
            rows = [{k: v for k, v in r.items() if k in schema_fields} for r in rows if isinstance(r, dict)]
            if pydantic_models and s.name in pydantic_models:
                cls = pydantic_models[s.name]
                rows = [cls(**r).model_dump(exclude_none=True) for r in rows if isinstance(r, dict)]
            if page_key not in result:
                result[page_key] = {}
            result[page_key][s.name] = rows

    return result


def _parse_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```json\s*|\s*```$", "", text, flags=re.MULTILINE)
    text = re.sub(r"^```\s*|\s*```$", "", text, flags=re.MULTILINE)
    try:
        result = json.loads(text)
        if isinstance(result, dict):
            return result
    except json.JSONDecodeError:
        match = re.search(r'\{.*\}', text, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                pass
    return {}
