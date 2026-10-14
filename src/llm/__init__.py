from pathlib import Path
from ..models import Document, Page, element_from_dict

_PROMPT = """You are a layout classifier. Given a page markdown, split it into blocks and classify each one.

TYPES:
- title: Headings (#, ##, ##) or document/section titles
- text: Paragraphs, descriptions, labels, metadata
- table: Pipe-delimited markdown tables (keep as-is)

RULES:
1. Include EVERY line of the page — nothing omitted.
2. Split at blank lines into natural blocks.
3. Content must be the EXACT original markdown text, unchanged.
4. Do not summarize, clean, restructure, or TRUNCATE any content — keep trailing empty cells in pipe tables.

Examples:
Input:
# Header
Some text.
| a | b |

Output:
{"elements": [
  {"type": "title", "content": "# Header"},
  {"type": "text", "content": "Some text."},
  {"type": "table", "content": "| a | b |"}
]}

Now process the page below. Return a flat JSON object with only a top-level "elements" key containing a list of typed blocks. Output MUST start with {"elements": [ and end with ]}. Do not nest blocks in sections, do not extract table data into rows, do not omit any content."""


def _build_prompt(hint: str = "", context: str = "") -> str:
    parts = [_PROMPT]
    if context:
        parts.append(f"\nDOCUMENT CONTEXT:\n{context}")
    if hint:
        parts.append(f"\nTABLE HINT:\n{hint}")
    return "\n".join(parts)


_PROVIDERS = {"openrouter": "src.llm.openrouter", "google": "src.llm.gemini", "runpod": "src.llm.runpod"}


def _import_provider(name: str):
    from importlib import import_module
    return import_module(_PROVIDERS[name])


def _extract_elements(data: dict) -> list[dict]:
    if "elements" in data:
        return data["elements"]
    if "sections" in data:
        elements = []
        for sec in data["sections"]:
            typ = sec.get("type", "text")
            d = sec.get("data", {})
            if isinstance(d, str):
                elements.append({"type": typ, "content": d})
            elif isinstance(d, dict):
                for k, v in d.items():
                    elements.append({"type": typ, "content": f"{k} {v}" if v else k})
        return elements
    return []


_PARTIAL_SUFFIX = ".partial"


def parse_pages(pages: list[dict], provider: str = "openrouter",
                hint: str = "", context: str = "", doc_path: str = None,
                model: str | None = None) -> Document:
    import json

    system_prompt = _build_prompt(hint=hint, context=context)
    mod = _import_provider(provider)

    # Two files: .run = openrouter's batch progress, .partial = merged progress
    run_path = Path(str(doc_path) + ".run") if doc_path else None
    partial_path = Path(str(doc_path) + _PARTIAL_SUFFIX) if doc_path else None

    # Resume: load merged partial, then check for unfinished batch from .run
    all_results = []
    if partial_path and partial_path.exists():
        try:
            raw = json.loads(partial_path.read_text())
            all_results = raw if isinstance(raw, list) else []
        except (json.JSONDecodeError, OSError):
            all_results = []

    # If .run has more data than partial (timeout during last mod.run), use it
    if run_path and run_path.exists():
        try:
            raw = json.loads(run_path.read_text())
            if isinstance(raw, list) and len(raw) > len(all_results):
                batch_progress = raw[len(all_results):]
                all_results += batch_progress
        except (json.JSONDecodeError, OSError):
            pass

    start = len(all_results)
    if start > 0:
        n_remaining = len(pages) - start
        print(f"  Retomando (página {pages[start]['index']+1}, restam {n_remaining}/{len(pages)})")

    # Classify only remaining pages
    remaining = pages[start:]
    if remaining:
        new_results = mod.run(remaining, system_prompt, model=model, doc_path=doc_path)
        all_results += new_results

    # Parse each page + save merged progress to .partial
    doc_pages = []
    for i, (pg, raw) in enumerate(zip(pages, all_results)):
        print(f"  Parsing page {pg['index'] + 1}...")
        data = raw if isinstance(raw, dict) else {}
        raw_elements = _extract_elements(data)
        parsed = [e for e in (element_from_dict(el) for el in raw_elements) if e is not None]
        doc_pages.append(Page(page=pg["index"], elements=parsed))
        n_tables = sum(1 for e in parsed if e.type == "table")
        print(f"    -> {len(parsed)} elements ({n_tables} tables)")

        if partial_path:
            partial_path.write_text(json.dumps(all_results[:i+1], indent=2))

    # Clean up temp files on success
    for p in [partial_path, run_path]:
        if p and p.exists():
            p.unlink()

    return Document(pages=doc_pages)
