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


def parse_pages(pages: list[dict], provider: str = "openrouter",
                hint: str = "", context: str = "", doc_path: str = None,
                model: str | None = None) -> Document:
    system_prompt = _build_prompt(hint=hint, context=context)
    mod = _import_provider(provider)
    raw_list = mod.run(pages, system_prompt, model=model, doc_path=doc_path)

    doc_pages = []
    for i, (pg, raw) in enumerate(zip(pages, raw_list)):
        print(f"  Parsing page {pg['index'] + 1}...")
        data = raw if isinstance(raw, dict) else {}
        raw_elements = _extract_elements(data)
        parsed = [e for e in (element_from_dict(el) for el in raw_elements) if e is not None]
        doc_pages.append(Page(page=pg["index"], elements=parsed))
        n_tables = sum(1 for e in parsed if e.type == "table")
        print(f"    -> {len(parsed)} elements ({n_tables} tables)")

    return Document(pages=doc_pages)
