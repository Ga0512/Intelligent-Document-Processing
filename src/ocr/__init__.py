import json
from pathlib import Path

ENGINES = {"mistral": "src.ocr.mistral", "marker": "src.ocr.marker", "datalab": "src.ocr.datalab"}


def _import_engine(name: str):
    from importlib import import_module
    return import_module(ENGINES[name])


def _run_engine(engine: str, file_path: str) -> list[dict]:
    mod = _import_engine(engine)
    return mod.run(file_path)


def run_ocr(file_path: str, engine: str = "datalab", force: bool = False,
            pages_path: str | None = None, md_path: str | None = None) -> list[dict]:
    from ..cost import track as track_cost

    f = Path(file_path)
    cache_path = Path(pages_path) if pages_path else f.with_suffix(".pages.json")
    md_out = Path(md_path) if md_path else f.with_suffix(".md")

    if not force and cache_path.exists():
        print(f"Cache hit: {cache_path}")
        return json.loads(cache_path.read_text())

    try:
        pages = _run_engine(engine, file_path)
    except Exception as e:
        if engine == "mistral":
            print(f"Mistral OCR failed ({e}), falling back to marker...")
            try:
                pages = _run_engine("marker", file_path)
            except Exception as e2:
                raise RuntimeError(f"Both OCR engines failed: mistral={e}, marker={e2}")
        else:
            raise

    track_cost().add_ocr(len(pages))
    cache_path.write_text(json.dumps(pages, ensure_ascii=False, indent=2))
    print(f"Pages cached: {cache_path}")

    sep = "\n\n--- PAGE BREAK ---\n\n"
    md_out.write_text(
        sep.join(f"# Page {p['index'] + 1}\n\n{p['markdown']}" for p in pages)
    )
    print(f"Markdown saved: {md_out}")
    return pages
