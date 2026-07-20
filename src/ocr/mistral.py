import base64
import re
from pathlib import Path
from mistralai.client import Mistral

MIME_TYPES = {
    ".pdf": "application/pdf", ".png": "image/png",
    ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
    ".tiff": "image/tiff", ".tif": "image/tiff",
}


def _mime(suffix: str) -> str:
    return MIME_TYPES.get(suffix.lower(), "application/pdf")


def _load_key(path: Path) -> str:
    text = path.read_text()
    m = re.search(r"MISTRAL_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("MISTRAL_API_KEY not found in .env")
    return m.group(1)


def run(file_path: str) -> list[dict]:
    f = Path(file_path)
    api_key = _load_key(Path(".env"))
    client = Mistral(api_key=api_key, timeout_ms=300000)

    # Chunk PDFs grandes (>50 paginas)
    import fitz
    doc = fitz.open(str(f))
    total = doc.page_count
    doc.close()

    if total <= 50:
        return _run_single(client, f)

    from .chunker import split_pdf, merge_results, cleanup
    max_pg = 50
    chunks = split_pdf(file_path, max_pages=max_pg)
    chunks_result = []
    for chunk_path, start, end in chunks:
        print(f"  OCR chunk {start+1}-{end} ({end-start} pgs)...")
        pages = _run_single(client, Path(chunk_path))
        chunks_result.append((chunk_path, pages, start))
        print(f"    -> {len(pages)} pgs")
    cleanup(chunks)
    merged = merge_results(chunks_result)
    merged.sort(key=lambda p: p["index"])
    return merged


def _run_single(client: Mistral, f: Path) -> list[dict]:
    b64 = base64.b64encode(f.read_bytes()).decode()
    resp = client.ocr.process(
        document={"type": "document_url",
                   "document_url": f"data:{_mime(f.suffix)};base64,{b64}"},
        model="mistral-ocr-latest",
        include_image_base64=True,
    )
    return [{"index": p.index, "markdown": p.markdown} for p in resp.pages]
