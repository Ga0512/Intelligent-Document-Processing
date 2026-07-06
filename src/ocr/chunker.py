"""Split PDF em chunks para OCR paralelo e merge dos resultados."""

import json
import tempfile
from pathlib import Path
import fitz


def split_pdf(pdf_path: str, max_pages: int = 50) -> list[tuple[str, int, int]]:
    """Divide PDF em chunks de ate max_pages paginas.

    Retorna lista de (caminho_chunk, pagina_inicial, pagina_final).
    Os chunks sao arquivos temporarios.
    """
    pdf = Path(pdf_path)
    doc = fitz.open(str(pdf))
    total = doc.page_count
    doc.close()

    chunks = []
    for start in range(0, total, max_pages):
        end = min(start + max_pages, total)
        tmp = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
        tmp_path = tmp.name

        writer = fitz.open()
        src = fitz.open(str(pdf))
        writer.insert_pdf(src, from_page=start, to_page=end - 1)
        writer.save(tmp_path)
        writer.close()
        src.close()

        chunks.append((tmp_path, start, end))
        print(f"  Chunk: pag {start+1}-{end} ({end-start} pgs) -> {tmp_path}")

    return chunks


def merge_results(chunks_result: list[tuple[str, list[dict], int]]) -> list[dict]:
    """Junta resultados dos chunks, ajustando indices das paginas.

    chunks_result: lista de (chunk_path, pages_list, page_offset)
    """
    all_pages: list[dict] = []
    for chunk_path, pages, offset in chunks_result:
        for p in pages:
            all_pages.append({"index": p["index"] + offset, "markdown": p["markdown"]})
    return all_pages


def cleanup(chunks: list[tuple[str, int, int]]):
    """Remove arquivos temporarios dos chunks."""
    for path, _start, _end in chunks:
        try:
            Path(path).unlink(missing_ok=True)
        except Exception:
            pass
