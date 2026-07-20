"""Correcao de paginas escaneadas de ponta cabeca + espelhadas.

Modos:
    flip_top_bottom (padrao): 180° + flip horizontal = espelhado + ponta cabeca.
    rotate_180:               180° apenas (sem espelho).

Uso:
    from usages.transpose import transpose_pdf, auto_transpose

    # Modo explicito: corrige paginas 2,4,6 e salva PDF novo
    novo_pdf = transpose_pdf("original.pdf", [2, 4, 6], mode="flip_top_bottom")

    # Modo auto: roda OCR, checa keywords, re-OCR paginas ruins
    auto_transpose(output_dir, pdf_path, engine="mistral")
"""

import json
import base64
import unicodedata
from pathlib import Path
from PIL import Image
import fitz

_KEYWORDS = [
    "descricao", "fpm", "teor",
]

def _correct_image_flip(img: Image.Image) -> Image.Image:
    """180° + flip horizontal = ponta cabeca + espelhado → normal."""
    return img.transpose(Image.FLIP_TOP_BOTTOM)

def _correct_image_rotate(img: Image.Image) -> Image.Image:
    """180° apenas (sem espelho)."""
    return img.transpose(Image.ROTATE_180)

_CORRECTORS = {
    "flip_top_bottom": _correct_image_flip,
    "rotate_180": _correct_image_rotate,
}

def _correct_image(img: Image.Image, mode: str = "flip_top_bottom") -> Image.Image:
    fn = _CORRECTORS.get(mode)
    if fn is None:
        raise ValueError(f"Modo invalido: {mode}. Opcoes: {list(_CORRECTORS.keys())}")
    return fn(img)


def transpose_pdf(pdf_path: str, pages: list[int], mode: str = "flip_top_bottom") -> str:
    """Corrige paginas especificas e salva PDF novo em /tmp/.

    Args:
        pdf_path: Caminho do PDF original.
        pages: Lista de numeros de pagina (1-based) para corrigir.
        mode: "flip_top_bottom" (padrao) ou "rotate_180".

    Returns:
        Caminho do PDF corrigido.
    """
    src = Path(pdf_path)
    stem = src.stem
    dst = Path(f"/tmp/{stem}_transposed.pdf")

    doc = fitz.open(str(src))
    new = fitz.open()
    pages_set = set(pages)

    for i in range(len(doc)):
        pgn = i + 1
        if pgn in pages_set:
            page = doc[i]
            pix = page.get_pixmap(dpi=200)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img = _correct_image(img, mode)
            img_path = f"/tmp/_transpose_{stem}_{pgn}.jpg"
            img.save(img_path, format="JPEG", quality=90)
            np = new.new_page(width=img.width, height=img.height)
            np.insert_image(np.rect, filename=img_path)
            Path(img_path).unlink()
        else:
            new.insert_pdf(doc, from_page=i, to_page=i)

    doc.close()
    new.save(str(dst))
    new.close()

    print(f"PDF corrigido salvo: {dst}")
    return str(dst)


def _normalize(text: str) -> str:
    """Remove acentos e converte para lowercase."""
    nfkd = unicodedata.normalize("NFKD", text)
    return nfkd.encode("ascii", "ignore").decode().lower()


def _count_keywords(markdown: str, keywords: list[str] | None = None) -> int:
    if keywords is None:
        keywords = _KEYWORDS
    md_norm = _normalize(markdown)
    return sum(1 for kw in keywords if kw.lower() in md_norm)


def _ocr_page_image(img: Image.Image, page_index: int, engine: str) -> str:
    """Roda OCR em uma imagem de pagina individual."""
    import tempfile
    from mistralai.client import Mistral
    from src.ocr.mistral import _load_key

    tmp = Path(tempfile.mkdtemp()) / f"page_{page_index}.png"
    img.save(str(tmp))

    api_key = _load_key(Path(".env"))
    client = Mistral(api_key=api_key)

    b64 = base64.b64encode(tmp.read_bytes()).decode()
    resp = client.ocr.process(
        document={
            "type": "document_url",
            "document_url": f"data:image/png;base64,{b64}",
        },
        model="mistral-ocr-latest",
        include_image_base64=False,
    )
    tmp.unlink()
    tmp.parent.rmdir()
    return resp.pages[0].markdown if resp.pages else ""


def auto_transpose(output_dir: str, pdf_path: str, engine: str = "mistral",
                   keywords: list[str] | None = None, threshold: int = 2,
                   mode: str = "flip_top_bottom"):
    """Roda OCR, detecta paginas ruins por keywords, re-OCR corrigidas.

    Args:
        output_dir: Diretorio de saida (onde esta .pages.json).
        pdf_path: Caminho do PDF original para renderizar paginas.
        engine: Engine OCR para re-OCR.
        keywords: Lista de palavras-chave para detectar pagina boa.
        threshold: Minimo de keywords para considerar pagina boa.
        mode: "flip_top_bottom" (padrao) ou "rotate_180".
    """
    if keywords is None:
        keywords = _KEYWORDS
    out = Path(output_dir)
    pages_path = out / f"{Path(pdf_path).stem}.pages.json"

    if not pages_path.exists():
        print(f"pages.json nao encontrado: {pages_path}")
        return

    pages = json.loads(pages_path.read_text())
    doc = fitz.open(pdf_path)
    fixed = []

    for p in pages:
        idx = p["index"]
        md = p.get("markdown", "")
        kw = _count_keywords(md, keywords)

        if kw < threshold:
            print(f"  Pagina {idx + 1}: {kw} keywords — lixo detectado, re-OCR...")
            page = doc[idx]
            pix = page.get_pixmap(dpi=200)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img = _correct_image(img, mode)
            new_md = _ocr_page_image(img, idx, engine)
            fixed.append((idx, kw, new_md))
            p["markdown"] = new_md
        else:
            print(f"  Pagina {idx + 1}: {kw} keywords — OK")

    doc.close()

    if fixed:
        pages_path.write_text(json.dumps(pages, ensure_ascii=False, indent=2))
        print(f"\n  Paginas corrigidas: {[idx + 1 for idx, _, _ in fixed]}")
        for idx, old_kw, _ in fixed:
            new_kw = _count_keywords(pages[idx]["markdown"])
            print(f"    p{idx + 1}: {old_kw} → {new_kw} keywords")
    else:
        print("  Nenhuma pagina precisa de correcao.")
