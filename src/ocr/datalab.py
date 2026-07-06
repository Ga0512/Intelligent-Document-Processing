"""Datalab OCR — Chandra 2 via hosted API (datalab.to).

Pricing: ~$4/1k pages (rate card).
New accounts: $5 free credits → ~1.250 pages.

Docs: https://documentation.datalab.to
"""

import re
import time
import requests
from pathlib import Path
_PAGE_BREAK = re.compile(r"\{\d+\}-{2,}")
_DEFAULT_MODE = "balanced"


def _load_key(path: Path) -> str:
    text = path.read_text()
    m = re.search(r"DATALAB_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("DATALAB_API_KEY not found in .env")
    return m.group(1)


def run(file_path: str, mode: str = _DEFAULT_MODE) -> list[dict]:
    api_key = _load_key(Path(".env"))
    base = "https://www.datalab.to/api/v1"
    headers = {"X-API-Key": api_key}

    # 1. Submit conversion
    with open(file_path, "rb") as f:
        resp = requests.post(
            f"{base}/convert",
            headers=headers,
            files={"file": (Path(file_path).name, f, "application/pdf")},
            data={
                "output_format": "markdown",
                "paginate": "true",
                "mode": mode,
            },
        )
    data = resp.json()
    if not data.get("success"):
        raise RuntimeError(f"Datalab submit failed: {data.get('error', resp.text)}")

    check_url = data["request_check_url"]
    print(f"  Datalab request submitted: {check_url}")

    # 2. Poll until complete
    wait = 2
    for _ in range(300):
        resp = requests.get(check_url, headers=headers)
        result = resp.json()
        status = result.get("status")

        if status == "complete":
            break
        if status == "error":
            raise RuntimeError(f"Datalab processing failed: {result.get('error')}")

        print(f"  Status: {status}, waiting {wait}s...")
        time.sleep(wait)
        wait = min(wait * 1.5, 30)
    else:
        raise RuntimeError("Datalab: timeout waiting for results")

    # 3. Parse pages from delimited markdown
    markdown = result.get("markdown") or ""
    markdown = _clean_html(markdown)
    page_count = result.get("page_count") or 0
    print(f"  Páginas: {page_count}, markdown: {len(markdown)} chars")

    pages = _split_pages(markdown)
    result = [{"index": i, "markdown": md} for i, md in enumerate(pages)]
    return result


def _split_pages(markdown: str) -> list[str]:
    """Split on page break markers like {0}---."""
    parts = _PAGE_BREAK.split(markdown)
    parts = [p.strip() for p in parts if p.strip()]
    return parts if parts else [markdown]


_SUB_MAP = str.maketrans("0123456789", "₀₁₂₃₄₅₆₇₈₉")
_RE_SUB = re.compile(r"<sub>(\d)</sub>", re.IGNORECASE)
_RE_B = re.compile(r"</?b>", re.IGNORECASE)
_RE_STRONG = re.compile(r"</?strong>", re.IGNORECASE)
_RE_I = re.compile(r"</?i>", re.IGNORECASE)
_RE_EM = re.compile(r"</?em>", re.IGNORECASE)
_RE_U = re.compile(r"<u>(.*?)</u>", re.IGNORECASE)
_RE_BR = re.compile(r"<br\s*/?>", re.IGNORECASE)
_RE_P_CLOSE_OPEN = re.compile(r"</p>\s*<p>", re.IGNORECASE)
_RE_P = re.compile(r"</?p[^>]*>", re.IGNORECASE)
_RE_S = re.compile(r"</?s>", re.IGNORECASE)
_RE_NBSP = re.compile(r"&nbsp;")
_RE_ANY_TAG = re.compile(r"<[^>]+>")
_RE_MULTI_NL = re.compile(r"\n{3,}")
_RANGE_RE = re.compile(r"\d+\.\d+\s*-\s*\d+\.\d+")


def _sub_to_unicode(m: re.Match) -> str:
    return m.group(1).translate(_SUB_MAP)


def _clean_html(text: str) -> str:
    # 1. HTML tags → markdown equivalents
    text = _RE_BR.sub("\n", text)
    text = _RE_P_CLOSE_OPEN.sub("\n", text)
    text = _RE_P.sub("", text)
    text = _RE_B.sub("**", text)
    text = _RE_STRONG.sub("**", text)
    text = _RE_I.sub("*", text)
    text = _RE_EM.sub("*", text)
    text = _RE_S.sub("~~", text)
    text = _RE_U.sub(r"**\1**", text)
    text = _RE_SUB.sub(_sub_to_unicode, text)
    text = _RE_NBSP.sub(" ", text)
    text = _RE_ANY_TAG.sub("", text)

    # 2. Join broken table lines (continuation lines don't start with |)
    text = _join_table_lines(text)

    # 3. Normalização: Datalab às vezes colapsa N registros numa única
    #    linha de tabela, separando cada valor por <br> dentro da célula.
    #    Ex: "354.5-356.0\\n356.0-357.4\\n..." vira 2 linhas no markdown.
    #    Esta etapa re-expande essas linhas em pipe rows individuais.
    #    Não é transformação de markdown — é normalização do formato do OCR.
    #text = _explode_table_rows(text)

    # 4. Normalize whitespace
    text = _RE_MULTI_NL.sub("\n\n", text)
    return text.strip()


def _join_table_lines(text: str) -> str:
    """Append continuation lines (no leading |) to the previous pipe table row."""
    lines = text.split("\n")
    out = []
    for line in lines:
        if line.startswith("|"):
            out.append(line)
        elif out and out[-1].startswith("|") and not line.startswith("{"):
            out[-1] += " " + line.strip()
        else:
            out.append(line)
    return "\n".join(out)


def _explode_table_rows(text: str) -> str:
    """Find pipe tables and explode rows whose cells have multiple sub-values."""
    lines = text.split("\n")
    out = []
    for line in lines:
        if not line.startswith("|"):
            out.append(line)
            continue

        raw = line.strip()
        # Skip separator row (|---|---|)
        if raw.replace("|", "").replace("-", "").strip() == "":
            out.append(line)
            continue

        cells = [c.strip() for c in line.split("|")[1:]]
        if not cells:
            out.append(line)
            continue

        n = _detect_n(cells)
        if n <= 1:
            out.append(line)
            continue

        for j in range(n):
            new_cells = []
            for cell in cells:
                subvals = _cell_subvalues(cell)
                if len(subvals) == n:
                    new_cells.append(subvals[j].strip())
                elif len(subvals) > n:
                    new_cells.append(subvals[j].strip() if j < len(subvals) else "")
                else:
                    new_cells.append(cell if j == 0 else "")
            out.append("| " + " | ".join(new_cells) + " |")

    return "\n".join(out)


def _cell_subvalues(cell: str) -> list[str]:
    """Split cell into sub-values: ranges first, then space-separated numbers."""
    ranges = _RANGE_RE.findall(cell)
    if ranges:
        return ranges
    tokens = cell.split()
    if len(tokens) > 1 and all(
        t.replace(".", "").replace("-", "").strip().isdigit()
        for t in tokens if t.strip()
    ):
        return tokens
    return [cell]


def _detect_n(cells: list[str]) -> int:
    """Find the most common sub-value count among cells with digits."""
    counts: dict[int, int] = {}
    for c in cells:
        subvals = _cell_subvalues(c)
        if len(subvals) > 1 and re.search(r"\d", c):
            counts[len(subvals)] = counts.get(len(subvals), 0) + 1
    if not counts:
        return 1
    return max(counts, key=counts.get)
