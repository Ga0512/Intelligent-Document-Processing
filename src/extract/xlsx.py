import re
from typing import Any
from openpyxl import Workbook

from ..models import Document, TableBlock


def _sanitize(val: Any) -> Any:
    """Remove caracteres que quebram openpyxl (ANSI codes, LaTeX, etc)."""
    if isinstance(val, str):
        v = val
        # ANSI escape codes
        v = re.sub(r'\x1b\[[0-9;]*[a-zA-Z]', '', v)
        # ANSI reset ([0m)
        v = v.replace('\x1b', '').replace('[0m', '').replace('[0;0m', '')
        # LaTeX inline math
        v = re.sub(r'\$\$.*?\$\$', '', v, flags=re.DOTALL)
        v = v.replace('$$', '')
        # Truncate to openpyxl max cell length
        v = v[:32767]
        return v
    return val


def _table_chars(tbl: TableBlock) -> int:
    """Soma de caracteres de todas as células (headers + rows)."""
    total = sum(len(c) for c in (tbl.headers or []))
    for row in tbl.rows:
        total += sum(len(c) for c in row)
    return total


def _is_fragment(tbl: TableBlock) -> bool:
    """Tabela com <3 linhas E pouco texto → fragmento, descarta."""
    n_rows = len(tbl.rows)
    if n_rows >= 3:
        return False
    return _table_chars(tbl) < 100


def build_xlsx(doc: Document, xlsx_path: str):
    wb = Workbook()
    default = wb.active
    has_sheets = False

    for page in doc.pages:
        tables = [el for el in page.elements if el.type == "table"]
        if not tables:
            continue

        for i, tbl in enumerate(tables):
            assert isinstance(tbl, TableBlock)
            if _is_fragment(tbl):
                continue
            sheet_name = f"Page{page.page + 1}"
            if len(tables) > 1:
                sheet_name += f"_T{i + 1}"
            ws = wb.create_sheet(title=sheet_name)
            has_sheets = True

            if tbl.headers:
                ws.append([_sanitize(h) for h in tbl.headers])
            for row in tbl.rows:
                ws.append([_sanitize(c) for c in row])

    if not has_sheets:
        default.title = "NoTables"
        default.append(["No tables found"])
    else:
        wb.remove(default)

    wb.save(xlsx_path)
    total = sum(1 for p in doc.pages for e in p.elements if e.type == "table")
    kept = sum(1 for p in doc.pages for e in p.elements if e.type == "table" and not _is_fragment(e))
    pages = len([p for p in doc.pages if any(e.type == 'table' and not _is_fragment(e) for e in p.elements)])
    frags = total - kept
    print(f"XLSX saved: {xlsx_path} ({kept} tables across {pages} pages, {frags} fragmentos ignorados)")


def build_custom_xlsx(data: dict[str, dict[str, list[dict[str, Any]]]], xlsx_path: str):
    wb = Workbook()
    default = wb.active
    has_sheets = False

    for page_key, entities in data.items():
        rows = []
        for records in entities.values():
            rows.extend(records)
        if not rows:
            continue
        ws = wb.create_sheet(title=page_key[:31])
        has_sheets = True
        ws.append([_sanitize(k) for k in rows[0].keys()])
        for row in rows:
            ws.append([_sanitize(v) for v in row.values()])

    if not has_sheets:
        default.title = "NoData"
        default.append(["No custom data extracted"])
    else:
        wb.remove(default)

    wb.save(xlsx_path)
    total = sum(len(r) for e in data.values() for r in e.values())
    print(f"Custom XLSX saved: {xlsx_path} ({total} rows across {len(data)} pages)")
