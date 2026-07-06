"""Consolida XLSX: N abas (uma por pagina) → 1 aba com tudo corrido.

Pega todos os XLSX de output/mistral/*/ e salva em output/xlsx/*/
com duas colunas iniciais: arquivo (nome do PDF) e pagina.

Uso:
  uv run python3 usages/consolidate_xlsx.py
"""

import re
from pathlib import Path

import openpyxl


def _page_number(sheet_name: str) -> int:
    m = re.search(r"[Pp]age_?(\d+)", sheet_name)
    return int(m.group(1)) if m else 0


def consolidate(xlsx_path: Path, out_path: Path, pdf_name: str):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)

    sheet_names = sorted(
        wb.sheetnames,
        key=lambda n: (_page_number(n), n),
    )

    all_rows = []
    header_written = False

    for sname in sheet_names:
        pagina = _page_number(sname)
        ws = wb[sname]

        first_row = True
        for row in ws.iter_rows(values_only=True):
            vals = list(row)
            if all(v is None for v in vals):
                continue

            if first_row:
                first_row = False
                if not header_written:
                    header_written = True
                    all_rows.append(["arquivo", "pagina"] + vals)
                continue

            all_rows.append([pdf_name, pagina] + vals)

    wb.close()

    if not all_rows:
        return

    out_wb = openpyxl.Workbook()
    ws_out = out_wb.active
    ws_out.title = "Consolidado"

    for row in all_rows:
        ws_out.append(row)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(out_path)
    nsheets = len(sheet_names)
    ndata = len(all_rows)
    print(f"  {xlsx_path.name:40s} {nsheets:3d} abas → {ndata:5d} linhas  →  {out_path}")


def main():
    src = Path("output/mistral")
    dst = Path("output/xlsx")

    if not src.exists():
        print(f"Pasta nao encontrada: {src}")
        return

    for folder in sorted(src.iterdir()):
        if not folder.is_dir():
            continue

        xlsx_files = sorted(folder.glob("*.xlsx"))
        if not xlsx_files:
            continue

        pdf_name = folder.name
        print(f"\n{pdf_name}/")

        for xlsx_path in xlsx_files:
            out_path = dst / pdf_name / xlsx_path.name
            consolidate(xlsx_path, out_path, pdf_name)


if __name__ == "__main__":
    main()
