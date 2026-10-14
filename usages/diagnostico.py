#!/usr/bin/env python3
"""Diagnóstico read-only: varre xlsx + MD, gera output/diagnostico_furos.md.
NÃO altera nenhum arquivo de resultado."""
from __future__ import annotations

import json
import re
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

OUT = Path("output")
XLSX = OUT / "xlsx"
MISTRAL = OUT / "mistral"
REL = OUT / "diagnostico_furos.md"

FIELDS = [
    "nome_do_furo", "coordenada_s", "coordenada_w", "elevacao",
    "Profundidade", "profundidade",
]


def norm_furo(v: str) -> str:
    """Normalização para agrupamento: só dígitos + letras significativas."""
    s = v.lower().strip()
    s = re.sub(r"[^a-z0-9]", "", s)
    return s


def is_lixo(v: str) -> str | None:
    """Retorna motivo se valor não parece furo (padrão letra(s)+número)."""
    s = v.strip()
    if not re.match(r"^[A-Za-zÀ-ÖØ-öø-ÿ]{1,4}[\s.\-=:]*\d", s):
        return f"não casa padrão letra+número: '{s}'"
    if re.search(r"\.xls|\.xlsx|'", s, re.I):
        return f"sufixo/aspas suspeito: '{s}'"
    return None


def main() -> None:
    pdfs = sorted(d for d in XLSX.iterdir() if d.is_dir())

    # (pdf, schema) -> lista de dicts {pagina, furo, s, w, elev, prof}
    rows: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for pdf in pdfs:
        for f in sorted(pdf.glob("*.xlsx")):
            if f.name.endswith("cost.xlsx") or f.name == f"{pdf.name}.xlsx":
                continue
            schema = f.name.replace(pdf.name, "").lstrip(".").removesuffix(".xlsx")
            if not schema:
                continue
            try:
                wb = openpyxl.load_workbook(f, data_only=True)
            except Exception:
                continue
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                if "nome_do_furo" not in header:
                    continue
                idx = {h: i for i, h in enumerate(header) if h}
                for row in ws.iter_rows(min_row=2, values_only=True):
                    furo = row[idx["nome_do_furo"]]
                    if furo is None or str(furo).strip() == "":
                        continue
                    rows[(pdf.name, schema)].append({
                        "pagina": row[idx["pagina"]] if "pagina" in idx else None,
                        "furo": str(furo).strip(),
                        "s": str(row[idx["coordenada_s"]]).strip() if "coordenada_s" in idx and row[idx["coordenada_s"]] is not None else "",
                        "w": str(row[idx["coordenada_w"]]).strip() if "coordenada_w" in idx and row[idx["coordenada_w"]] is not None else "",
                        "elev": str(row[idx["elevacao"]]).strip() if "elevacao" in idx and row[idx["elevacao"]] is not None else "",
                        "prof": str(row[idx["Profundidade"]]).strip() if "Profundidade" in idx and row[idx["Profundidade"]] is not None else "",
                    })

    # ---- 1. Furos únicos + clusters por PDF ----
    furos_por_pdf: dict[str, set[str]] = defaultdict(set)
    for (pdf, _), rs in rows.items():
        for r in rs:
            furos_por_pdf[pdf].add(r["furo"])

    clusters_por_pdf: dict[str, dict[str, list[str]]] = {}
    for pdf, fs in sorted(furos_por_pdf.items()):
        c: dict[str, list[str]] = defaultdict(list)
        for f in sorted(fs):
            c[norm_furo(f)].append(f)
        clusters_por_pdf[pdf] = c

    # ---- 2. Lixo ----
    lixo_por_pdf: dict[str, set[str]] = defaultdict(set)
    for pdf, fs in furos_por_pdf.items():
        for f in fs:
            motivo = is_lixo(f)
            if motivo:
                lixo_por_pdf[pdf].add(f)

    # ---- 3. Duplicatas exatas (furo, s, w, prof) ----
    dup_exatas: list[str] = []
    seen: dict[tuple, str] = {}
    for (pdf, schema), rs in rows.items():
        for r in rs:
            key = (r["furo"], r["s"], r["w"], r["prof"])
            if not any(key[1:]):
                continue
            if key in seen:
                dup_exatas.append(f"- `{pdf}/{schema}` pág {r['pagina']} = pág {seen[key]}: `{key}`")
            else:
                seen[key] = str(r["pagina"])

    # ---- 4. Coordenadas: valores distintos por furo ----
    coords_por_furo: dict[str, dict[str, set[str]]] = defaultdict(lambda: defaultdict(set))
    for (pdf, schema), rs in rows.items():
        for r in rs:
            for k in ("s", "w", "elev"):
                if r[k]:
                    coords_por_furo[r["furo"]][k].add(r[k])

    # ---- 5. Furos com ausência de coordenada (aparecem sem coord em alguma página) ----
    ausencia: list[str] = []
    for pdf in pdfs:
        coord_rows = rows.get((pdf.name, "coordinate"), [])
        per_furo: dict[str, list[dict]] = defaultdict(list)
        for r in coord_rows:
            per_furo[r["furo"]].append(r)
        for f, rs in sorted(per_furo.items()):
            com_coord = [r for r in rs if r["s"] or r["w"] or r["elev"]]
            if com_coord and len(com_coord) < len(rs):
                ausencia.append(
                    f"- `{pdf.name}`: `{f}` coord em {len(com_coord)}/{len(rs)} páginas"
                    f" (págs {sorted(str(r['pagina']) for r in com_coord)} de {sorted(str(r['pagina']) for r in rs)})"
                )

    # ---- 6. Decimais perdidos: comparar MD vs xlsx (elevação) ----
    decimais_perdidos: list[str] = []
    for pdf in pdfs:
        mds = list((MISTRAL / pdf.name).glob("*.pages.json"))
        if not mds:
            continue
        md_pages = json.loads(mds[0].read_text())
        coord_rows = rows.get((pdf.name, "coordinate"), [])
        for r in coord_rows:
            if not r["elev"] or not r["pagina"]:
                continue
            try:
                pg = int(r["pagina"])
                if pg < 1 or pg > len(md_pages):
                    continue
                md = md_pages[pg - 1].get("markdown", "")
            except Exception:
                continue
            m = re.search(r"ELEVA[ÇC][ÃA]O\s+([\d.,]+)", md, re.I)
            if not m:
                continue
            md_val = m.group(1).replace(".", "").replace(",", ".")
            x_val = r["elev"].replace(".", "")
            if len(md_val) > len(x_val) and md_val.startswith(x_val):
                decimais_perdidos.append(
                    f"- `{pdf.name}` pág {r['pagina']}: xlsx `{r['elev']}` vs MD `{m.group(1)}`"
                )

    # ---- 7. Coordenadas fora de faixa (após regra da reunião: remover pontos ÷1000) ----
    fora_faixa: list[str] = []
    for (pdf, schema), rs in rows.items():
        if schema != "coordinate":
            continue
        for r in rs:
            for k, nome in (("s", "S"), ("w", "W")):
                if not r[k]:
                    continue
                digits = re.sub(r"\D", "", r[k])
                if not digits:
                    continue
                v = int(digits) / 1000
                if not (10_000 <= v <= 999_999):
                    fora_faixa.append(
                        f"- `{pdf}` pág {r['pagina']}: `{r['furo']}` {nome}=`{r[k]}` → {v:,.3f}"
                    )

    # ---- Relatório ----
    lines: list[str] = []
    lines.append("# Diagnóstico de furos e coordenadas\n")
    lines.append(f"Gerado em modo READ-ONLY. {len(pdfs)} PDFs analisados.\n")

    # Resumo
    lines.append("## Resumo por PDF\n")
    lines.append("| PDF | furos únicos | clusters | com múltiplas grafias | lixo |")
    lines.append("|---|---|---|---|---|")
    for pdf in pdfs:
        fs = furos_por_pdf[pdf.name]
        cl = clusters_por_pdf[pdf.name]
        multi = [k for k, v in cl.items() if len(v) > 1]
        lixo = lixo_por_pdf[pdf.name]
        lines.append(f"| {pdf.name} | {len(fs)} | {len(cl)} | {len(multi)} | {len(lixo)} |")
    lines.append("")

    # Clusters com múltiplas grafias
    lines.append("## Clusters de furo com múltiplas grafias (provável mesmo furo)\n")
    for pdf in pdfs:
        cl = clusters_por_pdf[pdf.name]
        multi = {k: v for k, v in cl.items() if len(v) > 1}
        if not multi:
            continue
        lines.append(f"### {pdf.name}\n")
        for k, v in sorted(multi.items(), key=lambda x: -len(x[1])):
            lines.append(f"- `{k}`: {', '.join(f'`{x}`' for x in sorted(v))}")
        lines.append("")

    # Lixo
    lines.append("## Suspeitos de não-furo / lixo de OCR\n")
    for pdf in pdfs:
        lx = lixo_por_pdf[pdf.name]
        if not lx:
            continue
        lines.append(f"- **{pdf.name}**: {', '.join(f'`{x}`' for x in sorted(lx))}")
    lines.append("")

    # Duplicatas exatas
    lines.append(f"## Duplicatas exatas (furo+S+W+prof repetido em páginas diferentes) — {len(dup_exatas)}\n")
    lines.extend(dup_exatas or ["- nenhuma"])
    lines.append("")

    # Ausência de coordenada
    lines.append(f"## Furos com ausência parcial de coordenada — {len(ausencia)}\n")
    lines.extend(ausencia or ["- nenhuma"])
    lines.append("")

    # Decimais perdidos
    lines.append(f"## Decimais perdidos (xlsx com menos precisão que MD) — {len(decimais_perdidos)}\n")
    lines.extend(decimais_perdidos or ["- nenhum"])
    lines.append("")

    # Fora de faixa
    lines.append(f"## Coordenadas fora de faixa plausível (pontos removidos ÷1000 → 10k–999k) — {len(fora_faixa)}\n")
    lines.extend(fora_faixa or ["- nenhuma"])
    lines.append("")

    REL.write_text("\n".join(lines))
    print(f"Relatório salvo: {REL}")
    print(f"PDFs: {len(pdfs)} | clusters multi-grafia: {sum(1 for c in clusters_por_pdf.values() for v in c.values() if len(v) > 1)} | lixo: {sum(len(v) for v in lixo_por_pdf.values())} | dups exatas: {len(dup_exatas)} | ausência: {len(ausencia)} | decimais perdidos: {len(decimais_perdidos)} | fora de faixa: {len(fora_faixa)}")


if __name__ == "__main__":
    main()