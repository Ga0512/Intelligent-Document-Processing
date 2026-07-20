"""Validação completa: extração vs markdown para todos os PDFs processados.
Amostras esparsas por PDF, verifica se os dados extraídos EXISTEM no markdown.
Formatação (., -, /) não é erro — o que importa é o valor estar lá."""

import json, re, random, sys
from pathlib import Path
import openpyxl

XLSX_DIR = Path("output/xlsx")
MISTRAL_DIR = Path("output/mistral")
OUT = Path("output/validacao_completa.md")

SEED = 42
AMOSTRAS_POR_PDF = 8

def value_in_md(val, md):
    if val is None or str(val).strip() in ("", "None", "null"):
        return True  # ausência de dado não é erro
    s = str(val).strip().lower()
    m = md.lower()
    # direto
    if s in m:
        return True
    # sem espaços
    if s.replace(" ", "") in m.replace(" ", ""):
        return True
    # sem separadores (., -, /)
    s_flat = re.sub(r"[.\-_,/º°']", "", s)
    m_flat = re.sub(r"[.\-_,/º°']", "", m)
    if s_flat and s_flat in m_flat:
        return True
    # só dígitos (para números)
    s_dig = re.sub(r"[^\d]", "", s)
    if s_dig and s_dig in re.sub(r"[^\d]", "", m):
        return True
    return False

def carregar_xlsx(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=1, values_only=True):
        rows.append([str(c) if c is not None else "" for c in row])
    wb.close()
    return rows

def get_pages(stem):
    d = MISTRAL_DIR / stem
    if not d.exists():
        return None
    jsons = list(d.glob("*pages.json"))
    return json.loads(jsons[0].read_text()) if jsons else None

def campos_para_checar(schema, header, row):
    """Retorna lista de (label, valor) para checar no markdown."""
    checks = []
    h = [h.lower().strip() for h in header]
    mapa = {}
    for i, name in enumerate(h):
        mapa[name] = i
    if schema == "collar":
        for k in ["nome_do_furo"]:
            if k in mapa:
                checks.append(("furo", row[mapa[k]]))
    elif schema == "coordinate":
        for k, lbl in [("coordenada_s", "coord_s"), ("coordenada_w", "coord_w"), ("elevacao", "elev")]:
            if k in mapa:
                checks.append((lbl, row[mapa[k]]))
    elif schema == "assay":
        for k, lbl in [("numero_amostra", "amostra"), ("teor_au", "au"), ("teor_as", "as")]:
            if k in mapa:
                v = row[mapa[k]]
                if v and v not in ("None", ""):
                    checks.append((lbl, v))
    elif schema == "recovery":
        for k, lbl in [("recuperacao", "recup"), ("intervalo_de", "de"), ("intervalo_ate", "ate")]:
            if k in mapa:
                v = row[mapa[k]]
                if v and v not in ("None", ""):
                    checks.append((lbl, v))
    elif schema == "rocha":
        for k, lbl in [("codigo_rocha", "cod_rocha"), ("intervalo_de", "de"), ("intervalo_ate", "ate")]:
            if k in mapa:
                v = row[mapa[k]]
                if v and v not in ("None", ""):
                    checks.append((lbl, v))
    elif schema == "estrutura":
        for k, lbl in [("s1", "s1"), ("s2", "s2")]:
            if k in mapa:
                v = row[mapa[k]]
                if v and v not in ("None", ""):
                    checks.append((lbl, v))
    return checks

def main():
    pdfs = sorted([p for p in XLSX_DIR.iterdir() if p.is_dir()])
    random.seed(SEED)

    resultados = []
    total_checagens = 0
    total_passes = 0
    total_falhas = 0

    lines = []
    def W(s=""): lines.append(s)

    W("# Validação Completa: Extração vs OCR Markdown")
    W()
    W(f"Método: amostrar {AMOSTRAS_POR_PDF} páginas por PDF, verificar se cada valor extraído"
      f" existe no markdown (normalizado: ignorando formatação, espaços, separadores).")
    W()

    for pdf in pdfs:
        stem = pdf.name
        pages = get_pages(stem)
        if not pages:
            W(f"## {stem}")
            W(f"— sem pages.json — pulando")
            W()
            continue

        n_pags = len(pages)
        if n_pags == 0:
            continue

        # Amostra páginas esparsas
        sampled = set()
        sampled.add(1)
        sampled.add(n_pags)
        if n_pags >= 3:
            sampled.add(n_pags // 2)
        # Mais algumas aleatórias
        candidates = [p for p in range(1, n_pags + 1) if p not in sampled]
        extra = min(AMOSTRAS_POR_PDF - len(sampled), len(candidates))
        sampled.update(random.sample(candidates, extra))
        sampled = sorted(sampled)

        W(f"## {stem}")
        W(f"- Páginas: {n_pags}, amostradas: {', '.join(str(p) for p in sampled)}")
        W()

        pdf_passes = 0
        pdf_falhas = 0
        pdf_total = 0

        # Carrega schemas
        schemas = {}
        for schema in ["collar", "coordinate", "assay", "recovery", "rocha", "estrutura"]:
            xlsx_path = list(pdf.glob(f"*.{schema}.xlsx"))
            if xlsx_path:
                schemas[schema] = carregar_xlsx(xlsx_path[0])
            else:
                schemas[schema] = None

        for pg in sampled:
            md = pages[pg - 1]["markdown"]
            pg_checks = []

            for schema, rows in schemas.items():
                if not rows or len(rows) < 2:
                    continue
                hdr = rows[0]
                # Acha linha desta página
                try:
                    i_pg = hdr.index("pagina")
                except ValueError:
                    continue
                for row in rows[1:]:
                    try:
                        if row[i_pg] == str(pg) or row[i_pg] == pg:
                            checks = campos_para_checar(schema, hdr, row)
                            for lbl, val in checks:
                                pg_checks.append((lbl, val))
                            break
                    except:
                        continue

            # Checa cada valor contra markdown
            for lbl, val in pg_checks:
                total_checagens += 1
                pdf_total += 1
                if value_in_md(val, md):
                    total_passes += 1
                    pdf_passes += 1
                else:
                    total_falhas += 1
                    pdf_falhas += 1
                    W(f"  ❌ pg {pg}: {lbl} = '{val}' — NÃO encontrado no markdown")

        if pdf_falhas == 0:
            W(f"  ✅ Todas as {pdf_total} checagens OK")
        else:
            W(f"  ⚠️  {pdf_passes}/{pdf_total} passaram ({pdf_falhas} falhas)")
        W()
        resultados.append((stem, pdf_passes, pdf_total, pdf_falhas))

    # Resumo
    W("---")
    W("# Resumo Geral")
    W()
    W(f"| PDF | Passaram | Total | Falhas | % |")
    W(f"|-----|----------|-------|--------|---|")
    for stem, p, t, f in resultados:
        pct = 100 * p / max(t, 1)
        W(f"| {stem} | {p} | {t} | {f} | {pct:.0f}% |")
    W()
    W(f"**Total: {total_passes}/{total_checagens} passaram ({total_falhas} falhas)**")
    W(f"**Precisão geral: {100 * total_passes / max(total_checagens, 1):.1f}%**")
    W()

    OUT.write_text("\n".join(lines))
    print(f"Relatório salvo: {OUT}")
    print(f"{len(pdfs)} PDFs, {total_checagens} checks, {total_passes} passes, {total_falhas} falhas")

if __name__ == "__main__":
    main()
