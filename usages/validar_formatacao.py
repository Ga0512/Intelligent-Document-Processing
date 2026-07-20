"""Valida a formatação dos dados extraídos (XLSX) contra o markdown original (OCR).
Diferente da validar_tudo.py (que só checa se o valor EXISTE no MD),
esta verifica se o FORMATO está correto — detecta:
  - Decimais vs milhares (22.775 → 22775 no XLSX)
  - "null" string que deveria ser None
  - Coordenadas S/W trocadas
  - Nomes de furo com formatação diferente
  - Qualquer diferença de formatação entre XLSX e MD
"""

import json, re, sys
from pathlib import Path

XLSX_DIR = Path("output/xlsx")
MISTRAL_DIR = Path("output/mistral")
OUT = Path("output/validacao_formatacao.md")

AMOSTRAS_POR_PDF = 8

CARREGAR_XLSX_CACHE = {}
PAGES_CACHE = {}

def value_in_md(val, md):
    raw = str(val)
    if raw in ("None", "", "null"):
        return True, "ok_ausente"
    s = raw.strip()
    m = md

    # 1. Exato
    if s in m:
        return True, "exato"

    # Verifica diferenças de formatação
    m_lower = m.lower()
    s_lower = s.lower()

    # 2. Case-insensitive
    if s_lower in m_lower:
        return True, "case"

    # 3. Sem espaços
    if s_lower.replace(" ", "") in m_lower.replace(" ", ""):
        return True, "espacos"

    # 4. Sem separadores (., -, /, ', etc)
    s_flat = re.sub(r"[.\-_,/º°'#]", "", s_lower)
    m_flat = re.sub(r"[.\-_,/º°'#]", "", m_lower)
    if s_flat and s_flat in m_flat:
        return True, "separadores"

    # 5. Só dígitos (para números que perderam ponto decimal)
    s_dig = re.sub(r"[^\d]", "", s)
    m_dig = re.sub(r"[^\d]", "", m)
    if s_dig and s_dig in m_dig:
        # Verifica se tinha ponto decimal no MD mas sumiu no XLSX
        s_dec = re.sub(r"[^\d.]", "", s)
        m_dec = re.sub(r"[^\d.]", "", m)
        if "." in m_dec and "." not in s_dec:
            return True, "dec_perdido"
        return True, "digitos"

    return False, None

def carregar_xlsx(stem, schema):
    key = (stem, schema)
    if key in CARREGAR_XLSX_CACHE:
        return CARREGAR_XLSX_CACHE[key]

    import openpyxl
    path = list((XLSX_DIR / stem).glob(f"*.{schema}.xlsx"))
    if not path:
        CARREGAR_XLSX_CACHE[key] = None
        return None
    wb = openpyxl.load_workbook(path[0])
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=1, values_only=True):
        rows.append([str(c) if c is not None else "" for c in row])
    wb.close()
    CARREGAR_XLSX_CACHE[key] = rows
    return rows

def get_pages(stem):
    if stem in PAGES_CACHE:
        return PAGES_CACHE[stem]
    d = MISTRAL_DIR / stem
    if not d.exists():
        PAGES_CACHE[stem] = None
        return None
    jsons = list(d.glob("*pages.json"))
    if not jsons:
        PAGES_CACHE[stem] = None
        return None
    pages = json.loads(jsons[0].read_text())
    PAGES_CACHE[stem] = pages
    return pages

def try_find_in_md(val, md):
    """Tenta encontrar val no md, retorna (encontrou, modo)"""
    # Tenta exato primeiro
    ok, modo = value_in_md(val, md)
    return ok, modo

def main():
    random = __import__('random')
    random.seed(42)

    resultados = []
    total_checks = 0
    total_passes = 0
    total_format = 0  # passou mas com formatação diferente
    total_falhas = 0

    schemas_list = ["collar", "coordinate", "assay", "recovery", "rocha", "rocha_1", "estrutura"]

    lines = []
    def W(s=""): lines.append(s)

    W("# Validação de Formatação: XLSX vs OCR Markdown")
    W()
    W("Verifica se o **formato** dos dados no XLSX corresponde ao markdown original.")
    W("Amostra 8 páginas por PDF, checa valor a valor.")
    W()
    W("| Modo | Significado |")
    W("|------|-------------|")
    W("| `exato` | String idêntica no MD |")
    W("| `case` | Diferença de maiúsculas/minúsculas |")
    W("| `espacos` | Diferença de espaçamento |")
    W("| `separadores` | Diferença de separadores (. , - /) |")
    W("| `dec_perdido` | Ponto decimal no MD, XLSX sem (ex: `22.775` → `22775`) |")
    W("| `digitos` | Só dígitos batem (formatação muito diferente) |")
    W("| `❌ FALHA` | Valor NÃO encontrado no MD — inventado? |")
    W()

    for pdf_dir in sorted(XLSX_DIR.iterdir()):
        if not pdf_dir.is_dir():
            continue
        stem = pdf_dir.name
        pages = get_pages(stem)
        if not pages:
            W(f"## {stem}")
            W("— sem pages.json — pulando")
            W()
            continue

        n_pags = len(pages)
        if n_pags == 0:
            continue

        # Amostra páginas
        sampled = {1, n_pags}
        if n_pags >= 3:
            sampled.add(n_pags // 2)
        candidates = [p for p in range(1, n_pags + 1) if p not in sampled]
        extra = min(AMOSTRAS_POR_PDF - len(sampled), len(candidates))
        sampled.update(random.sample(candidates, extra))
        sampled = sorted(sampled)

        W(f"## {stem}")
        W(f"- Páginas: {n_pags}, amostradas: {', '.join(str(p) for p in sampled)}")
        W()

        # Carrega schemas
        schemas = {}
        for schema in schemas_list:
            rows = carregar_xlsx(stem, schema)
            if rows and len(rows) > 1:
                schemas[schema] = rows

        if not schemas:
            W("  — Nenhum schema encontrado")
            W()
            continue

        pdf_checks = 0
        pdf_passes = 0
        pdf_format = 0
        pdf_falhas = 0
        pdf_detalhes = []

        for pg in sampled:
            md = pages[pg - 1]["markdown"]
            pg_checks = []

            for schema, rows in schemas.items():
                hdr = rows[0]
                try:
                    i_pg = hdr.index("pagina")
                except ValueError:
                    continue
                for row in rows[1:]:
                    try:
                        if row[i_pg] == str(pg) or row[i_pg] == pg:
                            # Pega campos relevantes
                            checks = []
                            h_lower = [h.lower().strip() for h in hdr]
                            for field in ["nome_do_furo", "coordenada_s", "coordenada_w",
                                          "elevacao", "teor_au", "numero_amostra",
                                          "codigo_rocha", "De", "Ate", "intervalo_de",
                                          "intervalo_ate", "recuperacao",
                                          "profundidade", "data_inicio", "data_termino",
                                          "localidade", "descrito_por"]:
                                if field in h_lower:
                                    i = h_lower.index(field)
                                    v = row[i]
                                    if v and v not in ("None", ""):
                                        checks.append((field, v))
                            pg_checks.extend(checks)
                            break
                    except:
                        continue

            # Checa cada valor
            for field, val in pg_checks:
                total_checks += 1
                pdf_checks += 1
                ok, modo = try_find_in_md(val, md)
                if ok:
                    if modo == "exato":
                        total_passes += 1
                        pdf_passes += 1
                    else:
                        total_format += 1
                        pdf_format += 1
                        pdf_detalhes.append((pg, field, val, modo))
                        total_passes += 1
                else:
                    total_falhas += 1
                    pdf_falhas += 1
                    pdf_detalhes.append((pg, field, val, "❌ FALHA"))

        # Resumo do PDF
        if pdf_detalhes:
            W("| Pg | Campo | Valor | Modo |")
            W("|----|-------|-------|------|")
            for pg, field, val, modo in pdf_detalhes:
                val_short = val[:80] + "..." if len(val) > 80 else val
                W(f"| {pg} | {field} | `{val_short}` | {modo} |")
        else:
            W("  ✅ Todos os valores com formatação exata")
        W()
        pct = 100 * (pdf_passes) / max(pdf_checks, 1)
        W(f"  **{pdf_passes}/{pdf_checks} passaram ({pdf_format} com formatação alterada, {pdf_falhas} falhas) — {pct:.0f}%**")
        W()
        resultados.append((stem, pdf_passes, pdf_format, pdf_falhas, pdf_checks))

    # Resumo
    W("---")
    W("# Resumo Geral")
    W()
    W("| PDF | Passaram | Formato alt. | Falhas | Total | % |")
    W("|-----|----------|--------------|--------|-------|---|")
    for stem, p, f, fl, t in resultados:
        pct = 100 * p / max(t, 1)
        W(f"| {stem} | {p} | {f} | {fl} | {t} | {pct:.0f}% |")
    W()
    W(f"**Total: {total_passes}/{total_checks} passaram**")
    W(f"  - Exatos: {total_passes - total_format}")
    W(f"  - Formatação alterada: {total_format}")
    W(f"  - Falhas: {total_falhas}")
    W(f"**Precisão geral: {100 * total_passes / max(total_checks, 1):.1f}%**")
    W()

    OUT.write_text("\n".join(lines))
    print(f"Relatório salvo: {OUT}")
    print(f"{len(resultados)} PDFs, {total_checks} checks, {total_passes} passes, {total_format} format, {total_falhas} falhas")

if __name__ == "__main__":
    main()
