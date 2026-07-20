"""Qualidade automática: valida regras de domínio em todos os PDFs processados.

Uso:
    uv run python usages/quality_score.py

Gera: output/quality_report.xlsx com abas Resumo, Detalhes, Métricas, Overlaps.
"""

import json
import os
import re
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

_HERE = Path(__file__).resolve().parent
_PROJECT = _HERE.parent
_MISTRAL_DIR = _PROJECT / "output" / "mistral"

GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
YELLOW = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")

SUPPORTED_SCHEMAS = ["collar", "coordinate", "assay", "recovery", "rocha", "estrutura", "rocha_1"]


# ── Helpers ────────────────────────────────────────────────

def _load_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text())
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _records_with_page(data: dict):
    """Itera sobre (page_key, record) de um JSON de extração."""
    for page_key, v in data.items():
        if isinstance(v, dict):
            for entity, records in v.items():
                if isinstance(records, list):
                    for rec in records:
                        yield page_key, entity, rec


def _pdf_stem(pdf_dir: Path) -> str:
    for f in os.listdir(pdf_dir):
        if f.endswith(".assay.json"):
            return f[: -len(".assay.json")]
    return pdf_dir.name


def _has_rocha_1(pdf_dir: Path, stem: str) -> bool:
    return (pdf_dir / f"{stem}.rocha_1.json").exists()


def _safe_float(v):
    if v is None:
        return None
    try:
        return float(v)
    except (ValueError, TypeError):
        return None


def _safe_str(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s in ("null", "None", ""):
        return ""
    return s


# ── Validação ──────────────────────────────────────────────

# Cache de markdown por PDF
_MD_CACHE: dict[str, list[str]] = {}
_FURO_PATTERN = re.compile(r"FURO\s*N[º°.]*\s*[\w\s\/-]+|HOLE\s*N[º°.]*\s*[\w\s\/-]+", re.IGNORECASE)


def _load_md_pages(pdf_name: str) -> list[str]:
    """Carrega .md e divide em páginas. Cacheado."""
    if pdf_name in _MD_CACHE:
        return _MD_CACHE[pdf_name]
    pdf_dir = _MISTRAL_DIR / pdf_name
    md_file = None
    for f in os.listdir(pdf_dir):
        if f.endswith(".md") and not f.endswith(".document.json"):
            md_file = pdf_dir / f
            break
    if not md_file:
        _MD_CACHE[pdf_name] = []
        return []
    text = md_file.read_text()
    pages = re.split(r"--- PAGE BREAK ---", text)
    _MD_CACHE[pdf_name] = pages
    return pages


def _page_has_furo(pdf_name: str, page_key: str) -> bool:
    """Verifica se o markdown da página contém um identificador de furo."""
    pages = _load_md_pages(pdf_name)
    if not pages:
        return True  # sem markdown, mantém violação
    try:
        idx = int(page_key.split("_")[1]) - 1
        if idx < len(pages):
            return bool(_FURO_PATTERN.search(pages[idx]))
    except (ValueError, IndexError):
        pass
    return False  # página não encontrada no markdown

def _extract_furo_from_md(pdf_name: str, page_key: str) -> str | None:
    """Extrai o nome do furo do markdown da página, se presente."""
    pages = _load_md_pages(pdf_name)
    if not pages:
        return None
    try:
        idx = int(page_key.split("_")[1]) - 1
        if idx >= len(pages):
            return None
        m = _FURO_PATTERN.search(pages[idx])
        if m:
            name = m.group(0)
            # Limpa prefixo e espaços extras
            name = re.sub(r"^FURO\s*N[º°.]*\s*|^HOLE\s*N[º°.]*\s*", "", name, flags=re.IGNORECASE)
            return name.strip()
    except (ValueError, IndexError):
        pass
    return None


def _get_md_page(pdf_name: str, page_key: str) -> str | None:
    """Retorna o markdown de uma página específica."""
    pages = _load_md_pages(pdf_name)
    if not pages:
        return None
    try:
        idx = int(page_key.split("_")[1]) - 1
        if 0 <= idx < len(pages):
            return pages[idx]
    except (ValueError, IndexError):
        pass
    return None


def _clean_number(s: str) -> str:
    """Extrai apenas dígitos e ponto decimal, remove separadores de milhar."""
    s = re.sub(r"[^\d.,]", "", s.replace(",", "."))
    # Remove pontos de milhar: ponto seguido de exatamente 3 dígitos
    s = re.sub(r"\.(\d{3})", r"\1", s)
    # Remove .0 final e pontos soltos
    s = re.sub(r"\.0$", "", s)
    s = s.rstrip(".")
    return s


def _valor_no_md(md_page: str | None, valor: str | int | float | None) -> bool:
    """Verifica se um valor (ou variação) existe no markdown."""
    if not md_page or valor is None:
        return False
    v = str(valor).strip()
    if v in ("None", "null", ""):
        return False

    md_flat = re.sub(r"\s+", " ", md_page)

    # 1. Exata case-insensitive
    if v.lower() in md_flat.lower():
        return True

    # 2. Comparação por dígitos puros (ignora pontuação)
    v_digits = re.sub(r"[^\d]", "", v)
    md_digits = re.sub(r"[^\d]", "", md_flat)
    if len(v_digits) >= 4:
        if v_digits in md_digits:
            return True
    if len(md_digits) >= 4:
        if md_digits in v_digits:
            return True

    # 3. Números limpos (remove milhar, .0)
    v_clean = _clean_number(v)
    md_clean = _clean_number(md_flat)
    if len(v_clean) >= 3 and v_clean in md_clean:
        return True
    if len(md_clean) >= 3 and md_clean in v_clean:
        return True

    # 4. Comparação numérica aproximada
    try:
        v_float = float(v.replace(",", "."))
        for token in md_flat.replace(",", ".").split():
            token_clean = re.sub(r"[^\d.]", "", token)
            if not token_clean:
                continue
            try:
                t_float = float(token_clean)
                if abs(t_float - v_float) < 0.01:
                    return True
            except ValueError:
                continue
    except (ValueError, TypeError):
        pass

    return False


def _v(pagina, furo, entidade, campo, valor, regra, pdf_name, page_key, termos_busca=None):
    """Cria dict de violação com tipo: alucinação / documento / extração."""
    md_page = _get_md_page(pdf_name, page_key)
    if termos_busca and md_page:
        ctx = _md_context_snippet(md_page, termos_busca)
    elif md_page:
        ctx = _md_context_snippet(md_page, [str(valor), campo])
    else:
        ctx = "sem md"

    # Classifica
    v_str = str(valor) if valor is not None else ""
    no_md = not _valor_no_md(md_page, valor)
    if not v_str or v_str in ("None", "null", ""):
        # Valor vazio no JSON → extração perdeu algo
        tipo = "extração"
    elif no_md:
        tipo = "alucinação"
    else:
        tipo = "documento"

    return dict(
        pagina=pagina, furo=furo, entidade=entidade, campo=campo,
        valor=str(valor), regra=regra, contexto=ctx, tipo=tipo,
    )


def _md_context_snippet(md_page: str | None, termos: list[str], max_chars: int = 150) -> str:
    """Extrai um snippet do markdown ao redor do primeiro termo encontrado."""
    if not md_page:
        return "sem md"
    for termo in termos:
        t = str(termo).strip().replace("\n", " ")
        if not t or t in ("None", "null", ""):
            continue
        md_flat = re.sub(r"\s+", " ", md_page)
        t_flat = re.sub(r"\s+", " ", t)
        # Tenta variações do termo
        for variante in [t_flat[:30], t_flat[:20], t_flat[:10]]:
            if not variante:
                continue
            idx = md_flat.lower().find(variante.lower())
            if idx >= 0:
                start = max(0, idx - 40)
                end = min(len(md_flat), idx + max_chars)
                snippet = md_flat[start:end]
                if start > 0:
                    snippet = "..." + snippet
                if end < len(md_flat):
                    snippet = snippet + "..."
                return snippet
    return "(não encontrado no md)"


def _check_nome_do_furo(violations: list, pdf_name: str, page_key: str, entity: str, furo: str, valor_original):
    """Adiciona violação de nome_do_furo só se o md da página realmente contém o identificador."""
    md_page = _get_md_page(pdf_name, page_key)
    md_has_furo = _page_has_furo(pdf_name, page_key)
    if md_has_furo:
        furo_in_md = _extract_furo_from_md(pdf_name, page_key)
        msg = f"nulo mas md contém '{furo_in_md}'" if furo_in_md else "nulo (md tem furo não extraído)"
        violations.append(_v(page_key, furo, entity, "nome_do_furo", str(valor_original), msg, pdf_name, page_key, [furo_in_md or "FURO"]))


def _validate_schema(data: dict, schema: str, pdf_name: str) -> tuple[list[dict], list[dict]]:
    """Retorna (violations, overlaps)."""
    violations: list[dict] = []
    overlaps: list[dict] = []
    by_furo_intervals: dict[str, list[tuple[float, float, str, str]]] = defaultdict(list)

    for page_key, entity, r in _records_with_page(data):
        furo = _safe_str(r.get("nome_do_furo"))

        if schema == "collar":
            if not furo:
                _check_nome_do_furo(violations, pdf_name, page_key, entity, furo, r.get("nome_do_furo"))
            prof = r.get("Profundidade")
            if prof is not None:
                pf = _safe_float(prof)
                if pf is None:
                    violations.append(_v(page_key, furo, entity, "Profundidade", str(prof), "deve ser numérico", pdf_name, page_key, [str(prof)]))
                elif pf <= 0:
                    violations.append(_v(page_key, furo, entity, "Profundidade", str(prof), "deve ser > 0", pdf_name, page_key, [str(prof)]))
            local = r.get("local_sondagem")
            ls = _safe_str(local)
            if ls and ls not in ("Superfície", "Subsolo"):
                violations.append(_v(page_key, furo, entity, "local_sondagem", str(local), "deve ser Superfície ou Subsolo", pdf_name, page_key, [str(local), "Superfície", "Subsolo"]))
            dir_ = r.get("direcao")
            ds = _safe_str(dir_)
            if ds:
                if not re.search(r"\d", ds):
                    violations.append(_v(page_key, furo, entity, "direcao", str(dir_), "deve conter número (azimute)", pdf_name, page_key, [str(dir_), "direção", "DIREÇÃO"]))

        elif schema == "coordinate":
            if not furo:
                _check_nome_do_furo(violations, pdf_name, page_key, entity, furo, r.get("nome_do_furo"))
            for campo in ("coordenada_s", "coordenada_w"):
                val = r.get(campo)
                vf = _safe_float(val)
                if val is not None:
                    if vf is None:
                        violations.append(_v(page_key, furo, entity, campo, str(val), "deve ser numérico", pdf_name, page_key, [str(val)]))
                    else:
                        if vf < 1000 or vf > 100_000_000:
                            violations.append(_v(page_key, furo, entity, campo, str(val), f"valor suspeito (fora de faixa UTM): {vf}", pdf_name, page_key, [str(val)]))
            elev = r.get("elevacao")
            ef = _safe_float(elev)
            if elev is not None and ef is not None and (ef < 0 or ef > 3000):
                violations.append(_v(page_key, furo, entity, "elevacao", str(elev), "fora da faixa esperada (0-2000m)", pdf_name, page_key, [str(elev), "ELEVAÇÃO", "elevação"]))

        elif schema in ("assay", "recovery", "rocha", "estrutura", "rocha_1"):
            if not furo:
                _check_nome_do_furo(violations, pdf_name, page_key, entity, furo, r.get("nome_do_furo"))

            # De / Ate
            de = r.get("De") or r.get("intervalo_inicio")
            ate = r.get("Ate") or r.get("intervalo_fim")
            de_f = _safe_float(de)
            ate_f = _safe_float(ate)
            if de_f is not None and ate_f is not None:
                if de_f >= ate_f:
                    violations.append(_v(page_key, furo, entity, "De/Ate", f"{de} >= {ate}", "De deve ser < Ate", pdf_name, page_key, [str(de), str(ate)]))
                elif furo:
                    by_furo_intervals[furo].append((de_f, ate_f, page_key, entity))

            # específicos por schema
            if schema == "recovery":
                pct = r.get("percentual_recuperado")
                pct_f = _safe_float(pct)
                if pct_f is not None and pct_f > 100:
                    violations.append(_v(page_key, furo, entity, "percentual_recuperado", str(pct), f"não pode exceder 100%: {pct_f}", pdf_name, page_key, [str(pct), "%", "recuperação"]))
                elif pct_f is not None and pct_f < 0:
                    violations.append(_v(page_key, furo, entity, "percentual_recuperado", str(pct), f"não pode ser negativo: {pct_f}", pdf_name, page_key, [str(pct)]))

            if schema == "rocha" or schema == "rocha_1":
                tipos = r.get("tipos_de_rocha")
                if not tipos or _safe_str(tipos) in ("",):
                    violations.append(_v(page_key, furo, entity, "tipos_de_rocha", str(tipos), "não pode ser vazio", pdf_name, page_key, ["TIPOS DE ROCHA", "tipos_de_rocha"]))

            if schema == "rocha_1":
                codigos = r.get("codigo_rocha")
                if codigos is None:
                    violations.append(_v(page_key, furo, entity, "codigo_rocha", str(codigos), "campo ausente", pdf_name, page_key, ["codigo_rocha"]))

            if schema == "estrutura":
                for campo in ("s1", "s2"):
                    val = r.get(campo)
                    if val is not None:
                        try:
                            v = int(float(val))
                            if v < 0 or v > 360:
                                violations.append(_v(page_key, furo, entity, campo, str(val), "fora da faixa 0-360", pdf_name, page_key, [str(val), campo]))
                        except (ValueError, TypeError):
                            violations.append(_v(page_key, furo, entity, campo, str(val), "deve ser inteiro (contaminação?)", pdf_name, page_key, [str(val), campo]))

    # Overlaps
    for furo, intervals in by_furo_intervals.items():
        intervals.sort(key=lambda x: x[0])
        for i in range(len(intervals) - 1):
            curr_end = intervals[i][1]
            next_start = intervals[i + 1][0]
            if curr_end > next_start:
                overlaps.append(dict(
                    furo=furo,
                    intervalo_1=f"{intervals[i][0]}-{intervals[i][1]}",
                    intervalo_2=f"{intervals[i+1][0]}-{intervals[i+1][1]}",
                    sobreposicao=round(curr_end - next_start, 2),
                    pagina_1=intervals[i][2],
                    pagina_2=intervals[i+1][2],
                ))

    return violations, overlaps


# ── Métricas ───────────────────────────────────────────────

def _compute_metrics(data: dict, schema: str) -> list[tuple[str, str]]:
    """Retorna lista de (métrica, valor)."""
    metrics: list[tuple[str, str]] = []
    all_records = list(r for _, _, r in _records_with_page(data))

    if not all_records:
        metrics.append(("total_registros", "0"))
        return metrics

    metrics.append(("total_registros", str(len(all_records))))

    if schema in ("assay", "recovery", "rocha", "estrutura", "rocha_1"):
        furos = set()
        for _, _, r in _records_with_page(data):
            f = _safe_str(r.get("nome_do_furo"))
            if f:
                furos.add(f)
        metrics.append(("furos_distintos", str(len(furos))))

    if schema == "assay":
        au_vals = []
        amostras = 0
        paginas = set()
        for pg, _, r in _records_with_page(data):
            paginas.add(pg)
            au = r.get("teor_au")
            if au is not None:
                af = _safe_float(au)
                if af is not None:
                    au_vals.append(af)
            amostra = r.get("numero_amostra")
            if _safe_str(amostra):
                amostras += 1
        metrics.append(("paginas_com_teor", str(len(paginas))))
        metrics.append(("amostras_com_numero", str(amostras)))
        if au_vals:
            metrics.append(("au_max_g/t", str(max(au_vals))))
            metrics.append(("au_medio_g/t", str(round(sum(au_vals) / len(au_vals), 2))))

    if schema == "recovery":
        pcts = []
        above = 0
        for _, _, r in _records_with_page(data):
            pct = r.get("percentual_recuperado")
            pf = _safe_float(pct)
            if pf is not None:
                pcts.append(pf)
                if pf > 100:
                    above += 1
        metrics.append(("recuperacao_acima_100%", str(above)))
        if pcts:
            metrics.append(("recuperacao_media_%", str(round(sum(pcts) / len(pcts), 1))))

    if schema in ("rocha", "rocha_1"):
        sem_tipos = 0
        for _, _, r in _records_with_page(data):
            tipos = r.get("tipos_de_rocha")
            if not tipos or _safe_str(tipos) == "":
                sem_tipos += 1
        metrics.append(("registros_sem_tipo", str(sem_tipos)))

    if schema == "rocha_1":
        com_codigo = 0
        for _, _, r in _records_with_page(data):
            c = r.get("codigo_rocha")
            if c and isinstance(c, list) and len(c) > 0:
                com_codigo += 1
        metrics.append(("registros_com_codigo", str(com_codigo)))

    return metrics


# ── Main ───────────────────────────────────────────────────

def main():
    wb = openpyxl.Workbook()
    ws_resumo = wb.active
    ws_resumo.title = "Resumo"
    ws_detalhes = wb.create_sheet("Detalhes")
    ws_metricas = wb.create_sheet("Métricas")
    ws_overlaps = wb.create_sheet("Overlaps")

    # ── Cabeçalhos ──
    resumo_headers = ["PDF", "Schema", "Registros", "Alucinações", "Documento", "Score %", "Overlaps"]
    ws_resumo.append(resumo_headers)
    for c in range(1, len(resumo_headers) + 1):
        cell = ws_resumo.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    detalhes_headers = ["PDF", "Schema", "Página", "Furo", "Campo", "Valor", "Tipo", "Regra", "Contexto MD"]
    ws_detalhes.append(detalhes_headers)
    for c in range(1, len(detalhes_headers) + 1):
        cell = ws_detalhes.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    metricas_headers = ["PDF", "Schema", "Métrica", "Valor"]
    ws_metricas.append(metricas_headers)
    for c in range(1, len(metricas_headers) + 1):
        cell = ws_metricas.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    overlap_headers = ["PDF", "Schema", "Furo", "Intervalo 1", "Intervalo 2", "Sobreposição (m)"]
    ws_overlaps.append(overlap_headers)
    for c in range(1, len(overlap_headers) + 1):
        cell = ws_overlaps.cell(row=1, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT

    skip_pdfs = {"doc000"}

    pdf_dirs = sorted(
        d for d in os.listdir(_MISTRAL_DIR)
        if os.path.isdir(_MISTRAL_DIR / d) and d not in skip_pdfs
    )
    all_summary = []

    for pdf_name in pdf_dirs:
        pdf_dir = _MISTRAL_DIR / pdf_name
        stem = _pdf_stem(pdf_dir)

        for schema_name in SUPPORTED_SCHEMAS:
            if schema_name == "rocha_1" and not _has_rocha_1(pdf_dir, stem):
                continue

            path = pdf_dir / f"{stem}.{schema_name}.json"
            if not path.exists():
                continue

            data = _load_json(path)
            records = list(_records_with_page(data))

            if not records:
                row = ws_resumo.max_row + 1
                ws_resumo.append([pdf_name, schema_name, 0, 0, 0, 100.0, 0])
                all_summary.append((pdf_name, schema_name, 0, 0, 0, 100.0, 0))
                continue

            violations, overlaps = _validate_schema(data, schema_name, pdf_name)

            # Classificar violações
            alucinacoes = [v for v in violations if v.get("tipo") == "alucinação"]
            documentos = [v for v in violations if v.get("tipo") != "alucinação"]

            # Detalhes
            for v in violations:
                ws_detalhes.append([
                    pdf_name, schema_name,
                    v.get("pagina", ""), v.get("furo", ""),
                    v["campo"], v["valor"], v.get("tipo", "?"), v["regra"], v.get("contexto", ""),
                ])

            # Overlaps
            for ov in overlaps:
                ws_overlaps.append([
                    pdf_name, schema_name,
                    ov["furo"], ov["intervalo_1"], ov["intervalo_2"], ov["sobreposicao"],
                ])

            # Métricas
            for metric_name, metric_val in _compute_metrics(data, schema_name):
                ws_metricas.append([pdf_name, schema_name, metric_name, metric_val])

            # Score (só alucinações penalizam)
            n_records = len(records)
            n_alu = len(alucinacoes)
            n_doc = len(documentos)
            score = round(100 * (1 - n_alu / max(n_records, 1)), 1)
            all_summary.append((pdf_name, schema_name, n_records, n_alu, n_doc, score, len(overlaps)))

            row = ws_resumo.max_row + 1
            ws_resumo.append([pdf_name, schema_name, n_records, n_alu, n_doc, score, len(overlaps)])
            score_cell = ws_resumo.cell(row=row, column=6)
            if score >= 95:
                score_cell.fill = GREEN
                score_cell.font = Font(bold=True, color="006100")
            elif score >= 80:
                score_cell.fill = YELLOW
                score_cell.font = Font(bold=True, color="9C5700")
            else:
                score_cell.fill = RED
                score_cell.font = Font(bold=True, color="9C0006")

    # Média geral
    if all_summary:
        ws_resumo.append([])
        scores = [s[5] for s in all_summary if s[5] is not None]
        avg = round(sum(scores) / len(scores), 1) if scores else 0
        total_alu = sum(s[3] for s in all_summary if s[3] is not None)
        total_doc = sum(s[4] for s in all_summary if s[4] is not None)
        row = ws_resumo.max_row + 1
        ws_resumo.append(["MÉDIA GERAL", "", "", total_alu, total_doc, avg, ""])
        cell = ws_resumo.cell(row=row, column=6)
        cell.font = Font(bold=True, size=13)

    # Largura
    for ws in [ws_resumo, ws_detalhes, ws_metricas, ws_overlaps]:
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 22
    ws_detalhes.column_dimensions["I"].width = 80
    for row in ws_detalhes.iter_rows(min_row=2, max_row=ws_detalhes.max_row, min_col=9, max_col=9):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    out_path = _PROJECT / "output" / "quality_report.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    n_pdfs = len(pdf_dirs)
    n_combos = len(all_summary)
    all_scores = [s[5] for s in all_summary if s[5] is not None]
    avg_score = round(sum(all_scores) / len(all_scores), 1) if all_scores else 0
    print(f"Relatório salvo: {out_path}")
    print(f"  {n_pdfs} PDFs, {n_combos} schema-PDF combinações")
    print(f"  Score médio: {avg_score:.1f}%")


if __name__ == "__main__":
    main()
