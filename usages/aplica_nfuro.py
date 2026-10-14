"""Aplica as correções revisadas de UM PDF e gera output/xlsx_pos_nfuro/<stem>/.

    python usages/aplica_nfuro.py <stem> [pasta]      # pasta: se ≠ stem (ex: r_298_318)

Entradas (revisadas por pessoa, em output/):
  diagnostico_furo_<stem>.csv    pagina → correcao_sugerida (nome do furo)
  correcoes_valor_<stem>.csv     opcional; correções de valor:
      arquivo,pagina,furo,numero_amostra,campo,valor_errado,valor_certo,motivo
      - por linha:  pagina=13, numero_amostra=11478, campo=intervalo_fim, 23 → 28
      - por furo:   pagina=*, valor_errado=*      → todas as linhas do furo (collar)
                    pagina=*, valor_errado=fundo  → fundo do survey de furo sem levantamento

A ORDEM IMPORTA: a correção vem ANTES dos agrupamentos. Renomear no resultado
final deixaria o mesmo furo em várias linhas (E-407 e R-407 separados). Então:
  1. copia output/xlsx/<pasta>/ para uma pasta temporária
  2. troca o nome do furo por página em todos os schemas; nome em maiúsculo
     (nome_do_furo e bhid)
  3. re-agrupa o survey dos furos afetados (consolidate_furo)
  4. aplica as correções de valor
  5. roda o pos_processamento (agrupa collar/coordinate, unidade etc.)
Só a pasta do PDF vai para output/xlsx_pos_nfuro/; o log sai como
log_pos_processamento_<stem>.md. Os outros PDFs da pasta não são tocados.
"""
import csv
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from usages.consolidate_survey import consolidate_furo  # noqa: E402


def _num(v: str):
    return float(v) if "." in v else int(v)


def carrega_mapa(stem: str) -> dict[int, str]:
    mapa = {}
    with open(ROOT / "output" / f"diagnostico_furo_{stem}.csv", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            alvo = r["correcao_sugerida"].strip()
            if re.fullmatch(r"[A-Z]{1,4}-\d+( PROLONGAMENTO)?", alvo):
                mapa[int(r["pagina"])] = alvo
            else:
                print(f"  AVISO pág {r['pagina']}: correção '{alvo}' não é um nome — ignorada")
    return mapa


def renomeia(stg: Path, mapa: dict[int, str]) -> None:
    for f in sorted(stg.glob("*.xlsx")):
        wb = openpyxl.load_workbook(f)
        ws = wb.active
        h = [str(c.value).lower() if c.value else "" for c in ws[1]]
        col = next((h.index(c) for c in ("nome_do_furo", "bhid") if c in h), None)
        if col is None or "pagina" not in h:
            continue
        ip, n = h.index("pagina"), 0
        for r in ws.iter_rows(min_row=2):
            p, v = r[ip].value, r[col].value
            novo = (mapa.get(p) if isinstance(p, int) else None) or (str(v).upper() if v else v)
            if novo != v:
                r[col].value = novo
                n += isinstance(p, int) and p in mapa
        if n and "survey" in f.name:
            hdr = [c.value for c in ws[1]]
            rows = [dict(zip(hdr, [c.value for c in r])) for r in ws.iter_rows(min_row=2)]
            alvo = set(mapa.values())
            por = defaultdict(list)
            for r in rows:
                por[r["bhid"]].append(r)
            novas = []
            for furo, rs in por.items():
                if furo in alvo:
                    o, _ = consolidate_furo(furo, rs, None)
                    novas += [{**x, "arquivo": rs[0]["arquivo"], "bhid": furo,
                               # mesma caixa do arquivo normalizado (ni, tro-pari)
                               "test_type_code": str(x["test_type_code"] or "").lower() or None}
                              for x in o]
                else:
                    novas += rs
            novas.sort(key=lambda x: (x["pagina"] or 0, x["depth"] or 0))
            ws.delete_rows(2, ws.max_row)
            for r in novas:
                ws.append([r.get(c) for c in hdr])
            print(f"  {f.name}: {n} linhas renomeadas; survey re-agrupado {len(rows)} → {len(novas)}")
        elif n:
            print(f"  {f.name}: {n} linhas renomeadas")
        wb.save(f)


def corrige_valores(stg: Path, stem: str) -> None:
    cv = ROOT / "output" / f"correcoes_valor_{stem}.csv"
    if not cv.exists():
        return
    with open(cv, encoding="utf-8") as fh:
        corr = list(csv.DictReader(fh))
    for c in corr:
        f = stg / f"{stem}.{c['arquivo']}.xlsx"
        wb = openpyxl.load_workbook(f)
        ws = wb.active
        h = [str(x.value) if x.value else "" for x in ws[1]]
        achou = 0
        if c["pagina"] == "*":
            nf = next((x for x in ("nome_do_furo", "bhid") if x in h), None)
            linhas = [r for r in ws.iter_rows(min_row=2)
                      if str(r[h.index(nf)].value or "").upper() == c["furo"].upper()]
            alvo = linhas
            if c["valor_errado"] == "fundo":
                ttc = {str(r[h.index("test_type_code")].value or "").lower() for r in linhas}
                deps = [r[h.index("depth")].value for r in linhas
                        if isinstance(r[h.index("depth")].value, (int, float))]
                alvo = ([] if ttc - {"ni", ""} or not deps else
                        [r for r in linhas if r[h.index("depth")].value == max(deps) and max(deps) > 0])
            for r in alvo:
                if r[h.index(c["campo"])].value is not None:
                    r[h.index(c["campo"])].value = _num(c["valor_certo"])
                    achou += 1
            wb.save(f)
            print(f"  correção {c['arquivo']} {c['furo']} {c['campo']} → {c['valor_certo']}: {achou} linha(s)"
                  + ("" if achou else "  (nada a corrigir — furo com levantamento ou sem valor)"))
            continue
        for r in ws.iter_rows(min_row=2):
            v = {h[i]: x.value for i, x in enumerate(r)}
            if str(v.get("pagina")) != c["pagina"]:
                continue
            if c["numero_amostra"] and str(v.get("numero_amostra")) != c["numero_amostra"]:
                continue
            atual = v.get(c["campo"])
            if atual is not None and float(atual) == float(c["valor_errado"]):
                r[h.index(c["campo"])].value = _num(c["valor_certo"])
                achou += 1
        wb.save(f)
        print(f"  correção {c['arquivo']} pág {c['pagina']} {c['campo']} "
              f"{c['valor_errado']}→{c['valor_certo']}: {achou} linha(s)")
        if achou != 1:
            sys.exit(f"ERRO: esperava 1 linha, achei {achou}")


def main() -> None:
    stem = sys.argv[1]
    pasta = sys.argv[2] if len(sys.argv) > 2 else stem
    mapa = carrega_mapa(stem)
    print(f"{stem}: mapa com {len(mapa)} páginas")

    with tempfile.TemporaryDirectory() as tmp:
        stg, out = Path(tmp) / "stg", Path(tmp) / "out"
        shutil.copytree(ROOT / "output/xlsx" / pasta, stg / stem)
        renomeia(stg / stem, mapa)
        corrige_valores(stg / stem, stem)
        rc = subprocess.call([sys.executable, str(ROOT / "usages/pos_processamento.py"),
                              "--pdfs", stem, "--src", str(stg), "--out", str(out)], cwd=ROOT)
        if rc:
            sys.exit(rc)
        dst = ROOT / "output/xlsx_pos_nfuro" / stem
        if dst.exists():
            shutil.rmtree(dst)
        shutil.copytree(out / stem, dst)
        shutil.copy(out / "log_pos_processamento.md",
                    ROOT / "output/xlsx_pos_nfuro" / f"log_pos_processamento_{stem}.md")
    print(f"-> {dst}")


if __name__ == "__main__":
    main()
