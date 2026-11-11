"""Aplica as correções revisadas de UM PDF e gera output/xlsx_pos_nfuro/<stem>/.

    python usages/aplica_nfuro.py <stem> [pasta]      # pasta: se ≠ stem (ex: r_298_318)

Entradas (revisadas por pessoa, em output/):
  diagnostico_furo_<stem>.csv    pagina → correcao_sugerida (nome do furo)
  decisoes_rumo_<stem>.csv       opcional; rumo lido na imagem pela pessoa
      pagina,furo,rumo_errado,rumo_certo,motivo
      (o diagnostico_rumo.py REGENERA o seu próprio CSV; as decisões ficam
       neste arquivo justamente para não serem sobrescritas)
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


def decisao(nome: str) -> Path:
    """Caminho de um arquivo de decisão humana.

    Esses três arquivos — diagnostico_furo, decisoes_rumo, correcoes_valor —
    não são saída de script: `decisoes_rumo` e `correcoes_valor` nenhum script
    escreve, e o `diagnostico_furo` regerado não bate com o revisado (a linha
    da pág 392 do `826 - 880` existe só no arquivo da pessoa). Por isso vivem
    em `output/decisoes/`, separados do que é descartável. Procura lá primeiro
    e cai no lugar antigo, para não quebrar quem ainda tem o arquivo na raiz.
    """
    novo = ROOT / "output" / "decisoes" / nome
    return novo if novo.exists() else ROOT / "output" / nome


def carrega_mapa(stem: str) -> dict[int, str]:
    mapa = {}
    with open(decisao(f"diagnostico_furo_{stem}.csv"), encoding="utf-8") as fh:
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


def _igual(atual, errado: str) -> bool:
    """O valor da célula é o que o CSV chama de errado? Numérico quando os dois
    são número (`23` == `23.0`), texto comparado literalmente — o rumo é string
    (`s 51º56' t`) e um float() nele levantaria ValueError."""
    try:
        return float(atual) == float(errado)
    except (TypeError, ValueError):
        return str(atual).strip() == errado.strip()


def aplica_decisoes_rumo(stg: Path, stem: str) -> None:
    """Aplica output/decisoes_rumo_<stem>.csv ao survey.

    São as correções de rumo que as regras geométricas do passo 6 não resolvem
    e que uma pessoa leu na imagem do PDF (`t`=W no R-609, o `3` inicial = S,
    `500°14'0` = S 56°14' E). O diagnóstico REGENERA o seu CSV a cada rodada,
    então as decisões moram num arquivo próprio: aqui elas são reaplicadas e o
    resultado nunca depende de alguém repetir a revisão.

    Roda antes do pos_processamento: com o valor já correto, as regras do passo
    6 o encontram válido e não mexem nele.
    """
    dc = decisao(f"decisoes_rumo_{stem}.csv")
    if not dc.exists():
        return
    with open(dc, encoding="utf-8") as fh:
        dec = [d for d in csv.DictReader(fh) if d["rumo_certo"] != d["rumo_errado"]]
    if not dec:
        return
    f = stg / f"{stem}.survey.xlsx"
    wb = openpyxl.load_workbook(f)
    ws = wb.active
    h = [str(x.value).strip().lower() if x.value else "" for x in ws[1]]
    i_f, i_r = h.index("bhid"), h.index("rumo_verdadeiro")
    i_p = h.index("pagina") if "pagina" in h else None
    for d in dec:
        n = 0
        for r in ws.iter_rows(min_row=2):
            if str(r[i_f].value or "").strip().upper() != d["furo"].strip().upper():
                continue
            if str(r[i_r].value or "").strip() != d["rumo_errado"].strip():
                continue
            if i_p is not None and d["pagina"] not in ("", "*") and str(r[i_p].value) != d["pagina"]:
                continue
            r[i_r].value = d["rumo_certo"]
            n += 1
        print(f"  rumo {d['furo']} `{d['rumo_errado']}` -> `{d['rumo_certo']}`: {n} linha(s)"
              + ("" if n else "   (não encontrada — o valor já mudou?)"))
    wb.save(f)


def corrige_valores(stg: Path, stem: str) -> None:
    cv = decisao(f"correcoes_valor_{stem}.csv")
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
            if atual is not None and _igual(atual, c["valor_errado"]):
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
        aplica_decisoes_rumo(stg / stem, stem)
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
