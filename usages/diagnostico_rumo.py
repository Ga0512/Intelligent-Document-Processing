"""Diagnóstico de rumo_verdadeiro de UM PDF → planilha de suspeitos para revisão humana.

    python usages/diagnostico_rumo.py <stem> [pasta] [--src output/xlsx_pos_nfuro_rumo]

Saída: output/diagnostico_rumo_<stem>.csv
    pagina, furo, depth, rumo_atual, correcao_sugerida, confianca, motivo, no_documento

Mesmo fluxo do nome do furo: aqui só entra o que as regras automáticas do
pos_processamento NÃO resolvem (separador de grau pela posição, letra `o` no
lugar do grau, letra cardeal pela maioria do próprio furo). Sobra o que precisa
de olho humano — tipicamente o furo em que o OCR errou a letra em TODAS as
linhas, então não há leitura válida para votar (R-609: as 5 leituras terminam
em `t`, que pode ser W ou E).

A coluna `no_documento` traz a linha do markdown do OCR com DIREÇÃO/RUMO
daquela página: é o que a pessoa compara com a imagem do PDF.

Se o CSV já existe (provavelmente revisado), grava em ..._novo.csv — nunca
apaga decisões humanas sem --force.

Revisão: preencher correcao_sugerida. Depois as linhas revisadas vão para
output/correcoes_valor_<stem>.csv no formato que o aplica_nfuro.py já consome:
    survey,<pagina>,<furo>,,rumo_verdadeiro,<rumo_atual>,<rumo_certo>,<motivo>
"""
import csv
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from usages.pos_processamento import rumo_grau_zero, rumo_letra, rumo_motivo  # noqa: E402

_DIR_MD = re.compile(r"(?:DIRE[ÇC][ÃA]O|RUMO)[^\n|]{0,34}", re.I)


def _pontas(v) -> tuple[str | None, str | None]:
    s = str(v or "")
    p = re.match(r"^\s*([A-Za-z])", s)
    u = re.search(r"([A-Za-z])\s*$", s)
    return (p.group(1).upper() if p else None), (u.group(1).upper() if u else None)


def main() -> None:
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    force = "--force" in sys.argv
    src = next((a.split("=", 1)[1] for a in sys.argv if a.startswith("--src=")),
               "output/xlsx_pos_nfuro_rumo")
    stem = args[0]
    pasta = args[1] if len(args) > 1 else stem

    md = {x["index"] + 1: x["markdown"] for x in json.loads(
        (ROOT / "output/mistral" / pasta / f"{stem}.pages.json").read_text(encoding="utf-8"))}

    wb = openpyxl.load_workbook(ROOT / src / stem / f"{stem}.survey.xlsx", read_only=True)
    ws = wb.active
    h = {str(c).strip().lower(): i for i, c in enumerate(next(ws.iter_rows(values_only=True))) if c}
    rows = [r for r in ws.iter_rows(min_row=2, values_only=True)]
    wb.close()

    # votos de letra por furo, só das leituras já válidas (mesma regra do passo 6)
    from collections import Counter, defaultdict
    pref: dict[str, Counter] = defaultdict(Counter)
    suf: dict[str, Counter] = defaultdict(Counter)
    for r in rows:
        f = str(r[h["bhid"]] or "").strip().upper()
        v = r[h["rumo_verdadeiro"]]
        if f and not rumo_motivo(v):
            a, b = _pontas(v)
            if a in ("N", "S"):
                pref[f][a] += 1
            if b in ("E", "W"):
                suf[f][b] += 1

    linhas = []
    for r in rows:
        v = r[h["rumo_verdadeiro"]]
        mot = rumo_motivo(v)
        if not mot or mot == "vazio":
            continue
        furo = str(r[h["bhid"]] or "").strip().upper()
        pg = r[h["pagina"]]
        # o que as regras automáticas ainda resolveriam não entra na revisão
        if rumo_grau_zero(v)[0] or rumo_letra(v, pref[furo], suf[furo])[0]:
            continue
        ctx = _DIR_MD.search(md.get(pg, "") if isinstance(pg, int) else "")
        sug = conf = ""
        if "não tem maioria clara" in mot:
            sug, conf = "?", "revisar"
        elif "nenhum corte" in mot:
            sug, conf = "?", "revisar"      # letra cardeal lida como dígito
        elif "sem número" in mot:
            sug, conf = "", "em branco no documento"
        else:
            sug, conf = "?", "revisar"
        linhas.append({"pagina": pg, "furo": furo, "depth": r[h["depth"]],
                       "rumo_atual": v, "correcao_sugerida": sug, "confianca": conf,
                       "motivo": mot,
                       "no_documento": ctx.group().strip() if ctx else ""})

    linhas.sort(key=lambda x: (x["confianca"] != "revisar", str(x["furo"]), x["depth"] or 0))
    out = ROOT / "output" / f"diagnostico_rumo_{stem}.csv"
    if out.exists() and not force:
        out = out.with_name(f"diagnostico_rumo_{stem}_novo.csv")
        print(f"AVISO: já existe um CSV revisado — gravando em {out.name} (use --force)")
    with out.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["pagina", "furo", "depth", "rumo_atual",
                                           "correcao_sugerida", "confianca", "motivo",
                                           "no_documento"])
        w.writeheader()
        w.writerows(linhas)

    rev = [x for x in linhas if x["confianca"] == "revisar"]
    furos = sorted({x["furo"] for x in rev})
    print(f"{stem}: {len(linhas)} linhas suspeitas ({len(rev)} para revisar em "
          f"{len(furos)} furos) -> {out}")
    if furos:
        print(f"  furos: {', '.join(furos)}")


if __name__ == "__main__":
    main()
