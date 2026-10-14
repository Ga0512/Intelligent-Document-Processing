"""Diagnóstico de nome de furo de UM PDF → planilha de suspeitos para revisão humana.

    python usages/diagnostico_nfuro.py <stem> [pasta]      # pasta: se ≠ stem (ex: r_298_318)
    python usages/diagnostico_nfuro.py <stem> --force      # sobrescreve o CSV já revisado

Saída: output/diagnostico_furo_<stem>.csv
    pagina, furo_atual, folhas, correcao_sugerida, confianca, motivo

Se o CSV já existe (provavelmente revisado), grava em ..._novo.csv — nunca
apaga decisões humanas sem --force.

Lê o nome do furo por página no collar de output/xlsx, normalizado com o
normalize_furo do pos_processamento, e o número da FOLHA no markdown do OCR.
Sinais:
  - a folha manda: folha N logo após a folha N-1 de outro furo é continuação
    dele (R-328 folha 5 depois de R-324 folha 4 → R-324). Não vale se a
    anterior for "folha 1 de 1" (furo completo).
  - prefixo ≠ dominante (B/E/P no lugar de R). Troca só de letra = alta.
  - número de dígitos fora do padrão.
Nunca sugere um prefixo não dominante (não troca um R-643 certo por B-643).

Revisão: confirmar/trocar a coluna correcao_sugerida; depois
usages/aplica_nfuro.py aplica o mapa e gera output/xlsx_pos_nfuro/.
"""
import csv
import json
import re
import sys
from collections import Counter
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from usages.pos_processamento import normalize_furo, prefix_of  # noqa: E402


def folha(md: str) -> tuple[int | None, int | None]:
    """`FOLHA N.º 2` → (2, None) | `FOLHA N.º 2 de 3` / `02/06` → (2, 3)."""
    m = re.search(r"F[OÓ]LHA\s*N?\.?\s*[º°o.]*\s*:?\s*(\d+)(?:\s*(?:/|de)\s*(\d+))?", md, re.I)
    if not m:
        return None, None
    return int(m.group(1)), int(m.group(2)) if m.group(2) else None


def main() -> None:
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    force = "--force" in sys.argv
    stem = args[0]
    pasta = args[1] if len(args) > 1 else stem

    pages = {x["index"] + 1: x["markdown"] for x in json.loads(
        (ROOT / "output/mistral" / pasta / f"{stem}.pages.json").read_text(encoding="utf-8"))}

    wb = openpyxl.load_workbook(ROOT / "output/xlsx" / pasta / f"{stem}.collar.xlsx", read_only=True)
    ws = wb.active
    h = [str(c).lower() if c else "" for c in next(ws.iter_rows(values_only=True))]
    raw: dict[int, str] = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        p = r[h.index("pagina")]
        if isinstance(p, int) and r[h.index("nome_do_furo")]:
            raw.setdefault(p, str(r[h.index("nome_do_furo")]).strip())
    wb.close()

    dom = Counter(x for v in raw.values() if (x := prefix_of(v))).most_common(1)[0][0]
    DOM = dom.upper()
    nome = {p: normalize_furo(v, dom).upper() for p, v in raw.items()}
    # Quantos dígitos são "normais" neste PDF. Pode ser mais de um tamanho:
    # o `881 - R1008` tem R-881..R-999 (3 dígitos) E R-1000..R-1008 (4), todos
    # legítimos. Só é suspeito o tamanho que aparece em 1 ou 2 furos.
    cnt_dig = Counter(len(m.group()) for v in nome.values()
                      if (m := re.search(r"(\d+)(?: PROLONGAMENTO)?$", v)))
    dig_ok_set = {k for k, q in cnt_dig.items() if q >= 3} or {cnt_dig.most_common(1)[0][0]}
    dig = cnt_dig.most_common(1)[0][0]

    seq = sorted(nome)
    linhas = []
    for i, p in enumerate(seq):
        n = nome[p]
        f, tot = folha(pages.get(p, ""))
        ant = nome.get(seq[i - 1]) if i else None
        pos = nome.get(seq[i + 1]) if i + 1 < len(seq) else None
        fa, tot_a = folha(pages.get(seq[i - 1], "")) if i else (None, None)
        m = re.match(r"^([A-Z]+)-(\d+)(?: PROLONGAMENTO)?$", n)
        pref_ok = bool(m) and m.group(1) == DOM
        dig_ok = bool(m) and len(m.group(2)) in dig_ok_set
        num = m.group(2) if m else re.sub(r"\D", "", n)
        ant_ok = bool(ant) and bool(re.fullmatch(rf"{DOM}-\d+( PROLONGAMENTO)?", ant))

        sug = conf = motivo = None
        if (f and f > 1 and ant and ant != n and fa == f - 1 and ant_ok
                and ant.split("-")[-1] != num and tot_a != 1):
            sug, conf, motivo = ant, "revisar", f"folha {f} continua {ant} (pág {seq[i-1]} folha {fa})"
        elif not pref_ok and m:
            sug, conf = f"{DOM}-{num}", "alta"
            viz = [x for x in (ant, pos) if x == sug]
            motivo = f"só a letra (OCR): {m.group(1)} ≠ {DOM}" + (f"; vizinho {sug}" if viz else "")
        elif not dig_ok:
            sug, conf, motivo = "?", "revisar", (f"{len(num)} dígitos (padrão {sorted(dig_ok_set)}); "
                                                 f"vizinhos {ant} / {pos}")
        if sug:
            linhas.append({"pagina": p, "furo_atual": n,
                           "folhas": (f"folha {f}" + (f"/{tot}" if tot else "")) if f else "folha ?",
                           "correcao_sugerida": sug, "confianca": conf, "motivo": motivo})

    linhas.sort(key=lambda x: (x["confianca"] != "revisar", x["pagina"]))
    out = ROOT / "output" / f"diagnostico_furo_{stem}.csv"
    if out.exists() and not force:
        out = out.with_name(f"diagnostico_furo_{stem}_novo.csv")
        print(f"AVISO: já existe um CSV revisado — gravando em {out.name} (use --force para sobrescrever)")
    with out.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["pagina", "furo_atual", "folhas",
                                           "correcao_sugerida", "confianca", "motivo"])
        w.writeheader()
        w.writerows(linhas)

    rev = [x for x in linhas if x["confianca"] == "revisar"]
    print(f"{stem}: prefixo {DOM}, {dig} dígitos | {len(nome)} páginas, {len(set(nome.values()))} nomes | "
          f"{len(linhas)} suspeitos ({len(rev)} para revisar) -> {out}")
    for x in rev:
        print(f"  REVISAR pág {x['pagina']:>3}  {x['furo_atual']:<9} {x['folhas']:<10} → "
              f"{x['correcao_sugerida']:<8} {x['motivo']}")


if __name__ == "__main__":
    main()
