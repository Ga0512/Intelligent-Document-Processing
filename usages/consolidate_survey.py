"""Consolida o survey por FURO (deterministico, sem LLM).

A extracao custom roda pagina a pagina, mas as duas regras do survey sao
definidas no nivel do FURO:

  cenario 1 — furo COM levantamento (tabela TRO-PARI em alguma folha):
              uma trajetoria = linha DEPTH=0 do cabecalho + as leituras reais.
  cenario 2 — furo SEM levantamento: exatamente 2 linhas (0 e profundidade final).

Como cada folha e extraida isolada, um furo de 10 folhas sai com 9 pares
sinteticos "sem survey" + o levantamento real da folha que tem a tabela.
Este passo agrupa por furo, decide o cenario olhando o furo inteiro e
descarta os pares sinteticos quando existe medicao de verdade.

Tambem canoniza o BHID: `R a 703` e `2 - 711` sao ruido de OCR sobre
`R-703` e `R-711`. O `Prolongamento` NAO e fundido — e outra sondagem,
com origem e profundidade proprias.

Uso:
    uv run python usages/consolidate_survey.py                 # todos
    uv run python usages/consolidate_survey.py "700 - 727"     # um PDF
"""

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from usages.pos_processamento import normalize_furo, prefix_of

_PROJECT = Path(__file__).resolve().parent.parent
MISTRAL = _PROJECT / "output" / "mistral"
XLSX = _PROJECT / "output" / "xlsx"

COLS = ["bhid", "depth", "inclinacao", "rumo_verdadeiro", "test_type_code"]
SINTETICO = {"", "NI", "NONE"}        # test_type_code que indica "nao medido"


def sintetico(v) -> bool:
    """`NI`, `ni`, vazio → nao medido. Sem distinguir caixa: o normalizar_xlsx
    passa tudo para minusculo, e `ni` nao pode virar levantamento real."""
    return str(v or "").strip().upper() in SINTETICO


def page_num(key: str) -> int:
    m = re.search(r"\d+", key)
    return int(m.group()) if m else 0


def canonical(bhid: str, dom: str) -> str:
    """`R a 703` → R-703 | `2 - 711` → R-711 | prolongamento preservado."""
    v = str(bhid or "").strip()
    if not v:
        return ""
    prol = bool(re.search(r"prolongam", v, re.I))
    v = re.sub(r"prolongam\w*", "", v, flags=re.I).strip(" -.")
    out = normalize_furo(v, dom)
    return f"{out} PROLONGAMENTO" if prol else out


def collar_names(stem: str) -> dict[int, str]:
    """nome_do_furo do collar por pagina — segunda opiniao sobre o BHID."""
    f = MISTRAL / stem / f"{stem}.collar.json"
    if not f.exists():
        return {}
    out = {}
    for k, v in json.loads(f.read_text(encoding="utf-8")).items():
        recs = (v or {}).get("Collar") or []
        if recs and recs[0].get("nome_do_furo"):
            out[page_num(k)] = str(recs[0]["nome_do_furo"])
    return out


def collar_depths(stem: str) -> dict[str, float]:
    """Profundidade declarada no collar, por furo canonico (fallback)."""
    f = MISTRAL / stem / f"{stem}.collar.json"
    if not f.exists():
        return {}
    raw = json.loads(f.read_text(encoding="utf-8"))
    dom = _dominant_prefix(
        [r.get("nome_do_furo", "") for v in raw.values()
         for r in ((v or {}).get("Collar") or [])])
    out: dict[str, float] = {}
    for v in raw.values():
        for r in ((v or {}).get("Collar") or []):
            p = r.get("Profundidade")
            n = canonical(r.get("nome_do_furo", ""), dom)
            if n and isinstance(p, (int, float)) and p > 0:
                out.setdefault(n, float(p))
    return out


def _dominant_prefix(names) -> str:
    c = Counter(p for n in names if (p := prefix_of(str(n or ""))))
    return c.most_common(1)[0][0] if c else "r"


def load_rows(stem: str) -> list[dict]:
    """Achata o .survey.json em linhas, cada uma com a pagina de origem."""
    f = MISTRAL / stem / f"{stem}.survey.json"
    if not f.exists():
        return []
    raw = json.loads(f.read_text(encoding="utf-8"))
    nomes = collar_names(stem)
    dom = _dominant_prefix(
        [r.get("bhid") for v in raw.values() for r in ((v or {}).get("Survey") or [])]
        + list(nomes.values()))

    rows = []
    for k, v in raw.items():
        pg = page_num(k)
        for r in ((v or {}).get("Survey") or []):
            bh = canonical(r.get("bhid", ""), dom)
            # o collar da mesma pagina desempata quando o numero bate
            cn = canonical(nomes.get(pg, ""), dom)
            if cn and bh:
                nb = re.search(r"\d+", bh)
                nc = re.search(r"\d+", cn)
                if nb and nc and nb.group() == nc.group():
                    bh = cn
            if not bh:
                bh = cn
            if not bh:
                continue
            rows.append({"pagina": pg, "bhid": bh,
                         "depth": r.get("depth"),
                         "inclinacao": r.get("inclinacao"),
                         "rumo_verdadeiro": r.get("rumo_verdadeiro"),
                         "test_type_code": r.get("test_type_code")})
    return rows


def consolidate_furo(furo: str, rows: list[dict],
                     prof_collar: float | None) -> tuple[list[dict], str]:
    """Uma trajetoria por furo. Devolve (linhas, cenario)."""
    medidas = [r for r in rows if not sintetico(r["test_type_code"])]

    if medidas:
        # cenario 1: so as folhas que trazem a tabela; o resto e sintetico
        pgs = {r["pagina"] for r in medidas}
        keep = [r for r in rows if r["pagina"] in pgs]
        # uma leitura por profundidade (folhas repetidas duplicam a tabela)
        vistos: dict = {}
        for r in sorted(keep, key=lambda x: (x["pagina"], x["depth"] if
                                             isinstance(x["depth"], (int, float)) else 0)):
            d = r["depth"]
            if d not in vistos or sintetico(vistos[d]["test_type_code"]):
                vistos[d] = r
        out = sorted(vistos.values(),
                     key=lambda x: x["depth"] if isinstance(x["depth"], (int, float)) else 0)
        # a linha DEPTH=0 herda o instrumento, nao NI
        instr = Counter(r["test_type_code"] for r in medidas).most_common(1)[0][0]
        for r in out:
            if r["depth"] == 0 and sintetico(r["test_type_code"]):
                r["test_type_code"] = instr
        # a tabela costuma comecar na primeira medicao (50, 100...), sem o zero.
        # nesse caso o zero vem do cabecalho, que so sobrevive nas folhas
        # sinteticas descartadas acima.
        if not any(r["depth"] == 0 for r in out):
            z = next((r for r in rows if r["depth"] == 0), None)
            if z:
                out.insert(0, {**z, "test_type_code": instr})
        return out, "1-com-survey"

    # cenario 2: exatamente 2 linhas
    zero = next((r for r in rows if r["depth"] == 0), None) or rows[0]
    profs = [r["depth"] for r in rows
             if isinstance(r["depth"], (int, float)) and r["depth"] > 0]
    final = max(profs) if profs else prof_collar
    base = {"bhid": furo, "inclinacao": zero["inclinacao"],
            "rumo_verdadeiro": zero["rumo_verdadeiro"], "test_type_code": "NI"}
    out = [{**base, "pagina": zero["pagina"], "depth": 0.0}]
    if final is not None:
        pg = next((r["pagina"] for r in rows if r["depth"] == final), zero["pagina"])
        out.append({**base, "pagina": pg, "depth": float(final)})
    return out, "2-sem-survey"


def process(stem: str) -> None:
    rows = load_rows(stem)
    if not rows:
        print(f"{stem}: sem survey — pulando")
        return

    prof = collar_depths(stem)
    por_furo: dict[str, list[dict]] = defaultdict(list)
    for r in rows:
        por_furo[r["bhid"]].append(r)

    final_rows: list[dict] = []
    cen = Counter()
    sem_final = []
    for furo in sorted(por_furo):
        out, c = consolidate_furo(furo, por_furo[furo], prof.get(furo))
        cen[c] += 1
        if c == "2-sem-survey" and len(out) < 2:
            sem_final.append(furo)
        final_rows.extend(out)

    js = MISTRAL / stem / f"{stem}.survey.consolidado.json"
    js.write_text(json.dumps(final_rows, indent=2, ensure_ascii=False), encoding="utf-8")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consolidado"
    ws.append(["arquivo", "pagina"] + COLS)
    for r in final_rows:
        ws.append([stem, r["pagina"]] + [r.get(c) for c in COLS])
    out_x = XLSX / stem / f"{stem}.survey.xlsx"
    out_x.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_x)

    zeros = sum(1 for r in final_rows if r["depth"] == 0)
    print(f"{stem}: {len(rows)} linhas → {len(final_rows)} | "
          f"{len(por_furo)} furos ({dict(cen)}) | DEPTH=0: {zeros}")
    if sem_final:
        print(f"   sem profundidade final ({len(sem_final)}): {sem_final[:6]}")
    print(f"   {js.name} + {out_x}")


def main() -> None:
    stems = sys.argv[1:] or [d.name for d in sorted(MISTRAL.iterdir()) if d.is_dir()]
    for s in stems:
        process(s)


if __name__ == "__main__":
    main()
