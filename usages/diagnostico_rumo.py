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
from usages.diagnostico_inclinacao import campos_do_cabecalho  # noqa: E402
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

    # A boca do furo (depth 0) descreve o colar: o valor sai do CABEÇALHO da
    # folha, não da tabela de levantamento. Quando a linha de depth 0 está
    # IDÊNTICA à primeira leitura da tabela, é cópia — a medição feita 50 ou 60
    # pés abaixo foi parar na linha que descreve a superfície, e o que o
    # cabeçalho dizia se perdeu.
    #
    # O teste é interno à planilha: compara duas linhas e pronto. Não depende
    # de ler o cabeçalho no OCR, que é justamente a parte em que não se pode
    # confiar — na pág 388 do `826 - 880` o cabeçalho perdeu o `0°` e
    # `N 0°50'37" E` virou `N 50°37' E`, que passa em qualquer validação.
    # Por isso aqui ele só APONTA; quem decide o valor é a pessoa, olhando o
    # PDF, e a sugestão fica em branco.
    porfuro: dict[str, list] = defaultdict(list)
    for r in rows:
        porfuro[str(r[h["bhid"]] or "").strip().upper()].append(r)

    def _dep(r):
        d = r[h["depth"]]
        return float(d) if isinstance(d, (int, float)) else None

    _FURO_MD = r"FURO\s*N?\.?\s*[º°o.]*\s*:?\s*[A-Za-z]?[-.\s]*{}(?!\d)"

    def _graus(v):
        """(grau, minuto) depois de desfazer o `°` lido como zero, ou None."""
        t = str(v or "").strip()
        if not t:
            return None
        corr, _ = rumo_grau_zero(t)
        n = [int(x) for x in re.findall(r"\d+", corr or t)]
        if not n:
            return None
        g, mi = n[0], (n[1] if len(n) > 1 else 0)
        return None if g > 90 or mi > 59 else (g, mi)

    def _direcao_do_cabecalho(furo):
        """A DIREÇÃO do cabeçalho do furo, se todas as folhas disserem o mesmo."""
        num = re.sub(r"\D", "", furo)
        if not num:
            return None
        pat = re.compile(_FURO_MD.format(num), re.I)
        vals = set()
        for pg in sorted(md):
            if not pat.search(md[pg]):
                continue
            d = campos_do_cabecalho(md[pg]).get("direcao", "").strip()
            if d and _graus(d):
                vals.add(d)
        return vals.pop() if len(vals) == 1 else None

    # A igualdade sozinha não basta: um furo que quase não desvia nos primeiros
    # 50 pés tem a boca igual à primeira leitura por coincidência, e o valor
    # está certo. Só é erro quando a boca TAMBÉM contradiz o cabeçalho.
    copiadas = {}
    for furo, rs in porfuro.items():
        boca = next((r for r in rs if _dep(r) == 0), None)
        prox = next((r for r in rs if (_dep(r) or 0) > 0), None)
        if boca is None or prox is None:
            continue
        bv = str(boca[h["rumo_verdadeiro"]] or "").strip()
        if not bv or bv != str(prox[h["rumo_verdadeiro"]] or "").strip():
            continue
        cab = _direcao_do_cabecalho(furo)
        if cab is None or _graus(cab) == _graus(bv):
            continue
        copiadas[id(boca)] = (prox[h["depth"]], bv, cab)

    linhas = []
    for r in rows:
        v = r[h["rumo_verdadeiro"]]
        mot = rumo_motivo(v)
        copia = copiadas.get(id(r))
        furo = str(r[h["bhid"]] or "").strip().upper()
        pg = r[h["pagina"]]
        if copia:
            mot = (f"boca do furo idêntica à leitura de {copia[0]} e o cabeçalho diz "
                   f"`{copia[2]}` — o valor é da tabela, não do cabeçalho; "
                   f"conferir a DIREÇÃO no PDF")
        else:
            if not mot or mot == "vazio":
                continue
            # o que as regras automáticas ainda resolveriam não entra na revisão
            if rumo_grau_zero(v)[0] or rumo_letra(v, pref[furo], suf[furo])[0]:
                continue
        ctx = _DIR_MD.search(md.get(pg, "") if isinstance(pg, int) else "")
        sug = conf = ""
        if copia:
            sug, conf = "?", "revisar"
        elif "não tem maioria clara" in mot:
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
