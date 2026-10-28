"""Diagnóstico de inclinação de UM PDF → planilha de suspeitos para revisão humana.

    python usages/diagnostico_inclinacao.py <stem> [pasta] [--src=output/xlsx_pos_nfuro_rumo]
    python usages/diagnostico_inclinacao.py <stem> --force   # sobrescreve o CSV revisado

Saída: output/diagnostico_inclinacao_<stem>.csv
    pagina, furo, depth, inclinacao_atual, correcao_sugerida, confianca, motivo, no_documento

Mesmo fluxo do nome do furo e do rumo: aqui só entra o que as regras
automáticas do pos_processamento NÃO resolvem. O passo D já recupera a
inclinação cujo separador de grau o OCR corrompeu (`- 13900'` = -13°00'),
casando por página + profundidade. Sobra:
  - valor fora de -90..90 que o passo D não alcançou (R-953: `891.612` nas
    duas folhas — só a imagem resolve);
  - texto no lugar do número: rótulo copiado como valor (`INCLINAÇÃO
    Inclinação`, pág 167 do R_442_523) ou palavra corrompida (`B.izonal` =
    Horizontal, pág 38 do R_379_438);
  - `horizontal.` / ruído em volta da palavra, que é fiel ao documento mas
    sai do conjunto de valores do campo.

A sugestão vem do DOCUMENTO, nunca de chute: o script varre TODAS as folhas
do furo no markdown do OCR e lê a linha INCLINAÇÃO de cada uma. Se alguma
folha traz um valor legível, ele vira a sugestão (confiança alta) com a página
registrada no motivo. Se nenhuma traz, a sugestão é `?` e a coluna
no_documento mostra o que o OCR leu em cada folha, para comparar com a imagem.

Se o CSV já existe (provavelmente revisado), grava em ..._novo.csv — nunca
apaga decisões humanas sem --force.

Revisão: preencher correcao_sugerida. Depois as linhas revisadas vão para
output/correcoes_valor_<stem>.csv no formato que o aplica_nfuro.py consome:
    survey,<pagina>,<furo>,,inclinacao,<inclinacao_atual>,<valor_certo>,<motivo>
"""
import csv
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from usages.pos_processamento import inclinacao_motivo  # noqa: E402

# `FURO N.º R. 422` / `FURO N.º B- 458` / `FURO Nº R-953`: o prefixo e os
# separadores variam, o número é o que identifica a folha.
_FURO_MD = r"FURO\s*N?\.?\s*[º°o.]*\s*:?\s*[A-Za-z]?[-.\s]*{}(?!\d)"
# `INCUNAÇÃO` e `INCLINACAO` são as formas que o OCR produz para o rótulo.
_INC_MD = re.compile(r"INC[LU]?[IU]?NA[ÇCG][ÃA]O[°º.:\s]*([^\n|]{0,30})", re.I)
# O cabeçalho vem em duas formas. Inline, cada rótulo com o seu valor ao lado:
#     INCLINAÇÃO Horizontal
# E empilhada, TODOS os rótulos primeiro e os valores depois, na mesma ordem:
#     DIREÇÃO / INCLINAÇÃO / N 58° 39' / Horizontal
# Ler só o que segue o rótulo devolve o valor do VIZINHO na forma empilhada —
# na pág 103 do R_379_438 isso dava `N 58° 39'` como inclinação, e o furo é
# Horizontal. Por isso o bloco inteiro é lido de uma vez.
_ROTULOS = (("profundidade", "PROFUNDIDADE"), ("direcao", "DIRE[ÇC][ÃA]O"),
            ("inclinacao", "INC[LU]?[IU]?NA[ÇCG][ÃA]O"), ("inicio", "DATA DO IN[ÍI]CIO"),
            ("termino", "DATA DO T[ÉE]RMINO"), ("elevacao", "ELEVA[ÇC][ÃA]O"),
            ("coordenadas", "COORDENADAS"), ("horizonte", "HORIZONTE"),
            ("folha", "F[ÓO]LHA"), ("furo", "FURO"), ("localidade", "LOCALIDADE"),
            ("descrito", "DESCRITO POR"), ("data", "DATA"))
_QUALQUER = re.compile("|".join(f"(?P<{k}>^{v})" for k, v in _ROTULOS), re.I)


def campos_do_cabecalho(md: str) -> dict:
    """{rotulo: valor} do cabeçalho, nas formas inline e empilhada."""
    linhas = [ln.strip(" |") for ln in re.split(r"[\n|]", md or "") if ln.strip(" |")]
    out: dict = {}
    pendentes: list[str] = []
    for ln in linhas:
        m = _QUALQUER.match(ln)
        # `Horizontal` sai como `Horizonte` no OCR e colide com o rótulo
        # HORIZONTE. Se a inclinação é quem está esperando valor, a palavra é
        # o valor dela, não um rótulo novo.
        if (m and pendentes and pendentes[0] == "inclinacao"
                and re.match(r"horizont|vertic", ln, re.I)):
            out.setdefault(pendentes.pop(0), "horizontal" if ln[0] in "hH" else "vertical")
            continue
        if m:
            nome = m.lastgroup
            resto = ln[m.end():].strip(" :.-")
            if resto:
                out.setdefault(nome, resto)      # inline
                pendentes.clear()
            else:
                pendentes.append(nome)           # empilhado: valor vem depois
            continue
        if pendentes:
            out.setdefault(pendentes.pop(0), ln.strip(" :.-"))
    return out


_FOLHA_MD = re.compile(r"F[OÓ]LHA[^\n|]{0,18}", re.I)


# Numa folha de formulário em branco os rótulos vêm empilhados, um por linha,
# então o que segue `INCLINAÇÃO` é o rótulo SEGUINTE, não o valor. Tratar isso
# como valor poluiria a evidência com `DATA DO INÍCIO`.
_ROTULO = re.compile(r"^(data|profundidade|direcao|coordenadas|elevacao|horizonte|"
                     r"localidade|folha|furo|descritopor|inclinacao)", re.I)


# `08.01.70` é data, não inclinação. Quando o OCR perde um rótulo, a leitura
# posicional desalinha e a data cai no campo errado — a forma do valor é a
# última defesa contra isso.
_DATA = re.compile(r"^\d{1,2}\s*[./-]\s*\d{1,2}(\s*[./-]\s*\d{2,4})?$")


def valor_na_folha(linha: str) -> tuple[str | None, str]:
    """Da linha INCLINAÇÃO do markdown, o valor legível (ou None) + o texto cru."""
    cru = linha.strip()
    nu = re.sub(r"[^a-z]", "", cru.lower())
    if nu.startswith(("horizont", "vertic")):
        return ("horizontal" if nu[0] == "h" else "vertical"), cru
    if _DATA.match(cru):
        return None, cru
    if _ROTULO.match(nu):
        return None, "(em branco)"            # o rótulo seguinte, não um valor
    m = re.search(r"([+-]?\d+(?:[.,]\d+)?)", cru)
    if m:
        x = float(m.group(1).replace(",", "."))
        if -90 <= x <= 90:
            return m.group(1).replace(",", "."), cru
    return None, cru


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
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    if "inclinacao" not in h:
        print(f"{stem}: survey sem coluna inclinacao")
        return

    def folhas_do_furo(furo: str) -> list[tuple[int, str, str]]:
        """(página, rótulo da folha, linha INCLINAÇÃO) de cada folha do furo."""
        num = re.sub(r"\D", "", furo)
        if not num:
            return []
        pat = re.compile(_FURO_MD.format(num), re.I)
        out = []
        for pg in sorted(md):
            if not pat.search(md[pg]):
                continue
            campos = campos_do_cabecalho(md[pg])
            mf = _FOLHA_MD.search(md[pg])
            out.append((pg, mf.group().strip() if mf else "folha ?",
                        campos.get("inclinacao", "")))
        return out

    cache: dict[str, list] = {}

    def cabecalho(furo: str):
        """(valor legível do cabeçalho, páginas lidas) do furo, ou (None, ...)."""
        if furo not in cache:
            cache[furo] = folhas_do_furo(furo)
        achados = [(pg, fl, *valor_na_folha(ln)) for pg, fl, ln in cache[furo] if ln]
        vals = {val for _, _, val, _ in achados if val}
        return (vals.pop() if len(vals) == 1 else None), achados

    # A boca do furo (depth 0) descreve o colar: o valor dela sai do CABEÇALHO
    # da folha, não da tabela de levantamento. Quando a linha de depth 0 está
    # IDÊNTICA à primeira leitura da tabela E contradiz o cabeçalho, não é
    # coincidência — é cópia, e o que o cabeçalho dizia se perdeu.
    #
    # A igualdade sozinha não basta: um furo horizontal cuja primeira medição
    # também é horizontal tem boca 0 e leitura 0, iguais por coincidência — e
    # o 0 é justamente o que o cabeçalho diria. Sem contradição, não há erro.
    porfuro: dict[str, list] = {}
    for r in rows:
        porfuro.setdefault(str(r[h.get("bhid", 0)] or "").strip().upper(), []).append(r)

    def _dep(r):
        d = r[h.get("depth", 0)]
        return float(d) if isinstance(d, (int, float)) else None

    copiadas = {}
    for furo, rs in porfuro.items():
        boca = next((r for r in rs if _dep(r) == 0), None)
        prox = next((r for r in rs if (_dep(r) or 0) > 0), None)
        if boca is None or prox is None:
            continue
        bv = boca[h["inclinacao"]]
        if bv is None or str(bv) != str(prox[h["inclinacao"]]):
            continue
        cab, _ = cabecalho(furo)
        if cab is None:
            continue                      # sem cabeçalho legível não há contradição a apontar
        try:
            x = float(str(bv).replace(",", "."))
        except (TypeError, ValueError):
            continue                      # já é texto: outro caminho trata
        # compara por MÓDULO e com folga de 1 grau: o cabeçalho costuma vir sem
        # o sinal e sem os minutos (`38` para uma inclinação de -38°36')
        if cab in ("horizontal", "vertical"):
            bate = abs(x) < 0.01 if cab == "horizontal" else abs(abs(x) - 90) < 0.01
        else:
            try:
                bate = abs(abs(x) - abs(float(cab))) <= 1.0
            except ValueError:
                continue                  # cabeçalho ilegível: nada a comparar
        if bate:
            continue                      # a boca já diz o que o cabeçalho diz
        copiadas[id(boca)] = (prox[h.get("depth", 0)], prox[h["inclinacao"]], cab)

    linhas = []
    for r in rows:
        v = r[h["inclinacao"]]
        mot = inclinacao_motivo(v)
        copia = copiadas.get(id(r))
        if copia:
            mot = (f"boca do furo idêntica à leitura de {copia[0]} (`{copia[1]}`) "
                   f"e o cabeçalho diz `{copia[2]}` — o valor do cabeçalho se perdeu")
        elif not mot or mot == "vazio":
            continue
        furo = str(r[h.get("bhid", 0)] or "").strip().upper()
        cab, achados = cabecalho(furo)
        bons = [(pg, val) for pg, _, val, _ in achados if val]
        if copia:
            # palavra não se corrompe em outro número plausível; número sim
            sug, conf = ((copia[2], "alta") if copia[2] in ("horizontal", "vertical")
                         else ("?", "revisar"))
        elif bons:
            pg_src, val = bons[0]
            sug, conf = val, "alta"
            mot = f"{mot}; a folha da pág {pg_src} traz `{val}`"
        else:
            sug, conf = "?", "revisar"
        linhas.append({
            "pagina": r[h.get("pagina", 0)], "furo": furo, "depth": r[h.get("depth", 0)],
            "inclinacao_atual": v, "correcao_sugerida": sug, "confianca": conf,
            "motivo": mot,
            "no_documento": " / ".join(f"pág {pg} {fl}: {cru}" for pg, fl, _, cru in achados)})

    linhas.sort(key=lambda x: (x["confianca"] != "revisar", str(x["furo"]), x["depth"] or 0))
    out = ROOT / "output" / f"diagnostico_inclinacao_{stem}.csv"
    if out.exists() and not force:
        out = out.with_name(f"diagnostico_inclinacao_{stem}_novo.csv")
        print(f"AVISO: ja existe um CSV revisado — gravando em {out.name} (use --force)")
    with out.open("w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=["pagina", "furo", "depth", "inclinacao_atual",
                                           "correcao_sugerida", "confianca", "motivo",
                                           "no_documento"])
        w.writeheader()
        w.writerows(linhas)

    rev = [x for x in linhas if x["confianca"] == "revisar"]
    print(f"{stem}: {len(linhas)} linha(s) suspeita(s) ({len(rev)} para revisar) -> {out.name}")
    for x in linhas:
        print(f"  {'REVISAR' if x['confianca'] == 'revisar' else 'alta   '} pág {x['pagina']:>4} "
              f"{x['furo']:<9} depth {str(x['depth']):<7} `{x['inclinacao_atual']}` → "
              f"{x['correcao_sugerida']:<12} {x['motivo']}")


if __name__ == "__main__":
    main()
