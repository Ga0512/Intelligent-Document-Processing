"""Validador de trajetória de UM PDF → suspeitos para revisão humana + desenho.

    python usages/valida_trajetoria.py <stem> [--src=output/xlsx_pos_nfuro_rumo]
                                       [--dogleg=30] [--tendencia=15] [--force]

Saídas:
    output/trajetoria_<stem>.csv         um achado por linha, com coluna `correcao`
    output/trajetoria_<stem>_furos.csv   um furo por linha (TODOS, inclusive os ok)
    output/trajetoria_<stem>.html        planta, seção e 3D navegável, sem bibliotecas

Ideia: o rumo e a inclinação só podem ser julgados de verdade quando viram
GEOMETRIA. Uma linha isolada passa em qualquer validação de formato; o furo
inteiro, desenhado, mostra a curva impossível.

O caso que resume o problema é o R-878 (pág 108): a série de rumos desce lisa
de `n 5°04' e` até `n 09°00' w`, e no meio aparece `n 30°00' w`. Esse valor é
válido em tudo — tem as duas letras, grau < 90, minuto < 59 — e passa em
qualquer checagem de formato. Só a tendência do próprio furo mostra que o
papel diz `03°00'` e o OCR trocou o zero de lugar.

CICLO DE REVISÃO (aponta → você corrige → valida de novo)

    1. rode o script          → trajetoria_<stem>.csv, com `correcao` vazia
    2. preencha `correcao`    nas linhas que você conferiu na imagem do PDF
    3. rode outra vez         → ele lê as SUAS correções, refaz a geometria e
                                grava trajetoria_<stem>_novo.csv dizendo o que
                                fechou e o que continua torto

O arquivo revisado nunca é sobrescrito: existindo `trajetoria_<stem>.csv`, a
saída vai para `_novo.csv` (só `--force` regrava o original). Quando as
correções estiverem boas, elas vão para `output/correcoes_valor_<stem>.csv`,
que o `aplica_nfuro.py` já consome.

Este script NÃO altera nenhuma planilha. Ele aponta; quem decide é a pessoa,
olhando a imagem do PDF — mesmo fluxo do diagnostico_nfuro.py.

Duas severidades, que são coisas diferentes:
  INVALIDO  impossível por definição (grau > 90, minuto >= 60, falta a letra).
            Não precisa de olho humano para saber que está errado.
  SUSPEITO  geometricamente estranho (dogleg absurdo, foge da tendência,
            inversão de mergulho). Pode ser erro de extração OU o furo real.

Sobre o grid: a planta usa x = coordenada_w, y = coordenada_s como vêm do
documento. Se o eixo W cresce para oeste, a planta sai espelhada — mas TODOS
os furos usam a mesma convenção, então a geometria relativa não muda.
"""
import csv
import json
import math
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from usages.pos_processamento import (  # noqa: E402
    inclinacao_motivo,
    rumo_grau_zero,
    rumo_motivo,
)

PE_EM_METRO = 0.3048


def _str(v) -> str:
    """Texto do valor da célula. NUNCA `str(v or "")`.

    `0 or ""` é `""` em Python, e `0` é exatamente o valor de uma inclinação
    HORIZONTAL — 781 linhas deste corpus. Com o `or`, toda boca de furo
    horizontal seria lida como célula vazia. Este projeto já foi mordido por
    isso três vezes (as 4 linhas de depth 0 do passo do Arthur, a contagem
    das 841 inclinações "vazias" e aqui).
    """
    return "" if v is None else str(v)


# ──────────────────────────────────────────────────────────────────────
# 1. Traduzir cada campo para número
# ──────────────────────────────────────────────────────────────────────

_RUMO_PALAVRA = {
    "norte": 0.0, "n": 0.0,
    "leste": 90.0, "este": 90.0, "e": 90.0,
    "sul": 180.0, "s": 180.0,
    "oeste": 270.0, "w": 270.0, "o": 270.0,
}


def azimute(v) -> float | None:
    """Rumo por quadrante → azimute 0..360 (0=N, 90=E, 180=S, 270=W).

    O documento escreve o ângulo a partir do N ou do S, girando para E ou W,
    e nunca passa de 90°. A LETRA é o que decide o quadrante: `N 43° E` e
    `N 43° W` são o mesmo número apontando para lados opostos da mina.

        N x E → x          S x E → 180 - x
        S x W → 180 + x    N x W → 360 - x

    Minuto e segundo são frações de 60, não decimais: 43°30' é 43,50 — não
    43,30. Ler errado aqui desloca o furo meio grau.
    """
    s = _str(v).strip()
    if not s:
        return None
    # O documento escreve a direção POR EXTENSO quando o furo vai direto num
    # eixo: a tabela do Tro-Pari traz `Sul` / `Norte` na coluna de direção
    # (pág. 350 e 234 do `826 - 880`). É legítimo, não é ruído de OCR — a
    # mesma coisa que `Horizontal` na inclinação.
    # SÓ quando não há número nenhum: `55°58'w` reduzido a letras daria `w`
    # e seria lido como oeste puro (270°), perdendo os 55°58' — mas ali o que
    # falta é a letra INICIAL, e o valor não é conversível (ver _sem_azimute).
    if not re.search(r"\d", s):
        pal = _RUMO_PALAVRA.get(re.sub(r"[^a-z]", "", s.lower()))
        if pal is not None:
            return pal
    corr, _ = rumo_grau_zero(s)          # desfaz o `°` lido como dígito
    t = corr or s
    up = re.sub(r"[°ºª′″'\"]", " ", t.upper())
    letras = [c for c in up if c.isalpha()]
    ini = next((c for c in letras if c in "NS"), None)
    fim = next((c for c in reversed(letras) if c in "EW"), None)
    nums = [int(x) for x in re.findall(r"\d+", t)]
    if ini is None or fim is None or not nums:
        return None
    g = nums[0]
    mi = nums[1] if len(nums) > 1 else 0
    se = nums[2] if len(nums) > 2 else 0
    if g > 90 or mi > 59 or se > 59:
        return None
    ang = g + mi / 60 + se / 3600
    if ini == "N":
        return ang % 360 if fim == "E" else (360 - ang) % 360
    return (180 - ang) % 360 if fim == "E" else (180 + ang) % 360


def _sem_azimute(v) -> str | None:
    """Por que este rumo não vira azimute, mesmo passando no rumo_motivo.

    `rumo_motivo` valida grau/minuto/segundo e as letras que ESTÃO ali, mas
    não exige as duas. `55°58'w` (pág 355 do `826 - 880`) tem letra cardeal,
    grau e minuto legais e passa — só que sem o N/S inicial não há quadrante,
    e o valor não diz para que lado o furo aponta. Era descartado em silêncio.
    """
    s = _str(v).strip()
    if not s or azimute(s) is not None:
        return None
    up = re.sub(r"[°ºª′″'\"]", " ", s.upper())
    letras = [c for c in up if c.isalpha()]
    tem_ns = any(c in "NS" for c in letras)
    tem_ew = any(c in "EW" for c in letras)
    if not re.search(r"\d", s):
        return "sem número e sem eixo reconhecível"
    if not tem_ns and not tem_ew:
        return "falta a letra inicial (N/S) e a final (E/W)"
    if not tem_ns:
        return "falta a letra inicial N/S — sem ela não há quadrante"
    if not tem_ew:
        return "falta a letra final E/W — sem ela não há quadrante"
    return "fora da faixa (grau > 90 ou minuto/segundo > 59)"


def inclinacao_num(v) -> float | None:
    """Inclinação → graus a partir da horizontal (negativo = descendo).

    `Horizontal` é 0 e `Vertical` é -90: o documento escreve por extenso o
    que nas outras linhas escreve em número. É a mesma informação — e o campo
    do survey.md é `list[float]`, o que faz o modelo devolver null em vez da
    palavra (902 nulls na extração crua contra 2010 `horizontal` no collar,
    onde o mesmo campo é declarado `string`).
    """
    s = _str(v).strip()
    if not s:
        return None
    nu = re.sub(r"[^a-z]", "", s.lower())
    if nu == "horizontal":
        return 0.0
    if nu == "vertical":
        return -90.0
    try:
        x = float(s.replace(",", "."))
    except ValueError:
        return None
    return x if -90 <= x <= 90 else None


def reconstroi_dms(v) -> float | None:
    """`891.612` → 89.27: os símbolos de grau/minuto/segundo sumiram.

    Só reconstrói quando a leitura é ÚNICA: 6 dígitos partem em 2+2+2 e
    4 dígitos em 2+2, com grau <= 90 e minuto/segundo < 60. Qualquer outro
    tamanho é ambíguo e fica sem sugestão.
    """
    d = re.sub(r"\D", "", _str(v))
    if len(d) == 6:
        g, mi, se = int(d[:2]), int(d[2:4]), int(d[4:])
    elif len(d) == 4:
        g, mi, se = int(d[:2]), int(d[2:]), 0
    else:
        return None
    if g > 90 or mi > 59 or se > 59:
        return None
    return round(g + mi / 60 + se / 3600, 4)


# ──────────────────────────────────────────────────────────────────────
# 2. Caminho 3D — mínima curvatura (o método do Leapfrog)
# ──────────────────────────────────────────────────────────────────────

def _versor(dip: float, az: float) -> tuple[float, float, float]:
    """(norte, leste, cima) do eixo do furo. dip a partir da horizontal."""
    d, a = math.radians(dip), math.radians(az)
    return math.cos(d) * math.cos(a), math.cos(d) * math.sin(a), math.sin(d)


def trajetoria(estacoes: list[tuple[float, float, float]]) -> list[dict]:
    """[(prof, dip, az)] → pontos acumulados + dogleg de cada trecho.

    Entre duas medições o furo é um ARCO de círculo, não dois segmentos
    retos: é isso que a mínima curvatura faz. O fator de razão
    RF = (2/β)·tan(β/2) corrige o comprimento da corda para o do arco.
    """
    pts: list[dict] = []
    n = e = u = 0.0
    for i, (prof, dip, az) in enumerate(estacoes):
        if i == 0:
            pts.append({"prof": prof, "n": 0.0, "e": 0.0, "u": 0.0,
                        "dip": dip, "az": az, "dogleg": 0.0, "beta": 0.0})
            continue
        p0, d0, a0 = estacoes[i - 1]
        dmd = prof - p0
        v0, v1 = _versor(d0, a0), _versor(dip, az)
        cos_b = max(-1.0, min(1.0, sum(x * y for x, y in zip(v0, v1))))
        beta = math.acos(cos_b)
        rf = 1.0 if beta < 1e-9 else (2 / beta) * math.tan(beta / 2)
        k = dmd / 2 * rf
        n += k * (v0[0] + v1[0])
        e += k * (v0[1] + v1[1])
        u += k * (v0[2] + v1[2])
        pts.append({"prof": prof, "n": n, "e": e, "u": u, "dip": dip, "az": az,
                    "dogleg": (math.degrees(beta) * 30 / dmd) if dmd > 0 else 0.0,
                    "beta": math.degrees(beta)})
    return pts


def _dif_ang(a: float, b: float) -> float:
    """Menor diferença angular entre dois azimutes, 0..180."""
    return abs((a - b + 180) % 360 - 180)


def _media_circular(azs: list[float]) -> float | None:
    """Média de azimutes pelo vetor — 350° e 10° dão 0°, não 180°."""
    if not azs:
        return None
    x = sum(math.cos(math.radians(a)) for a in azs)
    y = sum(math.sin(math.radians(a)) for a in azs)
    if abs(x) < 1e-12 and abs(y) < 1e-12:
        return None
    return math.degrees(math.atan2(y, x)) % 360


# ──────────────────────────────────────────────────────────────────────
# 2b. Fora da tendência do furo — o teste que pega o R-878
#
# O furo é uma curva suave: a broca desvia aos poucos, leitura a leitura.
# Então o valor esperado numa estação é a interpolação entre a de cima e a
# de baixo. Quem sai muito disso está errado, MESMO sendo um valor válido.
#
# O limite é relativo ao próprio furo (3x o resíduo mediano), não absoluto:
# um furo que curva de verdade tem resíduo alto em todas as estações e não
# deve acusar nada; um furo liso com um salto acusa só o salto.
# ──────────────────────────────────────────────────────────────────────

def _interp_circular(a0: float, a2: float, t: float) -> float:
    """Azimute entre a0 e a2 na fração t, pelo caminho curto."""
    x = (1 - t) * math.cos(math.radians(a0)) + t * math.cos(math.radians(a2))
    y = (1 - t) * math.sin(math.radians(a0)) + t * math.sin(math.radians(a2))
    return math.degrees(math.atan2(y, x)) % 360


def residuos(est: list[tuple[float, float, float]], campo: int) -> list[float | None]:
    """Quanto cada estação se afasta da interpolação dos seus dois vizinhos.

    campo: 1 = inclinação (linear), 2 = azimute (circular).
    As pontas não têm dois vizinhos e ficam None.
    """
    out: list[float | None] = [None] * len(est)
    for i in range(1, len(est) - 1):
        (d0, *v0), (d1, *v1), (d2, *v2) = est[i - 1], est[i], est[i + 1]
        if d2 == d0:
            continue
        t = (d1 - d0) / (d2 - d0)
        j = campo - 1
        if campo == 2:
            esp = _interp_circular(v0[j], v2[j], t)
            out[i] = _dif_ang(v1[j], esp)
        else:
            esp = v0[j] + t * (v2[j] - v0[j])
            out[i] = abs(v1[j] - esp)
    return out


def esperado(est: list[tuple[float, float, float]], i: int, campo: int) -> float | None:
    """O valor que a tendência do furo prevê para a estação i."""
    if i <= 0 or i >= len(est) - 1:
        return None
    (d0, *v0), (d1, *_), (d2, *v2) = est[i - 1], est[i], est[i + 1]
    if d2 == d0:
        return None
    t = (d1 - d0) / (d2 - d0)
    j = campo - 1
    return (_interp_circular(v0[j], v2[j], t) if campo == 2
            else v0[j] + t * (v2[j] - v0[j]))


def limite_residuo(res: list[float | None], piso: float) -> tuple[float, float]:
    """(limite, mediana). O limite é 3x o resíduo mediano, nunca abaixo do piso.

    Um furo que curva muito tem resíduo alto em TODA estação — ali o teste
    tem de calar. Um furo liso com um salto tem mediana baixa e o salto
    estoura o limite com folga.
    """
    v = sorted(x for x in res if x is not None)
    if not v:
        return piso, 0.0
    mediana = v[len(v) // 2] if len(v) % 2 else (v[len(v) // 2 - 1] + v[len(v) // 2]) / 2
    return max(piso, 3 * mediana), mediana


def _pior_de_cada_sequencia(res: list[float | None], lim: float) -> list[int]:
    """Índices a acusar: o pior de cada corrida de estações acima do limite.

    Uma estação errada entra na interpolação das DUAS vizinhas, então ela
    infla o resíduo delas também. O R-791 acusava 4 estações seguidas por
    causa de um único valor ruim na do meio — e o palpite gerado para as
    vizinhas saía errado, porque a referência estava contaminada. Numa
    corrida de índices acima do limite, só o maior resíduo é o culpado.
    """
    out: list[int] = []
    corrida: list[int] = []
    for i, d in enumerate(res + [None]):
        if d is not None and d > lim:
            corrida.append(i)
            continue
        if corrida:
            out.append(max(corrida, key=lambda j: res[j] or 0.0))
            corrida = []
    return out


# ──────────────────────────────────────────────────────────────────────
# 2c. Palpite: qual erro de OCR explicaria o valor fora da tendência
# ──────────────────────────────────────────────────────────────────────

_PARTES = re.compile(
    r"^\s*(?P<ini>[A-Za-z])?\s*(?P<g>\d{1,3})\s*[°ºª]?\s*"
    r"(?:(?P<m>\d{1,2})\s*['′]?\s*)?(?:(?P<s>\d{1,2})\s*[\"″]?\s*)?"
    r"(?P<fim>[A-Za-z])?\s*$")

_TROCA = {"E": "W", "W": "E", "N": "S", "S": "N"}


def candidatos_rumo(txt: str) -> list[tuple[str, float, str]]:
    """Rumos alternativos a partir dos erros de OCR que a gente já viu.

    Devolve [(texto, azimute, o que mudou)]. Três hipóteses, todas colhidas
    neste corpus:
      · dígitos do grau trocados de ordem — `30°00'` onde o papel diz `03°00'`
        (R-878, pág 108), o erro mais comum e o mais invisível;
      · letra final E↔W — o `V` lido como `W`;
      · letra inicial N↔S.
    """
    m = _PARTES.match(_str(txt).strip())
    if not m:
        return []
    g, mi, se = m.group("g"), m.group("m") or "", m.group("s") or ""
    ini, fim = (m.group("ini") or "").upper(), (m.group("fim") or "").upper()
    out: list[tuple[str, float, str]] = []

    def monta(gi, ii, ff, oque):
        t = f"{ii.lower()} {gi}°{mi}'" + (f'{se}"' if se else "") + f" {ff.lower()}"
        a = azimute(t)
        if a is not None:
            out.append((t, a, oque))

    if len(g) == 2 and g[0] != g[1] and ini and fim:
        monta(g[::-1], ini, fim, f"dígitos do grau trocados ({g} → {g[::-1]})")
    if ini and fim in _TROCA:
        monta(g, ini, _TROCA[fim], f"letra final {fim} → {_TROCA[fim]}")
    if ini in _TROCA and fim:
        monta(g, _TROCA[ini], fim, f"letra inicial {ini} → {_TROCA[ini]}")
    return out


# ──────────────────────────────────────────────────────────────────────
# leitura das planilhas
# ──────────────────────────────────────────────────────────────────────

def _ler(path: Path) -> tuple[dict, list]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    hdr = next(it)
    h = {str(c).strip().lower(): i for i, c in enumerate(hdr) if c}
    rows = [r for r in it if any(x not in (None, "") for x in r)]
    wb.close()
    return h, rows


def _get(r, h, col):
    i = h.get(col)
    return r[i] if i is not None and i < len(r) else None


def _chave(v) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", str(v or "")).upper()


def _f(v) -> float | None:
    s = str(v if v is not None else "").strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _chave_linha(furo, pagina, depth, campo) -> tuple:
    """Identidade de uma célula do survey, para casar correção com linha."""
    d = _f(depth)
    return (_chave(furo), _str(pagina).strip(), None if d is None else round(d, 4),
            _str(campo).strip().lower())


def _le_correcoes(path: Path) -> dict[tuple, str]:
    """As correções que a pessoa digitou na coluna `correcao` do CSV."""
    if not path.exists():
        return {}
    with path.open(encoding="utf-8-sig", newline="") as fh:
        linhas = list(csv.DictReader(fh))
    out: dict[tuple, str] = {}
    for a in linhas:
        v = _str(a.get("correcao")).strip()
        if not v:
            continue
        out[_chave_linha(a.get("furo"), a.get("pagina"), a.get("depth"),
                         a.get("campo"))] = v
    return out


def main() -> None:
    # O console do Windows é cp1252 e os achados têm `°`, `≈`, `·`. Não dá
    # para contar com PYTHONUTF8=1: `python -I` implica `-E` e ignora as
    # variáveis de ambiente, então o próprio script resolve a saída.
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
    except (AttributeError, OSError):
        pass

    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        print(__doc__)
        sys.exit(1)
    opt = {a.split("=")[0]: a.split("=", 1)[1]
           for a in sys.argv if a.startswith("--") and "=" in a}
    src = opt.get("--src", "output/xlsx_pos_nfuro_rumo")
    # 30°/30m: o dogleg máximo mediano deste corpus é 11 e o p90 é 30, então
    # limite abaixo disso marca a metade dos furos e não aponta nada. 30 deixa
    # a cauda: os furos que viram mais num trecho do que uma broca consegue.
    lim_dogleg = float(opt.get("--dogleg", 30))
    # piso do resíduo: o R-878 sai 29° da tendência e a mediana do furo é 1°,
    # então qualquer piso entre 5 e 25 o pega. 15 evita acusar a curvatura
    # normal da broca nos furos de estação espaçada.
    piso_tend = float(opt.get("--tendencia", 15))
    force = "--force" in sys.argv
    stem = args[0]

    out_ach = ROOT / "output" / f"trajetoria_{stem}.csv"
    revisado = out_ach.exists() and not force
    correcoes = _le_correcoes(out_ach) if revisado else {}
    if correcoes:
        print(f"lendo {len(correcoes)} correção(ões) suas de {out_ach.name}")

    base = ROOT / src / stem
    hs, survey = _ler(base / f"{stem}.survey.xlsx")
    hc, coord = _ler(base / f"{stem}.coordinate.xlsx")
    try:
        hk, collar = _ler(base / f"{stem}.collar.xlsx")
    except FileNotFoundError:
        hk, collar = {}, []

    # boca de cada furo: coordenada + elevação
    # A PRIMEIRA linha do furo pode estar incompleta: o R-823 tem 5 linhas de
    # coordenada e na primeira (pág 344) o `coordenada_w` está vazio. Pegar a
    # primeira deixava o furo sem posição e fora do desenho. Vale a primeira
    # linha COMPLETA; as elevações de todas as folhas ficam guardadas porque a
    # divergência entre elas é, ela mesma, um achado.
    boca: dict[str, dict] = {}
    elevs: dict[str, list[tuple[float, object]]] = defaultdict(list)
    for r in coord:
        f = _chave(_get(r, hc, "nome_do_furo"))
        if not f:
            continue
        s, w = _f(_get(r, hc, "coordenada_s")), _f(_get(r, hc, "coordenada_w"))
        z, pag = _f(_get(r, hc, "elevacao")), _get(r, hc, "pagina")
        if z is not None and z != 9999:
            elevs[f].append((z, pag))
        atual = boca.get(f)
        completa = s is not None and w is not None
        if atual is None or (completa and not atual["completa"]):
            boca[f] = {"s": s, "w": w, "z": z, "pagina": pag, "completa": completa}
    # inclinação do cabeçalho (collar) — só como contexto no CSV de resumo
    # Um furo pode ter MAIS DE UMA linha de collar: o passo 3b só junta folhas
    # cujos campos concordam, e o R-824 tem `368.808 pés` na pág 341 contra
    # `1208 pés` na pág 342-343 — o primeiro é o valor em metros rotulado como
    # pés. Pegar só a primeira linha daria um falso positivo, então guarda-se
    # a lista toda.
    cab: dict[str, dict] = {}
    for r in collar:
        f = _chave(_get(r, hk, "nome_do_furo"))
        if not f:
            continue
        d = cab.setdefault(f, {"inclinacao": _get(r, hk, "inclinacao"),
                               "direcao": _get(r, hk, "direcao"), "profs": []})
        p = _f(_get(r, hk, "profundidade"))
        if p:
            u = _str(_get(r, hk, "unidade_profundidade")).lower()
            d["profs"].append((p * PE_EM_METRO if u.startswith("p") else p, p, u,
                               _get(r, hk, "pagina")))

    porfuro: dict[str, list] = defaultdict(list)
    for r in survey:
        porfuro[_chave(_get(r, hs, "bhid"))].append(r)
    porfuro.pop("", None)

    achados: list[dict] = []
    resumo: list[dict] = []
    desenho: list[dict] = []
    aplicadas: dict[tuple, tuple[str, str]] = {}   # correções que casaram

    def achar(furo, pagina, depth, campo, valor, regra, erro,
              sug="", conf="", sev="SUSPEITO"):
        achados.append({"furo": furo, "pagina": pagina, "depth": depth,
                        "campo": campo, "valor_na_planilha": valor, "regra": regra,
                        "o_que_esta_errado": erro, "sugestao": sug,
                        "confianca": conf, "severidade": sev})

    for furo in sorted(porfuro):
        rs = porfuro[furo]
        pgs = sorted({str(_get(r, hs, "pagina") or "") for r in rs})
        tipos = {str(_get(r, hs, "test_type_code") or "").strip().lower() for r in rs}
        n_ach0 = len(achados)

        # ── etapa 2: o que é impossível por definição, linha por linha
        estacoes: list[tuple[float, float, float]] = []
        metas: list[dict] = []
        vistas: set[float] = set()
        for r in rs:
            pag = _get(r, hs, "pagina")
            dep = _f(_get(r, hs, "depth"))
            uni = str(_get(r, hs, "unidade_depth") or "").strip().lower()
            vr = _get(r, hs, "rumo_verdadeiro")
            vi = _get(r, hs, "inclinacao")

            # as correções da pessoa entram AQUI, só em memória: a planilha
            # não é tocada. O que se valida a seguir é o valor dela.
            for campo in ("rumo_verdadeiro", "inclinacao"):
                k = _chave_linha(furo, pag, dep, campo)
                if k not in correcoes:
                    continue
                if campo == "rumo_verdadeiro":
                    aplicadas[k] = (_str(vr), correcoes[k])
                    vr = correcoes[k]
                else:
                    aplicadas[k] = (_str(vi), correcoes[k])
                    vi = correcoes[k]

            # `_str` antes de chamar: inclinacao_motivo/rumo_motivo usam
            # `str(v or "")` internamente e devolveriam "vazio" para o número 0
            mi = inclinacao_motivo(_str(vi))
            if mi == "vazio":
                achar(furo, pag, dep, "inclinacao", vi, "inclinação ausente",
                      "célula vazia — sem inclinação não há caminho nesta estação",
                      "", "", "INVALIDO")
            elif mi and inclinacao_num(vi) is None:
                # `inclinacao_motivo` e `inclinacao_num` discordavam: o
                # `horizontal.` do R-456 (ponto final datilografado) e lido
                # como 0 pela geometria, mas reprovado pelo motivo, e o furo
                # saia INVALIDO com a inclinacao em uso. Quem decide e quem
                # usa o valor: se a geometria le, nao ha achado.
                sug = reconstroi_dms(vi) if "fora de" in mi else None
                achar(furo, pag, dep, "inclinacao", vi,
                      "inclinação fora de -90..90" if "fora de" in mi
                      else "inclinação ilegível",
                      (f"grau/minuto/segundo colados: os dígitos reconstroem "
                       f"{sug:.4f}° ({mi}); o SINAL precisa da imagem" if sug else mi),
                      f"-{sug:.4f}" if sug else "",
                      "media" if sug else "", "INVALIDO")

            mr = rumo_motivo(_str(vr))
            az_ok = azimute(vr)
            if mr == "vazio":
                achar(furo, pag, dep, "rumo_verdadeiro", vr, "rumo ausente",
                      "célula vazia — sem direção não há caminho nesta estação",
                      "", "", "INVALIDO")
            elif mr and az_ok is None:
                achar(furo, pag, dep, "rumo_verdadeiro", vr, "rumo impossível",
                      mr, "", "", "INVALIDO")
            elif mr:
                # NÃO é erro, e por isso não marca o furo.
                #
                # O documento escreve a direção por extenso quando o furo vai
                # direto num eixo: a tabela do Tro-Pari traz `Sul` e `Norte` na
                # coluna de direção (págs 350 e 234). O `survey.md` define
                # rumo_verdadeiro como "texto bruto do documento", então `sul`
                # é a transcrição correta — mudar para `s 00°00' e` seria
                # reescrever o papel. Fica registrado como NOTA: aparece na
                # lista, com o azimute equivalente para quem for carregar os
                # dados, mas não entra na conta de suspeitos.
                achar(furo, pag, dep, "rumo_verdadeiro", vr,
                      "rumo escrito por extenso",
                      f"o documento escreve o eixo em palavra; "
                      f"equivale ao azimute {az_ok:.0f}° — transcrição fiel, "
                      f"converter só na carga",
                      f"{az_ok:.0f}° (azimute)", "alta", "NOTA")
            elif (pq := _sem_azimute(vr)):
                achar(furo, pag, dep, "rumo_verdadeiro", vr,
                      "rumo não converte em azimute", pq, "", "", "INVALIDO")

            if dep is None:
                achar(furo, pag, dep, "depth", _get(r, hs, "depth"),
                      "profundidade ilegível", "não é número", "", "", "INVALIDO")
                continue
            prof_m = dep * PE_EM_METRO if uni.startswith("p") else dep
            dip, az = inclinacao_num(vi), azimute(vr)
            if dip is None or az is None:
                continue
            if prof_m in vistas:
                achar(furo, pag, dep, "depth", dep, "profundidade repetida",
                      "duas leituras na mesma profundidade — "
                      "a segunda foi ignorada no caminho")
                continue
            vistas.add(prof_m)
            estacoes.append((prof_m, dip, az))
            metas.append({"pagina": pag, "depth": dep, "rumo": _str(vr),
                          "inclinacao": _str(vi), "prof_m": prof_m})

        # ordena as duas listas juntas, senão os metadados dessincronizam
        if estacoes:
            juntos = sorted(zip(estacoes, metas), key=lambda x: x[0][0])
            estacoes = [e for e, _ in juntos]
            metas = [m for _, m in juntos]
        # ── etapa 3: caminho 3D
        pts = trajetoria(estacoes) if len(estacoes) >= 2 else []
        b = boca.get(furo) or {}

        # ── etapa 4: medir o que está torto
        #
        # NÃO existe teste de "furo acima da boca": em mina subterrânea furar
        # para CIMA é rotina — você fura da galeria para o minério acima do
        # nível. Neste PDF 36 dos 96 furos sobem do começo ao fim. Sem a
        # topografia da superfície não há como dizer que subir é erro.
        dogleg_max = 0.0
        curvas: list[tuple[float, dict, dict]] = []
        for i, p in enumerate(pts):
            if i == 0:
                continue
            ant = pts[i - 1]
            dogleg_max = max(dogleg_max, p["dogleg"])
            if p["dogleg"] > lim_dogleg:
                curvas.append((p["dogleg"], ant, p))
            if _dif_ang(p["az"], ant["az"]) > 30:
                achar(furo, "", round(p["prof"], 2), "rumo_verdadeiro", "",
                      "salto de azimute",
                      f"azimute foi de {ant['az']:.1f}° para {p['az']:.1f}° "
                      f"em {p['prof'] - ant['prof']:.1f} m")
            if ant["dip"] < -5 and p["dip"] > 5:
                achar(furo, "", round(p["prof"], 2), "inclinacao", "",
                      "inversão de mergulho",
                      f"descia {ant['dip']:.1f}° e passou a subir {p['dip']:.1f}° "
                      f"— possível sinal perdido na extração")
        # ── fora da tendência do furo (o caso R-878)
        #
        # Um valor pode ser válido em TUDO — duas letras, grau < 90,
        # minuto < 59 — e ainda estar errado. `n 30°00' w` no meio de uma
        # série que vai de 5° a 356° passa em qualquer regra de formato. O
        # que o denuncia é a tendência: a broca desvia aos poucos, então
        # cada estação tem de estar perto da interpolação das vizinhas.
        if len(estacoes) >= 4:
            for campo, nome, unidade in ((2, "rumo_verdadeiro", "°"),
                                         (1, "inclinacao", "°")):
                res = residuos(estacoes, campo)
                lim, mediana = limite_residuo(res, piso_tend)
                for i in _pior_de_cada_sequencia(res, lim):
                    d = res[i]
                    esp = esperado(estacoes, i, campo)
                    if d is None:
                        continue
                    m = metas[i]
                    atual = m["rumo"] if campo == 2 else m["inclinacao"]
                    sug, conf, extra = "", "", ""
                    if campo == 2 and esp is not None:
                        # tenta os erros de OCR conhecidos e aceita o palpite
                        # só se ele cair de volta na tendência
                        cands = [(abs(_dif_ang(a, esp)), t, o)
                                 for t, a, o in candidatos_rumo(atual)]
                        cands.sort()
                        if cands and cands[0][0] <= max(5.0, mediana * 3):
                            _, t, o = cands[0]
                            sug, conf, extra = t, "alta", f"; {o} explica"
                    achar(furo, m["pagina"], m["depth"], nome, atual,
                          "foge da tendência do furo",
                          f"a estação está {d:.1f}{unidade} fora do que as duas "
                          f"vizinhas preveem ({esp:.1f}{unidade}); no resto do "
                          f"furo o desvio mediano é {mediana:.1f}{unidade}"
                          f"{extra} — valor válido no formato, errado na "
                          f"geometria", sug, conf)

        # um furo torto tem o trecho ruim repetido em várias estações; os 3
        # piores localizam o problema sem inundar o CSV
        for dl, ant, p in sorted(curvas, reverse=True, key=lambda c: c[0])[:3]:
            achar(furo, "", round(p["prof"], 2), "trajetoria", "",
                  "dogleg acima do limite",
                  f"{dl:.1f}°/30m — o furo virou {p['beta']:.1f}° em "
                  f"{p['prof'] - ant['prof']:.1f} m "
                  f"(de {ant['az']:.1f}°/{ant['dip']:.1f}° para "
                  f"{p['az']:.1f}°/{p['dip']:.1f}°)")

        # o survey não pode passar da PROFUNDIDADE do cabeçalho: quando passa,
        # ou a profundidade está errada ou o furo juntou folhas de outro furo
        # (o R-809 aparece nas páginas 1-5 e de novo em 418-421)
        # elevação da boca: as folhas do mesmo furo têm de concordar. Quando
        # uma delas é 10, 100 ou 1000 vezes a outra, o que se perdeu foi o
        # ponto decimal — o R-823 tem `24363` nas págs 345 e 348 contra
        # `24.363` nas 346 e 349. É o que impede as folhas de se juntarem.
        zs = elevs.get(furo) or []
        if len(zs) > 1:
            zmin, pmin = min(zs)
            zmax, pmax = max(zs)
            if zmin and zmax != zmin:
                r_z = zmax / zmin
                fator = next((k for k in (10, 100, 1000)
                              if abs(r_z - k) < 0.01 * k), None)
                if fator:
                    achar(furo, pmax, "", "elevacao", zmax,
                          "elevação da boca com ponto decimal perdido",
                          f"pág {pmax} diz {zmax:g} e pág {pmin} diz {zmin:g} — "
                          f"{fator}× exato, é o ponto que faltou; é isso que "
                          f"impede as folhas do furo de se juntarem",
                          f"{zmin:g}", "alta", "INVALIDO")
                elif r_z > 1.05:
                    achar(furo, pmax, "", "elevacao", zmax,
                          "elevação da boca em desacordo entre folhas",
                          f"pág {pmax} diz {zmax:g} e pág {pmin} diz {zmin:g}")

        profs = (cab.get(furo) or {}).get("profs") or []
        if profs and estacoes:
            fundo = estacoes[-1][0]
            # compara com a MAIOR profundidade declarada: basta uma folha do
            # cabeçalho concordar com o survey para não haver contradição
            pm, pbruto, pu, ppag = max(profs)
            if fundo > pm * 1.1:
                # 3.28 = 1/0.3048: o survey é a MESMA medida, na outra unidade
                razao = fundo / pm
                pista = (f" — se as estações fossem PÉS o fundo daria "
                         f"{fundo * PE_EM_METRO:.1f} m, que casa com o cabeçalho "
                         f"(razão {razao:.2f} ≈ 3.28): unidade_depth errada"
                         if 2.8 < razao < 3.8 else
                         " — folhas de outro furo caíram neste grupo?")
                achar(furo, ppag, round(fundo, 2), "depth", "",
                      "survey passa da profundidade do furo",
                      f"a última estação está em {fundo:.1f} m mas o cabeçalho "
                      f"diz {pm:.1f} m ({pbruto:g} {pu or '?'}){pista}",
                      "", "", "INVALIDO")
            # duas folhas do mesmo furo declarando a profundidade em unidades
            # diferentes: uma delas guardou o valor já convertido
            if len(profs) > 1:
                mn = min(profs)
                if 2.8 < pm / mn[0] < 3.8:
                    achar(furo, mn[3], "", "profundidade", mn[1],
                          "profundidade do cabeçalho em duas unidades",
                          f"pág {mn[3]} diz {mn[1]:g} {mn[2]} ({mn[0]:.1f} m) e "
                          f"pág {ppag} diz {pbruto:g} {pu} ({pm:.1f} m) — "
                          f"razão {pm / mn[0]:.2f} ≈ 3.28, uma das duas está "
                          f"com o valor já convertido",
                          "", "", "INVALIDO")

        # todo furo do survey tem de aparecer no HTML; o que não dá para
        # DESENHAR aparece na tabela com o motivo, nunca omitido em silêncio
        if not pts:
            sem = (f"só {len(estacoes)} estação válida — precisa de 2 para "
                   f"haver caminho" if len(estacoes) < 2 else "sem geometria")
        elif b.get("s") is None or b.get("w") is None:
            sem = "sem coordenada da boca no coordinate.xlsx"
        else:
            sem = ""
            z0 = b["z"] if b.get("z") not in (None, 9999) else 0.0
            desenho.append({
                "furo": furo,
                "x": [round(b["w"] + p["e"], 2) for p in pts],
                "y": [round(b["s"] + p["n"], 2) for p in pts],
                "z": [round(z0 + p["u"], 2) for p in pts],
                "prof": [round(p["prof"], 2) for p in pts],
            })
        if sem:
            achar(furo, b.get("pagina", ""), "", "trajetoria", "",
                  "furo sem caminho desenhável", sem)

        azs = [a for _, _, a in estacoes]
        mc = _media_circular(azs)
        resumo.append({
            "furo": furo,
            "paginas": ",".join(p for p in pgs if p),
            "estacoes_na_planilha": len(rs),
            "estacoes_usadas": len(estacoes),
            "profundidade_m": round(max((p for p, _, _ in estacoes), default=0.0), 2),
            "azimute_medio": round(mc, 1) if mc is not None else "",
            "dogleg_max": round(dogleg_max, 1),
            "levantamento": "nao" if tipos == {"ni"} else "sim",
            "cabecalho_inclinacao": (cab.get(furo) or {}).get("inclinacao", ""),
            "achados": sum(1 for a in achados[n_ach0:]
                            if a["severidade"] != "NOTA"),
            "desenhado": "nao" if sem else "sim",
            "status": "",
        })

    # NÃO existe teste de "furo contra os vizinhos".
    #
    # A ideia era pegar a letra cardeal trocada (`V` lido como `W`) pelo furo
    # que aponta contra os de perto. Medido neste PDF, o teste deu 11 achados e
    # TODOS eram falsos. Dois motivos, os dois próprios de mina subterrânea:
    #
    #   · um leque sai da mesma praça e abre muito — R-846..R-857 são 13 furos
    #     da mesma boca varrendo 165°, de SW até N. A ponta do leque "discorda"
    #     do meio dele sem que nada esteja errado.
    #   · fura-se para os DOIS lados da galeria — R-816/R-818 apontam a 307° e
    #     321°, e a 5 m deles R-807/R-809/R-813 apontam a 110°. São duas frentes
    #     opostas, ambas legítimas.
    #
    # O que sobra de informação útil é a coerência do furo COM ELE MESMO, e
    # disso já cuidam o `salto de azimute` e o `dogleg`: a única estação do
    # corpus que vira contra o próprio furo é a pág 355, e o motivo dela é a
    # letra inicial ausente, que o `rumo não converte em azimute` já aponta.

    # status por furo
    sev: dict[str, set] = defaultdict(set)
    for a in achados:
        sev[a["furo"]].add(a["severidade"])
    for r in resumo:
        s = sev.get(r["furo"], set())
        # NOTA nao e problema: o furo cujo unico achado e uma transcricao fiel
        # (o `sul` por extenso) continua ok
        r["status"] = ("INVALIDO" if "INVALIDO" in s
                       else "SUSPEITO" if "SUSPEITO" in s else "ok")

    out_res = ROOT / "output" / f"trajetoria_{stem}_furos.csv"
    out_htm = ROOT / "output" / f"trajetoria_{stem}.html"
    # o arquivo que a pessoa revisou NUNCA é sobrescrito
    destino = (ROOT / "output" / f"trajetoria_{stem}_novo.csv") if revisado else out_ach

    ordem = {"INVALIDO": 0, "SUSPEITO": 1, "NOTA": 2}
    achados.sort(key=lambda a: (ordem.get(a["severidade"], 9), a["furo"],
                                a["depth"] if isinstance(a["depth"], (int, float)) else -1))
    # a correção já aplicada volta no CSV, para não se perder na próxima rodada
    for a in achados:
        a["correcao"] = correcoes.get(
            _chave_linha(a["furo"], a["pagina"], a["depth"], a["campo"]), "")
    with destino.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=[
            "severidade", "furo", "pagina", "depth", "campo", "valor_na_planilha",
            "regra", "o_que_esta_errado", "sugestao", "confianca", "correcao"],
            extrasaction="ignore")
        w.writeheader()
        w.writerows(achados)
    with out_res.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=[
            "status", "furo", "paginas", "levantamento", "estacoes_na_planilha",
            "estacoes_usadas", "profundidade_m", "azimute_medio", "dogleg_max",
            "cabecalho_inclinacao", "desenhado", "achados"], extrasaction="ignore")
        w.writeheader()
        w.writerows(resumo)

    suspeitos = sorted({a["furo"] for a in achados})
    out_htm.write_text(_html(stem, desenho, suspeitos, resumo, achados),
                       encoding="utf-8")

    c = Counter(r["status"] for r in resumo)
    print(f"{stem}: {len(resumo)} furos — ok {c['ok']}, "
          f"suspeito {c['SUSPEITO']}, invalido {c['INVALIDO']}")
    cs = Counter(a["severidade"] for a in achados)
    print(f"  {len(achados)} achados ({cs['INVALIDO']} invalidos, "
          f"{cs['SUSPEITO']} suspeitos, {cs['NOTA']} notas)")
    for regra, n in Counter(a["regra"] for a in achados).most_common(20):
        print(f"     {n:4d}  {regra}")

    if correcoes:
        # o que as suas correções resolveram: a linha corrigida que não
        # aparece mais entre os achados fechou; a que aparece, não fechou
        ainda = {_chave_linha(a["furo"], a["pagina"], a["depth"], a["campo"])
                 for a in achados}
        print(f"\n  suas correções: {len(aplicadas)} de {len(correcoes)} casaram "
              f"com uma linha do survey")
        for k, (antes, depois) in sorted(aplicadas.items()):
            marca = "ainda torto" if k in ainda else "FECHOU"
            print(f"     [{marca:11s}] {k[0]} pág {k[1]} d={k[2]} {k[3]}: "
                  f"`{antes}` → `{depois}`")
        for k in sorted(set(correcoes) - set(aplicadas)):
            print(f"     [NAO ACHEI  ] {k[0]} pág {k[1]} d={k[2]} {k[3]} — "
                  f"confira furo/pagina/depth/campo")

    print(f"\n  {destino}\n  {out_res}\n  {out_htm}")
    if not revisado:
        print("\n  Preencha a coluna `correcao` e rode de novo: ele usa os seus\n"
              "  valores, refaz a geometria e grava em _novo.csv o que fechou.")


def _esc(v) -> str:
    return (str(v if v is not None else "")
            .replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def _html(stem, desenho, suspeitos, resumo, achados) -> str:
    dados = json.dumps({"furos": desenho, "suspeitos": suspeitos}, ensure_ascii=False)
    porfuro = defaultdict(list)
    for a in achados:
        porfuro[a["furo"]].append(a["regra"])
    ordem_st = {"INVALIDO": 0, "SUSPEITO": 1, "ok": 2}
    furos = "".join(
        f"<tr class='{r['status']}'><td>{r['status']}</td>"
        f"<td>{_esc(r['furo'])}</td><td>{_esc(r['paginas'])}</td>"
        f"<td>{r['estacoes_usadas']}/{r['estacoes_na_planilha']}</td>"
        f"<td>{r['profundidade_m']}</td><td>{r['azimute_medio']}</td>"
        f"<td>{r['dogleg_max']}</td><td>{r['levantamento']}</td>"
        f"<td>{r['desenhado']}</td>"
        f"<td>{_esc('; '.join(sorted(set(porfuro.get(r['furo'], [])))))}</td></tr>"
        for r in sorted(resumo, key=lambda r: (ordem_st.get(r["status"], 9),
                                               r["furo"])))
    linhas = "".join(
        f"<tr class='{a['severidade']}'><td>{a['severidade']}</td>"
        f"<td>{_esc(a['furo'])}</td><td>{_esc(a['pagina'])}</td>"
        f"<td>{_esc(a['depth'])}</td><td>{_esc(a['campo'])}</td>"
        f"<td>{_esc(a['valor_na_planilha'])}</td><td>{_esc(a['regra'])}</td>"
        f"<td>{_esc(a['o_que_esta_errado'])}</td><td>{_esc(a['sugestao'])}</td></tr>"
        for a in achados)
    c = Counter(r["status"] for r in resumo)
    return (_TPL.replace("__DADOS__", dados)
                .replace("__STEM__", _esc(stem))
                .replace("__FUROS__", furos)
                .replace("__NFUROS__", str(len(resumo)))
                .replace("__NACH__", str(len(achados)))
                .replace("__LINHAS__", linhas)
                .replace("__OK__", str(c["ok"]))
                .replace("__SUS__", str(c["SUSPEITO"]))
                .replace("__INV__", str(c["INVALIDO"]))
                .replace("__TOT__", str(len(resumo)))
                .replace("__NDES__", str(len(desenho))))


_TPL = r"""<!doctype html>
<meta charset="utf-8"><title>Trajetoria __STEM__</title>
<style>
 body{font:13px/1.5 system-ui,sans-serif;margin:0;background:#11131a;color:#e6e8ef}
 h1{font-size:17px;margin:14px 16px 2px} .sub{margin:0 16px 12px;color:#99a}
 .wrap{display:flex;flex-wrap:wrap;gap:12px;padding:0 16px}
 .card{background:#191c26;border:1px solid #2a2f3e;border-radius:8px;padding:8px}
 .card h2{font-size:12px;margin:0 0 6px;color:#9aa4bf;font-weight:600;
          text-transform:uppercase;letter-spacing:.5px}
 canvas{display:block;background:#0d0f15;border-radius:4px}
 #td{cursor:grab}
 table{border-collapse:collapse;width:calc(100% - 32px);margin:16px;font-size:12px}
 th,td{border-bottom:1px solid #2a2f3e;padding:4px 7px;text-align:left;vertical-align:top}
 th{color:#9aa4bf;position:sticky;top:0;background:#11131a}
 tr.INVALIDO td:first-child{color:#ff6b6b;font-weight:600}
 tr.SUSPEITO td:first-child{color:#ffd166;font-weight:600}
 tr.ok td:first-child{color:#8fe3ad}
 tr.NOTA td:first-child{color:#7f8aa8}
 h2.sec{font-size:13px;margin:22px 16px 0;color:#9aa4bf;text-transform:uppercase;
        letter-spacing:.5px}
 h2.sec code{text-transform:none;color:#e6e8ef}
 .pill{display:inline-block;padding:1px 8px;border-radius:10px;margin-right:6px}
 .ok{background:#1f3a2a;color:#8fe3ad}
 .su{background:#3a3420;color:#ffd166}
 .iv{background:#3a2020;color:#ff8f8f}
 #tip{position:fixed;pointer-events:none;background:#000d;border:1px solid #444;
      padding:3px 7px;border-radius:4px;font-size:11px;display:none}
</style>
<h1>Trajetória — __STEM__</h1>
<p class="sub"><b>__TOT__ furos</b> (__NDES__ com caminho desenhável) &nbsp;
 <span class="pill ok">ok __OK__</span>
 <span class="pill su">suspeito __SUS__</span>
 <span class="pill iv">inválido __INV__</span>
 &nbsp;· cinza = ok, vermelho = com achado · arraste o 3D para girar</p>
<div class="wrap">
 <div class="card"><h2>Planta (de cima)</h2><canvas id="pl" width="430" height="430"></canvas></div>
 <div class="card"><h2>Seção (de lado)</h2><canvas id="se" width="430" height="430"></canvas></div>
 <div class="card"><h2>3D — arraste</h2><canvas id="td" width="430" height="430"></canvas></div>
</div>
<div id="tip"></div>

<h2 class="sec">Todos os furos do survey (__NFUROS__)</h2>
<table><thead><tr><th>status</th><th>furo</th><th>páginas</th>
<th title="estações usadas / estações na planilha">est.</th>
<th>prof. (m)</th><th>azimute</th><th>dogleg máx</th><th>levant.</th>
<th>no desenho</th><th>o que apareceu</th></tr></thead>
<tbody>__FUROS__</tbody></table>

<h2 class="sec">Achados (__NACH__) — preencha <code>correcao</code> no CSV</h2>
<table><thead><tr><th>sev</th><th>furo</th><th>pág</th><th>depth</th><th>campo</th>
<th>valor</th><th>regra</th><th>o que está errado</th><th>sugestão</th></tr></thead>
<tbody>__LINHAS__</tbody></table>
<script>
const D = __DADOS__, SUS = new Set(D.suspeitos), F = D.furos;
function ext(get){
 let a=1e30,b=-1e30;
 for(const f of F) for(const v of get(f)){ if(v<a)a=v; if(v>b)b=v; }
 if(a>b){a=0;b=1} if(b-a<1e-9){b=a+1}
 return [a,b];
}
const EX=ext(f=>f.x), EY=ext(f=>f.y), EZ=ext(f=>f.z);

function mk(id, proj, ea, eb){
 const cv=document.getElementById(id), g=cv.getContext('2d');
 const W=cv.width, H=cv.height, P=26;
 const s=Math.min((W-2*P)/(ea[1]-ea[0]), (H-2*P)/(eb[1]-eb[0]));
 g.strokeStyle='#232838'; g.lineWidth=1;
 for(let i=0;i<=4;i++){
  const t=P+i*(W-2*P)/4;
  g.beginPath(); g.moveTo(t,P); g.lineTo(t,H-P);
  g.moveTo(P,t); g.lineTo(W-P,t); g.stroke();
 }
 for(const f of F){
  const pr=proj(f), bad=SUS.has(f.furo), tela=[];
  g.strokeStyle = bad ? '#ff6b6b' : '#59607a';
  g.lineWidth = bad ? 1.8 : 1;
  g.beginPath();
  for(let i=0;i<pr.a.length;i++){
   const X=P+(pr.a[i]-ea[0])*s, Y=H-P-(pr.b[i]-eb[0])*s;
   tela.push([X,Y]);
   i ? g.lineTo(X,Y) : g.moveTo(X,Y);
  }
  g.stroke();
  g.fillStyle = bad ? '#ff6b6b' : '#8d96b5';
  g.beginPath(); g.arc(tela[0][0], tela[0][1], 2, 0, 7); g.fill();
  // 93 das 95 bocas deste PDF ficam a menos de 10 px uma da outra: os furos
  // saem todos das mesmas galerias. Por isso o tooltip procura o ponto mais
  // perto de TODO o caminho, não só da boca.
  if(id==='pl') f._pts=tela;
 }
}
mk('pl', f=>({a:f.x,b:f.y}), EX, EY);
mk('se', f=>({a:f.x,b:f.z}), EX, EZ);

// 3D: projeção girável, sem biblioteca
const cv=document.getElementById('td'), g3=cv.getContext('2d');
let yaw=.6, pit=.5, drag=null;
const cx=(EX[0]+EX[1])/2, cy=(EY[0]+EY[1])/2, cz=(EZ[0]+EZ[1])/2;
const span=Math.max(EX[1]-EX[0], EY[1]-EY[0], EZ[1]-EZ[0]) || 1;
function d3(){
 const W=cv.width, H=cv.height, s=(W-60)/span;
 g3.clearRect(0,0,W,H);
 const cyw=Math.cos(yaw), syw=Math.sin(yaw), cp=Math.cos(pit), sp=Math.sin(pit);
 for(const f of F){
  const bad=SUS.has(f.furo);
  g3.strokeStyle = bad ? '#ff6b6b' : '#59607a';
  g3.lineWidth = bad ? 1.8 : 1;
  g3.beginPath();
  for(let i=0;i<f.x.length;i++){
   const X=(f.x[i]-cx)*s, Y=(f.y[i]-cy)*s, Z=(f.z[i]-cz)*s;
   const a=X*cyw - Y*syw, b=(X*syw + Y*cyw)*sp - Z*cp;
   i ? g3.lineTo(W/2+a, H/2+b) : g3.moveTo(W/2+a, H/2+b);
  }
  g3.stroke();
 }
}
d3();
cv.onmousedown = e => { drag=[e.clientX,e.clientY,yaw,pit]; cv.style.cursor='grabbing'; };
window.onmouseup = () => { drag=null; cv.style.cursor='grab'; };
window.onmousemove = e => {
 if(!drag) return;
 yaw = drag[2] + (e.clientX-drag[0])*.01;
 pit = Math.max(-1.4, Math.min(1.4, drag[3] + (e.clientY-drag[1])*.01));
 d3();
};

// tooltip na planta
const tip=document.getElementById('tip'), pl=document.getElementById('pl');
pl.onmousemove = e => {
 const r=pl.getBoundingClientRect(), mx=e.clientX-r.left, my=e.clientY-r.top;
 let best=null, bi=0, bd=144;
 for(const f of F){
  if(!f._pts) continue;
  for(let i=0;i<f._pts.length;i++){
   const d=(f._pts[i][0]-mx)**2 + (f._pts[i][1]-my)**2;
   if(d<bd){ bd=d; best=f; bi=i; }
  }
 }
 if(best){
  tip.style.display='block';
  tip.style.left=(e.clientX+10)+'px';
  tip.style.top=(e.clientY+10)+'px';
  tip.textContent = best.furo + ' — ' + best.prof[bi] + ' m de '
                  + best.prof[best.prof.length-1] + ' m'
                  + (SUS.has(best.furo) ? ' ⚠' : '');
 } else tip.style.display='none';
};
pl.onmouseleave = () => tip.style.display='none';
</script>
"""


if __name__ == "__main__":
    main()
