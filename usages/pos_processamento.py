#!/usr/bin/env python3
"""Pós-processamento de domínio — regras de negócio pós-pipeline.
Read-only nos originais (output/xlsx/) — salva cópias corrigidas em output/xlsx_pos/.
Gera log completo em output/xlsx_pos/log_pos_processamento.md.
"""
from __future__ import annotations

import argparse
import re
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

OUT = Path("output")
XLSX = OUT / "xlsx"
OUT_DIR = OUT / "xlsx_pos"
LOG = OUT_DIR / "log_pos_processamento.md"
MISTRAL = OUT / "mistral"

# ──────────────────────────────────────────────────────────────────────
# Utilitários
# ──────────────────────────────────────────────────────────────────────

def num_raw(v: str) -> float:
    """Valor numérico bruto (sem pontos) para comparação de moda."""
    return float(re.sub(r"\D", "", v))


def coord_to_decimal(v: str) -> str:
    """Último ponto = decimal; anteriores = milhar.
    Ex: 102.582.60 → 102582.60 | 102.592.678 → 102592.678"""
    s = v.strip()
    if "." not in s:
        return s
    parts = s.split(".")
    int_part = "".join(parts[:-1])
    dec_part = parts[-1]
    if not dec_part.isdigit():
        return s
    return f"{int_part}.{dec_part}"


def format_elev(v):
    """Elevação como NÚMERO com 3 casas. Devolvia a string `"115.220"`, que o
    Excel grava como texto (alinhada à esquerda, fora de somas e importações).
    Texto que não é número volta como veio."""
    s = str(v).strip()
    s = re.sub(r"^0+(?=\d)", "", s)
    try:
        return round(float(s), 3)
    except ValueError:
        return s


# Campos descritivos: o OCR os lê diferente entre folhas (`morro velho` vs
# `murro velho`, `mina r. jsos` vs `mina ra. jsos`) e isso impedia o
# agrupamento. Não identificam o furo — são resolvidos por moda, como o
# local_sondagem. Profundidade, coordenadas, datas e direção continuam
# decidindo se duas folhas são o mesmo registro.
_DESCRITIVOS = ("local_sondagem", "corpo", "localidade", "horizonte", "descrito_por")


def _vazio(v) -> bool:
    """None ou string em branco. `9999` e valor (sentinela), nao vazio."""
    return v is None or str(v).strip() == ""


def _pag1(v) -> int | None:
    n = re.findall(r"\d+", str(v or ""))
    return int(n[0]) if n else None


def _blocos(ps, gap: int = 2) -> list[list[int]]:
    """Folhas do mesmo furo sao paginas vizinhas. `1..5` e `418..421` sao
    dois blocos, nao um intervalo de 421 paginas."""
    out: list[list[int]] = []
    for x in sorted(set(ps)):
        if out and x - out[-1][-1] <= gap:
            out[-1].append(x)
        else:
            out.append([x])
    return out


def _txt(v) -> str:
    """Texto comparável: sem acento, sem caixa, `º`=`°`, espaços colapsados.

    Duas folhas do mesmo furo escrevem `n 08° 34' e` e `n 08º 34' e` — é a
    mesma direção, com o símbolo de grau lido como ordinal. Sem isso o
    agrupamento não junta."""
    s = unicodedata.normalize("NFKD", str(v).strip().lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s.replace("º", "°").replace("ª", "°"))


def _moda(vals):
    """Valor mais frequente entre os não vazios (comparando texto normalizado)."""
    v = [x for x in vals if not _vazio(x)]
    if not v:
        return None
    topo = Counter(_txt(x) for x in v).most_common(1)[0][0]
    return next(x for x in v if _txt(x) == topo)


def _compat(acc: dict, novo: dict, campos) -> tuple[bool, str]:
    """Iguais ou um vazio -> agrupa. Valores diferentes -> nao agrupa."""
    for c in campos:
        a, b = acc.get(c), novo.get(c)
        if _vazio(a) or _vazio(b):
            continue
        if _txt(a) != _txt(b):
            return False, f"{c}: `{a}` != `{b}`"
    return True, ""


def _rotulo(ps) -> str:
    lo, hi = min(ps), max(ps)
    return str(lo) if lo == hi else f"{lo} A {hi}"


def _reescrever(ws, header: list, linhas: list[dict]) -> None:
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row)
    for l in linhas:
        ws.append([l.get(c) for c in header])


def _linhas(ws):
    header = [str(c.value).strip() if c.value else "" for c in ws[1]]
    return header, [{header[i]: c.value for i, c in enumerate(r)}
                    for r in ws.iter_rows(min_row=2)]


def norm_furo_key(v: str) -> str:
    """Chave de agrupamento: apenas dígitos."""
    return re.sub(r"\D", "", v)


def dominant_prefix(all_furos: set[str]) -> str | None:
    """Prefixo de letra mais frequente no PDF."""
    cnt = Counter()
    for f in all_furos:
        m = re.match(r"^([A-Za-z]{1,4})[\s.\-=:]*\d", f)
        if m:
            cnt[m.group(1).lower()] += 1
    if not cnt:
        return None
    top, top_n = cnt.most_common(1)[0]
    if top_n == 1 and len(cnt) > 1:
        return None
    return top


def normalize_furo(v: str, dom: str) -> str:
    """Formato universal: LETRA(S)-NÚMERO (prefixo em maiúsculo). Valor semântico não validado — só formato.

    `Prolongamento` vira sufixo e é preservado: é OUTRA campanha de sondagem no
    mesmo buraco, com profundidade e unidade próprias (o R-826 do `826 - 880`
    tem 705.0' e o prolongamento 422.26 m). Sem o sufixo, o agrupamento do
    collar/coordinate fundiria as duas campanhas numa linha só.
    """
    if re.search(r"prolongam", v, re.I):
        base = re.sub(r"[-\s]*prolongam\w*", "", v, flags=re.I)
        return normalize_furo(base, dom) + " PROLONGAMENTO"
    v = v.strip()
    m = re.match(r"^([A-Za-z]{1,4})-\d+$", v)
    if m:
        return m.group(1).upper() + v[m.end(1):]
    m = re.match(r"^r\s+a\s+(\d+)", v, re.I)
    if m:
        return f"{dom.upper()}-{m.group(1)}"
    m = re.match(r"^([A-Za-z]{1,4})[\s.\-=:]*(\d+)", v)
    if m:
        return m.group(1).upper() + "-" + m.group(2)
    m = re.match(r"^(\d)([A-Za-z])[\s.\-=:]*(\d+)", v)
    if m:
        return dom.upper() + m.group(2).upper() + "-" + m.group(3)
    m = re.match(r"^(\d)[.\-\s]+(\d+)", v)
    if m:
        return dom.upper() + "-" + m.group(2)
    m = re.match(r"^(?:n\.?\s*º|nº|n\.)\s*(\d+)", v, re.I)
    if m:
        return dom.upper() + "-" + m.group(1)
    m = re.match(r"^(\d+)$", v)
    if m:
        return dom.upper() + "-" + m.group(1)
    return v


def prefix_of(v: str) -> str | None:
    m = re.match(r"^([A-Za-z]{1,4})[\s.\-=:]*\d", v)
    return m.group(1).lower() if m else None


def furo_col_of(header: list) -> str | None:
    """Retorna a coluna de furo (nome_do_furo ou bhid), se existir."""
    for c in ("nome_do_furo", "bhid"):
        if c in header:
            return c
    return None


# Rumo verdadeiro: validação por GEOMETRIA, não por lista de casos.
# Um rumo por quadrante tem grau 0-90, minuto e segundo 0-59, e termina numa
# letra cardeal. O que viola isso é erro de OCR — `°` lido como `0` concatena
# os números (`49047'` = grau 490) e a letra final vira outra (`...' t`).
# Esta função só DIAGNOSTICA: o passo A não altera nenhum valor.
_RUMO_NUMS = re.compile(r"\d+")
_CARDEAIS = ("N", "S", "E", "W")


_FINAL_DIGITO = re.compile(r"['\u2032]\s*\d{1,2}\s*$")


def rumo_motivo(v) -> str | None:
    """Por que este rumo é impossível, ou None se passa na geometria."""
    s = str(v or "").strip()
    if not s:
        return "vazio"
    # tira os marcadores de grau/minuto ANTES de olhar letras: o NFKD de `º`
    # devolve `o`, que seria contado como letra cardeal inválida
    up = re.sub(r"[°ººª′″'\"]", " ", s.upper())
    up = unicodedata.normalize("NFKD", up)
    letras = [c for c in up if c.isalpha()]
    if not letras:
        return "sem letra cardeal"
    fora = [c for c in letras if c not in _CARDEAIS]
    nums = [int(n) for n in _RUMO_NUMS.findall(s)]
    if not nums:
        return "sem número"
    grau = nums[0]
    if grau > 90:
        return f"grau {grau} > 90"
    if len(nums) > 1 and nums[1] > 59:
        return f"minuto {nums[1]} > 59"
    if len(nums) > 2 and nums[2] > 59:
        return f"segundo {nums[2]} > 59"
    if fora:
        return "letra fora de N/S/E/W: " + "/".join(sorted(set(fora)))
    # A estrutura é `N/S grau ° minuto ' W/E`. Um dígito solto DEPOIS do
    # marcador de minuto está na posição da letra final, não é segundo — o
    # `W` lido como `1`. Sem olhar a posição, `n 0º 35' 1` passa como
    # 0°35'01" e o erro fica invisível (foi o caso do R-626).
    # Só vale depois do minuto: em `n 28º 4` o dígito vem depois do GRAU e é
    # o minuto, e em `n 51' - 16` vem depois de um traço — nesses dois falta
    # a letra, que o documento às vezes não traz, e inventá-la seria adivinhar.
    if _FINAL_DIGITO.search(s) and not re.search(r"[A-Za-z]\\s*$", s):
        return "letra final lida como dígito"
    return None


def rumo_grau_zero(v):
    """O `°` lido como um dígito (ou como a letra `o`), desfeito pela posição.

    O separador de grau some e os números colam: `S 18°58' W` sai `s 18058' w`
    e `N 21°44' W` sai `n 21944' w` — o OCR devolve `0`, `9` ou outro dígito no
    lugar do símbolo. Não é preciso saber QUAL dígito: num grupo de 5 dígitos a
    posição do corte é única (2 de grau + separador + 2 de minuto), e num de 4
    também (1 + separador + 2). Só aceita se o resultado for geometricamente
    válido (grau ≤ 90, minuto ≤ 59).

    `18058` → 18|0|58 → `18°58'`      `21944` → 21|9|44 → `21°44'`
    `566`   → nenhum corte possível   (é a letra cardeal lida como dígito)
    Devolve (novo_valor, explicação) ou (None, motivo).
    """
    s = str(v or "")
    # a letra `o` entre dígitos é o próprio símbolo de grau (`n 83o 00' w`)
    mo = re.search(r"(?<=\d)\s*[oO](?=\s*\d)", s)
    if mo:
        novo = s[:mo.start()] + "°" + s[mo.end():]
        return novo, "letra `o` no lugar do símbolo de grau"
    m = re.search(r"\d+", s)
    if not m:
        return None, "sem número"
    d = m.group()
    i = len(d) - 3            # posição forçada do separador
    if i not in (1, 2):
        return None, f"{len(d)} dígitos: nenhum corte grau+minuto possível"
    grau, sep, minuto = d[:i], d[i], d[i + 1:]
    if int(grau) > 90 or int(minuto) > 59:
        return None, f"corte {grau}|{minuto} fora da faixa (grau ≤ 90, minuto ≤ 59)"
    resto = s[m.end():]
    apos = "" if resto[:1] in ("'", "′", "″", '"') else "'"
    novo = s[:m.start()] + f"{grau}°{minuto}" + apos + resto
    return novo, f"`{d}` = {grau}°{minuto}' (separador lido como `{sep}`)"


def rumo_letra(v, prefixos, sufixos):
    """Letra cardeal trocada pelo OCR, decidida pelas outras leituras do furo.

    O `W` sai como `1`/`T`, o `E` como `B`/`I`, o `N` como `H` — e a letra
    cortada é visualmente ambígua (`t` pode ser W ou E). Em vez de um mapa de
    substituição, usa o próprio furo: as outras leituras dele quase sempre
    repetem o mesmo quadrante. Só corrige quando as leituras VÁLIDAS do furo
    apontam para UMA letra naquela posição; empate ou ausência → fica revisar.

    `prefixos`/`sufixos`: Counter das letras válidas do furo em cada ponta.
    """
    s = str(v or "")
    if not s.strip():
        return None, "vazio"
    def manda(c):
        if not c:
            return None
        top = c.most_common()
        if len(top) > 1 and top[0][1] == top[1][1]:
            return None
        return top[0][0]
    mudou = []
    mp = re.match(r"^\s*([A-Za-z])", s)
    if mp and mp.group(1).upper() not in ("N", "S"):
        alvo = manda(prefixos)
        if not alvo:
            return None, "letra inicial inválida e o furo não tem maioria clara"
        s = s[:mp.start(1)] + alvo.lower() + s[mp.end(1):]
        mudou.append(f"`{mp.group(1)}`→`{alvo}` (início, maioria do furo)")
    ms = re.search(r"([A-Za-z])\s*$", s)
    if ms and ms.group(1).upper() not in ("E", "W"):
        alvo = manda(sufixos)
        if not alvo:
            return None, "letra final inválida e o furo não tem maioria clara"
        s = s[:ms.start(1)] + alvo.lower() + s[ms.end(1):]
        mudou.append(f"`{ms.group(1)}`→`{alvo}` (fim, maioria do furo)")
    if not mudou:
        return None, "nenhuma letra para trocar"
    return s, "; ".join(mudou)


def _maioria(c):
    """A letra dominante de um Counter, ou None se houver empate/vazio."""
    top = c.most_common()
    if not top or (len(top) > 1 and top[0][1] == top[1][1]):
        return None
    return top[0][0]


def rumo_inicial(v, maioria):
    """A letra cardeal inicial lida como dígito, decidida pela maioria do furo.

    `S 66°14' E` sai `566°14'e`: o `S` virou `5`. Quem diz qual letra é não é
    um mapa dígito→letra (o mesmo `5` já apareceu por `S` e o `8` também), é a
    maioria das leituras VÁLIDAS do próprio furo — e o grau que sobra tem de
    bater com elas (`817` → 17°, e o furo lê 16°, 15°, 17°).

    Só age quando o grau é IMPOSSÍVEL. Se já for válido (`03º 06'`, `45º 30'`),
    o que falta é a letra, e inventá-la seria adivinhar: devolve None. Essa
    distinção é o que separa `566°14'` (corrigível) de `03º 06'` (revisão).
    """
    s = str(v or "")
    m = re.match(r"^\s*(\d)(\d{2,})", s)
    if not m or not maioria:
        return None, "sem dígito inicial sobrando ou furo sem maioria clara"
    if int(m.group(2)) <= 90:
        return None, f"grau {m.group(2)} já é válido — falta só a letra (não se inventa)"
    cand = s[:m.start(1)] + maioria.lower() + " " + s[m.end(1):]
    if not rumo_motivo(cand):
        return cand, f"`{m.group(1)}` = `{maioria}` (maioria do furo)"
    novo, por = rumo_grau_zero(cand)
    if novo and not rumo_motivo(novo):
        return novo, f"`{m.group(1)}` = `{maioria}` (maioria do furo) + {por}"
    return None, "não fica válido nem com o separador de grau"


def rumo_final(v, maioria):
    """A letra cardeal final lida como dígito, decidida pela maioria do furo.

    `N 0°35' W` sai `n 0º 35' 1`: o `W` virou `1`. A posição é que denuncia —
    depois do minuto só cabe a letra. Qual letra é vem da maioria das leituras
    válidas do furo (e da DIREÇÃO do cabeçalho), nunca de um mapa dígito→letra.

    Nos furos sem levantamento — só boca e fundo, a mesma leitura repetida — a
    única fonte é o cabeçalho; sem ele, fica para revisão.
    """
    s = str(v or "")
    m = _FINAL_DIGITO.search(s)
    if not m:
        return None, "não termina em dígito depois do minuto"
    if not maioria:
        return None, "furo sem maioria clara para a letra final"
    cand = s[:m.start()] + s[m.start():].replace(
        re.search(r"\d{1,2}", m.group()).group(), maioria.lower(), 1)
    if rumo_motivo(cand):
        return None, "não fica válido com a letra da maioria"
    return cand, f"dígito final = `{maioria}` (maioria do furo)"


def rumo_votos(valores):
    """Counters das letras cardeais válidas (início, fim) de um conjunto de rumos."""
    ini, fim = Counter(), Counter()
    for v in valores:
        if rumo_motivo(v):
            continue
        s = str(v or "")
        a = re.match(r"^\s*([A-Za-z])", s)
        b = re.search(r"([A-Za-z])\s*$", s)
        if a and a.group(1).upper() in ("N", "S"):
            ini[a.group(1).upper()] += 1
        if b and b.group(1).upper() in ("E", "W"):
            fim[b.group(1).upper()] += 1
    return ini, fim


# Formato canônico do rumo: letra n/s, grau, `°`, minuto de 2 dígitos,
# `'`, segundo opcional com `"`, letra w/e. Ex.: `n 36°52' w`.
_RUMO_CANON = re.compile(r"^[ns] \d{1,2}°\d{2}'(?:\d{2}\")? [we]$")


def rumo_formata(v):
    """Põe o rumo no formato canônico `n 36°52' w`, sem mudar o valor.

    Unifica `º` e `°`, tira os espaços de dentro, completa o minuto
    ausente com `00'` e troca por marcador o traço que o OCR deixou no lugar
    (`n 24-20-46 w` → `n 24°20'46" w`).

    Só formata o que já está completo. Sem a letra cardeal inicial ou final o
    valor fica como está: completá-lo seria inventar o quadrante, e há folhas
    em que o documento realmente não traz a letra (o R-500 é `n 03º 06'`,
    sem nada depois do minuto). Devolve None quando não há o que mudar.
    """
    s = str(v or "").strip()
    if not s or _RUMO_CANON.match(s):
        return None
    # o marcador de grau sai ANTES do NFKD: o NFKD de `º` devolve `o`, que
    # seria contado como letra cardeal
    limpo = unicodedata.normalize("NFKD", re.sub("[º°]", " ", s.lower()))
    letras = re.findall(r"[a-z]", limpo)
    nums = re.findall(r"\d+", s)
    if len(letras) != 2 or not nums or len(nums) > 3:
        return None
    a, b = letras
    if a not in "ns" or b not in "we":
        return None
    g = int(nums[0])
    m = int(nums[1]) if len(nums) > 1 else 0
    sg = int(nums[2]) if len(nums) > 2 else None
    if g > 90 or m > 59 or (sg is not None and sg > 59):
        return None
    seg = f'{sg:02d}"' if sg is not None else ""
    return f"{a} {g}°{m:02d}'{seg} {b}"


# Inclinação: o mesmo `°` lido como dígito que estraga o rumo, estraga a
# inclinação da célula ao lado — `- 13900'` é `-13°00'`, e o modelo gravou
# -139. O valor não dá para recuperar do XLSX: -139 poderia ser 139°00' ou
# 13°90'. A fonte é o markdown do OCR, casado por PÁGINA + PROFUNDIDADE
# (nunca por posição de linha — é o que o levantamento de QA pede).
#
# Trava: só corrige onde o markdown traz o marcador CORROMPIDO. Onde o `°`
# saiu correto a extração está boa, e uma divergência ali é falso casamento —
# na pág 148 do `881 - R1008` a tabela tem uma coluna de intervalo a mais e a
# profundidade `73,7` do intervalo casava com a inclinação da linha seguinte.
_INC_PAR = re.compile(
    r"(\d+(?:[.,]\d+)?)\s*(?:m\b|['′])?\s*\|?\s*"      # profundidade
    r"([+-])\s*(\d{1,5})\s*(?:[º°]\s*(\d{1,2}))?\s*['′]")


def inclinacao_do_md(md: str) -> dict:
    """`{profundidade: inclinação decimal}` das leituras com marcador corrompido.

    `- 01900'` = 01|9|00 = -1,0 — o corte é em len-3, igual ao do rumo: o
    dígito do meio é o separador, qualquer que seja. Profundidade que apareça
    com duas inclinações diferentes é descartada.
    """
    out: dict = {}
    for m in _INC_PAR.finditer(md or ""):
        if m.group(4) is not None:
            continue                      # marcador correto: extração confiável
        d = m.group(3)
        # Só grupos de 4-5 dígitos. Tentei estender para 3 e dá falso
        # positivo: no `R_379_438` pág 44 o intervalo de profundidade
        # `60.0' - 112'` casa com o padrão e `112` seria lido como 11°2'.
        # O caso que ficou de fora é o R-637, cuja inclinação o OCR escreve
        # sem apóstrofo (`100' - 120 N 83o 00' W`) e a regex não alcança.
        if not 4 <= len(d) <= 5:
            continue
        g, mi = int(d[:-3]), int(d[-2:])
        if g > 90 or mi > 59:
            continue
        v = g + mi / 60
        if m.group(2) == "-":
            v = -v
        k = round(float(m.group(1).replace(",", ".")), 2)
        if k in out and out[k] is not None and abs(out[k] - v) > 1e-9:
            out[k] = None
        else:
            out.setdefault(k, v)
    return {k: v for k, v in out.items() if v is not None}


# Inclinação: validação por GEOMETRIA, igual à do rumo. Um furo inclina de 0 a
# 90 graus (o sinal dá o sentido), ou a célula traz `horizontal`/`vertical` por
# extenso. O que viola isso é erro de OCR ou rótulo copiado como valor: a pág
# 167 do `R_442_523` traz `INCLINAÇÃO Inclinação` e o rótulo chegou ao XLSX.
# Esta função só DIAGNOSTICA — não altera nenhum valor.
_INC_PALAVRA = ("horizontal", "vertical")


def inclinacao_motivo(v) -> str | None:
    """Por que esta inclinação é impossível, ou None se passa na geometria."""
    # `str(v or "")` devolvia "" para o número 0 — a inclinação de um furo
    # HORIZONTAL, que é o valor mais comum do acervo — e o furo era acusado
    # de não ter inclinação. `0` é um valor; só None e "" são vazio.
    s = "" if v is None else str(v).strip()
    if not s:
        return "vazio"
    nu = re.sub(r"[^a-z]", "", s.lower())
    if nu in _INC_PALAVRA:
        # `horizontal.` (pág 171) é fiel ao documento, mas sai do conjunto de
        # valores do campo: vira sugestão de formato, não erro de leitura.
        return None if s.lower() == nu else f"`{s}` com ruído em volta de `{nu}`"
    try:
        x = float(s.replace(",", "."))
    except ValueError:
        return f"não é número nem {'/'.join(_INC_PALAVRA)}: `{s}`"
    if not -90 <= x <= 90:
        return f"{x} fora de -90..90"
    return None


def normalize_rumo(v: str) -> str | None:
    """Normaliza rumo_verdadeiro: formato `{N|S} {graus}°{min}' {E|W}`.
    - Ruído puro (sem N/S, sem grau) → None
    - `II`/`H`/`N.º`/`3` prefixo → N (ou S se houver pista)
    - Falta espaço (N76º) → N 76º
    - Ambíguos/inválidos mantidos + log pelo chamador."""
    s = v.strip()
    if not s:
        return None
    # Ruído puro: só número pequeno sem N/S e sem grau (ex: 0.2, 2.0) → None
    if re.fullmatch(r"[\d.,]+\s*['\u2032]?\s*[EW]?", s) and not re.search(r"[NSEW]", s[:1]) and float(re.sub(r"[^\d.]", "", s) or 0) < 30:
        return None
    # Prefixo corrompido → N/S
    if s.startswith("II ") or s.startswith("H "):
        s = "N " + s[2:].strip()
    elif s.startswith("N.º"):
        s = "N " + s[3:].strip()
    # Falta espaço N76 → N 76
    s = re.sub(r"^(N|S)(\d)", r"\1 \2", s)
    return s


# ──────────────────────────────────────────────────────────────────────
# Unidade (pés vs metros)
#
# A PROFUNDIDADE do furo é a âncora: ela quase sempre traz marcador
# explícito (`391.0'`, `109.0'(ft)`, `PROFUNDIDADE (m): 330,15`) e toda
# medida de profundidade do furo — De/Até, intervalos de amostra, survey
# — está na mesma unidade dela. Confirmado pela invariante do documento:
# o último intervalo de um furo termina na profundidade total
# (`PROFUNDIDADE 222.0' (ft)` ↔ `De-A 48.5 - 222.0`).
#
# Não dá pra usar o apóstrofo da célula do De/Até como sinal: o OCR o
# perde em blocos inteiros (R_379_438 perde da pág. 45 em diante, mas a
# PROFUNDIDADE continua marcada `(ft)` e o furo é pés). Ausência de
# apóstrofo é ausência de evidência, não evidência de metros.
#
# Elevação é o único campo fora dessa herança: vem sempre em metros.
# ──────────────────────────────────────────────────────────────────────

_AP = "['′´’]"                       # apóstrofo: reto, prime, agudo, curvo
_AP_OCR = r"\d\s*[ºª°%*!]"           # apóstrofo corrompido: 765.0ª  602.0º  318.0%

# Toda medida de profundidade herda a unidade da PROFUNDIDADE do furo.
DEPTH_FIELDS = ("de", "ate", "depth", "profundidade",
                "intervalo_inicio", "intervalo_fim")
# Elevação é sempre metros (confere em 100% dos PDFs do corpus).
ELEV_FIELDS = ("elevacao",)


# Rótulos que o OCR intercala entre PROFUNDIDADE e o seu valor.
_LABELS = ("DIRE", "INCLINA", "ELEVA", "DATA", "COORDENADA",
           "LOCALIDADE", "HORIZONTE", "FOLHA", "DESCRITO", "FURO")


def prof_value(md_text: str) -> str | None:
    """Texto do valor que segue o rótulo PROFUNDIDADE na página.

    O OCR ora deixa rótulo e valor na mesma linha (`PROFUNDIDADE 391.0'`),
    ora quebra em linhas separadas, ora empilha todos os rótulos antes dos
    valores (`PROFUNDIDADE / DIREÇÃO / 390.12 m / S24010'52"W`). Por isso
    pula linha que é só outro rótulo e procura a primeira que traga número."""
    lines = [ln.strip() for ln in md_text.split("\n")]
    for i, ln in enumerate(lines):
        up = ln.upper()
        if "PROFUNDIDADE" not in up or "RECUPERA" in up:
            continue
        # numa linha de tabela, o valor fica na sua própria célula: o resto
        # da linha traz DIREÇÃO/INCLINAÇÃO, cujo azimute (`N23001' E`) tem
        # apóstrofo e seria lido como pés.
        resto = ln[up.index("PROFUNDIDADE") + 12:]
        for cel in resto.split("|"):
            cel = cel.strip(" :")
            if re.search(r"\d", cel):
                return cel
        for nxt in lines[i + 1:i + 8]:
            nxt = nxt.strip(" |")
            if not nxt:
                continue
            if not re.search(r"\d", nxt):
                if any(lb in nxt.upper() for lb in _LABELS):
                    continue      # só outro rótulo empilhado; segue procurando
                return None
            return nxt
        return None
    return None


def _unit_of(txt: str) -> str | None:
    """Unidade declarada num trecho de texto, ou None."""
    if re.search(r"\(\s*m\s*\)|\d\s*m\b|metros", txt, re.IGNORECASE):
        return "metros"
    if re.search(_AP, txt) or re.search(r"\(?\s*[f1]t\b", txt, re.IGNORECASE):
        return "pés"
    if re.search(_AP_OCR, txt):
        return "pés"
    return None


def header_vote(md_text: str) -> str | None:
    """Unidade no *cabeçalho* das colunas de profundidade: `DE-A (m)`,
    `INTERVALOS (ft)`. Só essas colunas — nunca ELEVAÇÃO, que é sempre
    metros e envenenaria o voto."""
    m = re.search(r"(?:DE\s*-?\s*A|INTERVALOS?|PROF\w*)\s*\(\s*"
                  r"(m|ft|p[ée]s|metros)\s*\)", md_text, re.IGNORECASE)
    if not m:
        return None
    return "metros" if m.group(1).lower().startswith("m") else "pés"


def interval_vote(md_text: str) -> str | None:
    """Unidade colada nos próprios valores de intervalo (`238.65m-254.19m`,
    `0.0'- 2.0'`). Sinal só positivo: a *ausência* do marcador não conta,
    porque o OCR o perde em blocos inteiros."""
    # exige decimal: profundidade sempre vem com casa decimal (`783.0'`),
    # minuto de azimute nunca (`N 16º 21' W`) — senão a direção vira voto.
    met = len(re.findall(r"\d[.,]\d+\s*m\s*[-–]", md_text))
    pes = len(re.findall(r"\d[.,]\d+\s*['′´’]\s*[-–]", md_text))
    if met > pes:
        return "metros"
    if pes > met:
        return "pés"
    return None


def page_vote(md_text: str) -> str | None:
    """Unidade declarada na página, em ordem de confiança:

    1. marcador na PROFUNDIDADE do furo (âncora canônica);
    2. marcador no cabeçalho `DE-A (m)` / `INTERVALOS (ft)`;
    3. marcador colado nos valores de intervalo (`238.65m-254.19m`).

    Todos são evidência *positiva*. Sem nenhum, a página não vota e a
    unidade vem do furo."""
    v = prof_value(md_text)
    return (_unit_of(v) if v else None) or header_vote(md_text) \
        or interval_vote(md_text)


def pages_of(pg_raw) -> list[int]:
    """`12` → [12] | `1 A 3` → [1, 2, 3] (páginas consolidadas)."""
    nums = [int(n) for n in re.findall(r"\d+", str(pg_raw or ""))]
    if len(nums) >= 2 and nums[0] < nums[-1] <= nums[0] + 40:
        return list(range(nums[0], nums[-1] + 1))
    return nums


def furo_units(votes: dict[int, str], furo_pages: dict[str, set],
               fallback: str | None = None
               ) -> tuple[dict[str, dict[int, str]], list, list]:
    """Unidade de cada furo, **por página**.

    Três casos, decididos pelas PROFUNDIDADEs declaradas nas páginas do furo:

    1. Todas concordam → a mesma unidade em todas as páginas.
    2. Discordam com UMA troca (bloco → bloco) → mudança real: corta o furo
       no ponto da troca. É o caso `R-821` + `R-821 Prolongamento`, duas
       sondagens do mesmo buraco que a normalização de nome fundiu — a de
       1985 em pés, a de 1986 em metros.
    3. Discordam alternando (várias trocas) → provável ruído de OCR, não
       mudança: usa a moda e devolve o furo em `suspeitos` pra revisão.

    Retorna (unidade_por_furo_e_pagina, mudanças, suspeitos)."""
    out: dict[str, dict[int, str]] = {}
    mudancas: list = []
    suspeitos: list = []
    for furo, pgs in furo_pages.items():
        ordenadas = sorted(pgs)
        decl = [(p, votes[p]) for p in ordenadas if votes.get(p)]
        if not decl:
            continue
        seq = [u for _, u in decl]
        if len(set(seq)) == 1:
            out[furo] = dict.fromkeys(ordenadas, seq[0])
            continue

        trocas = sum(1 for a, b in zip(seq, seq[1:]) if a != b)
        if trocas == 1:
            antes, depois = seq[0], seq[-1]
            corte = max(p for p, u in decl if u == antes)
            out[furo] = {p: (antes if p <= corte else depois) for p in ordenadas}
            mudancas.append((furo, antes, corte, depois))
        else:
            cnt = Counter(seq).most_common()
            empate = len(cnt) > 1 and cnt[0][1] == cnt[1][1]
            unit = (fallback or cnt[0][0]) if empate else cnt[0][0]
            out[furo] = dict.fromkeys(ordenadas, unit)
            suspeitos.append((furo, dict(Counter(seq)), trocas, unit))
    return out, mudancas, suspeitos


def nearest_vote(votes: dict[int, str], pgs: list[int]) -> str | None:
    """Fallback para furo sem voto próprio: página decidida mais próxima."""
    decided = [p for p, v in votes.items() if v]
    if not decided or not pgs:
        return None
    return votes[min(decided, key=lambda p: abs(p - pgs[0]))]


# ──────────────────────────────────────────────────────────────────────
# Pipeline principal
# ──────────────────────────────────────────────────────────────────────

def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdfs", nargs="+", required=True)
    ap.add_argument("--skip", nargs="*", default=[],
                    help="Schemas a ignorar (ex: --skip survey)")
    ap.add_argument("--src", default=None,
                    help="Diretório de entrada (padrão: output/xlsx)")
    ap.add_argument("--out", default=None,
                    help="Diretório de saída (padrão: output/xlsx_pos)")
    ap.add_argument("--correcoes", default=None,
                    help="CSV pagina,furo_correto (correção manual de N-furo, aplicada antes de tudo)")
    args = ap.parse_args()
    skip = {s.lower() for s in args.skip}

    # Carrega correções manuais de N-furo: {pagina: furo_correto}
    correcoes: dict[int, str] = {}
    if args.correcoes:
        import csv as _csv
        with open(args.correcoes, encoding="utf-8") as cf:
            for row in _csv.DictReader(cf):
                try:
                    pg = int(row["pagina"])
                except (KeyError, ValueError):
                    continue
                sug = (row.get("correcao_sugerida") or "").strip()
                if sug and sug.lower() not in ("", "ok", "nan", "none", "null"):
                    correcoes[pg] = sug
        print(f"  {len(correcoes)} correções manuais de N-furo carregadas")

    global XLSX, OUT_DIR, LOG
    if args.src:
        XLSX = Path(args.src)
    if args.out:
        OUT_DIR = Path(args.out)
        LOG = OUT_DIR / "log_pos_processamento.md"

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    log_lines: list[str] = ["# Log pós-processamento\n"]

    for pdf in args.pdfs:
        pdf_dir = XLSX / pdf
        if not pdf_dir.is_dir():
            print(f"AVISO: {pdf_dir} não existe, pulando")
            continue
        out_pdf = OUT_DIR / pdf
        out_pdf.mkdir(exist_ok=True)

        # 0. Carrega markdown (pages.json) para detectar unidades por página
        md_by_page: dict[int, str] = {}
        md_path = MISTRAL / pdf / f"{pdf}.pages.json"
        if md_path.exists():
            import json as _json
            md_pages = _json.loads(md_path.read_text(encoding="utf-8"))
            for i, p in enumerate(md_pages, 1):
                md_by_page[i] = p.get("markdown", "")

        # 1. Carrega todos os xlsx do PDF (inclui survey.xlsx já consolidado)
        all_furos: set[str] = set()
        wbs: dict[str, tuple[openpyxl.Workbook, str]] = {}
        for f in sorted(pdf_dir.glob("*.xlsx")):
            if f.name.endswith("cost.xlsx") or f.name == f"{pdf}.xlsx":
                continue
            # `<pdf>.survey.xlsx` → schema "survey"
            if f.name[len(pdf) + 1:].split(".")[0].lower() in skip:
                print(f"  pulando {f.name} (--skip)")
                continue
            wb = openpyxl.load_workbook(f, data_only=False)
            wbs[f.name] = (wb, str(f))
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                furo_col = furo_col_of(header)
                if not furo_col or "pagina" not in header:
                    continue
                idx = header.index(furo_col)
                pg_idx = header.index("pagina")
                for row in ws.iter_rows(min_row=2):
                    # Correção manual de N-furo por página (antes de tudo)
                    pg_raw = row[pg_idx].value
                    for p in pages_of(pg_raw):
                        if p in correcoes:
                            row[idx].value = correcoes[p]
                    v = row[idx].value
                    if v and str(v).strip():
                        all_furos.add(str(v).strip())

        dom = dominant_prefix(all_furos)
        fmap = {}
        kept = []
        # Número de dígitos do padrão dominante (ex: R-4xx → 3 dígitos)
        canon_digits = None
        if dom:
            canon_nums = [len(re.search(r"\d+$", f).group(0)) for f in all_furos
                          if f.lower().startswith(dom) and re.search(r"\d+$", f)]
            if canon_nums:
                from collections import Counter as _C
                canon_digits = _C(canon_nums).most_common(1)[0][0]
        for f in sorted(all_furos):
            novo = normalize_furo(f, dom or "R")
            # Furo incompleto: prefixo dominante + número com menos dígitos que o padrão → null
            # (prefixos próprios como RB-, RA-, FRA- não são afetados)
            if canon_digits and dom:
                m_pref = re.match(rf"^{dom}[\s.\-=:]*(\d+)$", f, re.I)
                if m_pref and len(m_pref.group(1)) < canon_digits:
                    fmap[f] = None
                    continue
            if novo != f:
                fmap[f] = novo
            elif not re.match(r"^[A-Za-z]{1,4}-\d+$", f):
                kept.append(f)

        log_lines.append(f"## {pdf} — normalização de n-furo (prefixo dominante: `{dom}`)\n")
        if fmap:
            for k, v in sorted(fmap.items(), key=lambda x: str(x[0])):
                log_lines.append(f"- `{k}` → `{v}`")
        else:
            log_lines.append("- nenhum mapeamento necessário")
        if kept:
            log_lines.append("\nMantidos (sem número extraível):")
            log_lines.extend(f"- `{k}`" for k in kept)
        log_lines.append("")

        # 1b. Coordenadas S e W trocadas entre si numa folha.
        #
        # O mesmo furo aparece com `S=102.845.355 W=98.562.030` numa folha e o
        # inverso na outra: são os MESMOS números em colunas trocadas. Como o
        # agrupamento (3b) compara valor a valor, ele via dois registros
        # diferentes e não juntava — 19 furos do `881 - R1008` ficavam em duas
        # linhas por causa disso.
        #
        # Qual coluna é qual se decide pela estatística do próprio PDF: cada
        # família de coordenada (os 3 primeiros dígitos) aparece muito mais numa
        # coluna do que na outra (em Raposos, `102`/`103` é S e `98`/`99`/`100`
        # é W). Só troca quando as duas famílias apontam para o lado oposto —
        # nunca no caso ambíguo. Roda ANTES da moda do passo 2, senão as linhas
        # trocadas entram na votação.
        pre_changes: list[str] = []
        coord_fname = f"{pdf}.coordinate.xlsx"
        if coord_fname in wbs:
            ws = wbs[coord_fname][0].worksheets[0]
            header = [str(c.value).strip() if c.value else "" for c in ws[1]]
            h = {n.lower(): i for i, n in enumerate(header) if n}
            if "coordenada_s" in h and "coordenada_w" in h:
                fam = lambda v: re.sub(r"\D", "", str(v or ""))[:3]
                cs, cw = Counter(), Counter()
                for row in ws.iter_rows(min_row=2):
                    a, b = fam(row[h["coordenada_s"]].value), fam(row[h["coordenada_w"]].value)
                    if a and b:
                        cs[a] += 1
                        cw[b] += 1
                score = {f: cs[f] - cw[f] for f in set(cs) | set(cw)}
                # o log so e montado no passo 3; guarda aqui e junta depois
                trocadas = 0
                for row in ws.iter_rows(min_row=2):
                    ca, cb = row[h["coordenada_s"]], row[h["coordenada_w"]]
                    a, b = fam(ca.value), fam(cb.value)
                    if not (a and b) or a == b:
                        continue
                    if score.get(a, 0) < 0 < score.get(b, 0):
                        ca.value, cb.value = cb.value, ca.value
                        trocadas += 1
                        pre_changes.append(f"- `{coord_fname}` pág {row[h['pagina']].value}: "
                                       f"coordenada_s e coordenada_w trocadas entre si "
                                       f"(`{ca.value}` / `{cb.value}`)")
                if trocadas:
                    print(f"  {coord_fname}: {trocadas} linhas com S/W trocados, corrigidas")

        # 2. Moda de coordenadas por furo canônico (de coordinate.xlsx)
        coord_wb = None
        for fname, (wb, _) in wbs.items():
            if fname.endswith(".coordinate.xlsx"):
                coord_wb = wb
                break
        moda: dict[str, dict[str, tuple[str, int]]] = defaultdict(dict)
        if coord_wb:
            ws = coord_wb.worksheets[0]
            header = [c.value for c in ws[1]]
            h = {name: i for i, name in enumerate(header) if name}
            fc = furo_col_of(header)
            rows_by_furo: dict[str, list[list]] = defaultdict(list)
            for row in ws.iter_rows(min_row=2):
                furo = row[h[fc]].value if fc else None
                if not furo:
                    continue
                furo = str(furo).strip()
                cfuro = fmap.get(furo, furo)
                if cfuro is None:
                    continue  # furo incompleto → null, não participa da moda
                rows_by_furo[cfuro].append(row)
            for furo, rows in rows_by_furo.items():
                for field in ("coordenada_s", "coordenada_w", "elevacao"):
                    vals = [str(r[h[field]].value).strip() for r in rows
                            if r[h[field]].value is not None and str(r[h[field]].value).strip()]
                    if not vals:
                        continue
                    cnt = Counter(num_raw(v) for v in vals)
                    top, top_n = cnt.most_common(1)[0]
                    if top_n == 1 or len(cnt) > 1 and cnt.most_common(2)[1][1] == top_n:
                        continue
                    repr_val = max((v for v in vals if num_raw(v) == top), key=len)
                    moda[furo][field] = (repr_val, top_n)

        # 3. Aplicar correções + salvar cópias
        changes: list[str] = list(pre_changes)
        rumo_diag: list[str] = []
        for fname, (wb, src) in sorted(wbs.items()):
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                h = {name: i for i, name in enumerate(header) if name}
                has_furo = furo_col_of(header) is not None
                for row in ws.iter_rows(min_row=2):
                    if has_furo:
                        furo_cell_idx = h[furo_col_of(header)]
                        cell = row[furo_cell_idx]
                        old = str(cell.value).strip() if cell.value is not None else ""
                        if old in fmap:
                            cell.value = fmap[old]
                            changes.append(f"- `{fname}` {ws.title} L{cell.row}: {furo_col_of(header)} `{old}` → `{cell.value}`")

                    for field in ("coordenada_s", "coordenada_w", "elevacao"):
                        if field not in h:
                            continue
                        cell = row[h[field]]
                        fc = furo_col_of(header)
                        furo = str(row[h[fc]].value).strip() if fc and has_furo and row[h[fc]].value else ""
                        cfuro = fmap.get(furo, furo)
                        old = str(cell.value).strip() if cell.value is not None else ""
                        if not old:
                            continue

                        # Outlier vs moda do cluster
                        if cfuro in moda and field in moda[cfuro]:
                            mval, mcnt = moda[cfuro][field]
                            if num_raw(old) != num_raw(mval):
                                new = format_elev(mval) if field == "elevacao" else coord_to_decimal(mval)
                                cell.value = new
                                changes.append(f"- `{fname}` {ws.title} L{cell.row} pág {row[h['pagina']].value}: {field} `{old}` → `{new}` (moda do cluster, {mcnt}x)")
                                continue

                        # Formato: coordenadas ponto-milhar → decimal; elevação 3 casas
                        if field == "elevacao":
                            new = format_elev(old)
                            igual = new == cell.value      # compara número com número
                        else:
                            new = coord_to_decimal(old)
                            igual = new == old
                        if not igual:
                            cell.value = new
                            changes.append(f"- `{fname}` {ws.title} L{cell.row} pág {row[h['pagina']].value}: {field} `{old}` → `{new}` (formato)")

                        # Flag unidade no título da coluna (uma vez por aba)
                        if ws.title not in globals().get("_unit_flagged", set()):
                            if "pagina" in h:
                                pass  # flag logic here if needed

            wb.save(out_pdf / fname)

        # 3a. Profundidade do collar convertida pés→metros pelo modelo.
        #
        # O collar.md dizia "Profundidade Final de furo em metros" e o modelo
        # obedecia às vezes: `PROFUNDIDADE 50.0' (ft)` virava 15.24. O número
        # passava a mentir junto com a unidade_profundidade (que diz "pés",
        # porque vem da PROFUNDIDADE da página). Onde o valor bate com
        # PROFUNDIDADE × 0,3048, restaura o número escrito no documento.
        # Roda antes do 3b, enquanto cada linha ainda é uma página só.
        collar_fname = f"{pdf}.collar.xlsx"
        if collar_fname in wbs and md_by_page:
            ws = wbs[collar_fname][0].worksheets[0]
            header = [str(c.value).strip() if c.value else "" for c in ws[1]]
            h = {n.lower(): i for i, n in enumerate(header) if n}
            # Segunda referência, para quando o OCR não leu o número do
            # PROFUNDIDADE: o fundo do survey do mesmo furo (R-274 do
            # `R_204_298`: survey 62, collar 18.8976 = 62 × 0,3048).
            fundo_survey: dict[str, float] = {}
            sv_fname = f"{pdf}.survey.xlsx"
            if sv_fname in wbs:
                sws = wbs[sv_fname][0].worksheets[0]
                sh = [str(c.value).strip().lower() if c.value else "" for c in sws[1]]
                if "bhid" in sh and "depth" in sh:
                    for r in sws.iter_rows(min_row=2):
                        b, dp = r[sh.index("bhid")].value, r[sh.index("depth")].value
                        if b and isinstance(dp, (int, float)):
                            k = str(b).strip().upper()
                            fundo_survey[k] = max(fundo_survey.get(k, 0), dp)
            if "profundidade" in h and "pagina" in h:
                nf = h.get("nome_do_furo")
                for row in ws.iter_rows(min_row=2):
                    cell = row[h["profundidade"]]
                    val = cell.value
                    pg = _pag1(row[h["pagina"]].value)
                    if not isinstance(val, (int, float)) or pg is None:
                        continue
                    txt = prof_value(md_by_page.get(pg, "")) or ""
                    m = re.search(r"\d+(?:[.,]\d+)?", txt)
                    if m:
                        doc = float(m.group().replace(",", "."))
                    else:
                        furo = str(row[nf].value or "").strip().upper() if nf is not None else ""
                        doc = fundo_survey.get(furo)
                        if not doc:
                            continue
                        doc = float(doc)
                        txt = f"fundo do survey {doc:g}"
                    if doc > 0 and abs(val - doc) > 0.01 and abs(val - doc * 0.3048) < 0.02:
                        cell.value = int(doc) if doc.is_integer() else doc
                        changes.append(f"- `{collar_fname}` pág {pg}: Profundidade `{val}` → "
                                       f"`{cell.value}` (estava convertida para metros; "
                                       f"documento: `{txt.strip()}`)")

        # 3b. Agrupamento por furo — o coordinate manda, o collar espelha.
        #
        # collar e coordinate leem o MESMO cabeçalho, então são um registro por
        # furo, não por página. A extração roda página a página, então um furo de
        # 6 folhas sai com 6 registros — ora idênticos (o cabeçalho se repete em
        # toda folha), ora só o primeiro preenchido e os demais em branco.
        #
        # Agrupa o que é o mesmo furo em páginas contíguas e compatível campo a
        # campo. O coordinate decide porque tem 3 campos e agrupa bem; o collar
        # tem 13 e travaria em qualquer ruído de OCR — ele herda o agrupamento e
        # resolve os campos próprios pela moda.
        #
        # Contiguidade é obrigatória: sem ela o R-809 do `826 - 880`, que aparece
        # nas páginas 1-5 e de novo nas 418-421 com os mesmos valores, virava uma
        # linha só, `1 A 421`.
        grupos: list = []
        coord_fname = f"{pdf}.coordinate.xlsx"
        if coord_fname in wbs:
            ws = wbs[coord_fname][0].worksheets[0]
            header, rows = _linhas(ws)
            NF = next((c for c in header if c.lower() == "nome_do_furo"), None)
            PG = next((c for c in header if c.lower() == "pagina"), None)
            if NF and PG:
                campos = [c for c in header
                          if c and c.lower() not in ("arquivo", "pagina") and c.lower() not in _DESCRITIVOS and c != NF]
                por_furo: dict = defaultdict(dict)
                for r in rows:
                    n, pg = r.get(NF), _pag1(r.get(PG))
                    if n and pg is not None:
                        por_furo[str(n).strip()].setdefault(pg, r)

                for n, porpag in por_furo.items():
                    for bloco in _blocos(porpag.keys()):
                        seq = [(x, porpag[x]) for x in bloco]
                        atual, ps = [seq[0][1]], [seq[0][0]]
                        for pg, r in seq[1:]:
                            acc = {c: next((x.get(c) for x in atual
                                            if not _vazio(x.get(c))), None)
                                   for c in campos}
                            ok, motivo = _compat(acc, r, campos)
                            if ok:
                                atual.append(r)
                                ps.append(pg)
                            else:
                                changes.append(
                                    f"- `{coord_fname}` {n} pág {_rotulo(ps)}→{pg}: "
                                    f"não agrupou — {motivo}")
                                grupos.append((n, atual, ps))
                                atual, ps = [r], [pg]
                        grupos.append((n, atual, ps))

                grupos.sort(key=lambda g: min(g[2]))
                saida = []
                for n, g, ps in grupos:
                    linha = {"arquivo": g[0].get("arquivo", pdf), PG: _rotulo(ps), NF: n}
                    for c in campos:
                        linha[c] = next((x.get(c) for x in g
                                         if not _vazio(x.get(c))), None)
                    for c in header:          # descritivos: não agrupam, mas saem por moda
                        if c and c.lower() in _DESCRITIVOS:
                            linha[c] = _moda([x.get(c) for x in g])
                    saida.append(linha)
                _reescrever(ws, header, saida)
                coord_ws, coord_header, coord_saida, coord_PG = ws, header, saida, PG
                changes.append(f"- `{coord_fname}`: {len(rows)} → {len(saida)} linhas "
                               f"(uma por furo, páginas contíguas)")

        # espelho no collar: mesmas linhas, mesmos intervalos de página
        collar_fname = f"{pdf}.collar.xlsx"
        if grupos and collar_fname in wbs:
            ws = wbs[collar_fname][0].worksheets[0]
            header, rows = _linhas(ws)
            NF = next((c for c in header if c.lower() == "nome_do_furo"), None)
            PG = next((c for c in header if c.lower() == "pagina"), None)
            if NF and PG:
                campos = [c for c in header
                          if c and c.lower() not in ("arquivo", "pagina") and c.lower() not in _DESCRITIVOS and c != NF]
                faixas = [(n, set(range(min(ps), max(ps) + 1)), _rotulo(ps))
                          for n, _, ps in grupos]
                baldes: dict = defaultdict(list)
                soltas = []
                for r in rows:
                    n, pg = str(r.get(NF) or "").strip(), _pag1(r.get(PG))
                    k = next((idx for idx, (gn, gp, _) in enumerate(faixas)
                              if gn == n and pg in gp), None)
                    (baldes[k] if k is not None else soltas).append(r)

                # Folha que o coordinate perdeu: o modelo devolveu um registro
                # vazio ({}) numa folha de cabeçalho em branco, mas o collar leu o
                # nome do furo (R-219 do `R_204_298`: pág 153 no coordinate, 153 e
                # 154 no collar). Se há grupo do MESMO furo em página vizinha, a
                # folha entra nele e o intervalo se estende nos dois arquivos.
                # Só o intervalo muda no coordinate — nenhum valor é inventado.
                ainda_soltas = []
                for r in soltas:
                    n, pg = str(r.get(NF) or "").strip(), _pag1(r.get(PG))
                    k = next((idx for idx, (gn, gp, _) in enumerate(faixas)
                              if pg is not None and gn == n
                              and min(gp) - 2 <= pg <= max(gp) + 2), None)
                    if k is None:
                        ainda_soltas.append(r)
                        continue
                    gn, gp, _ = faixas[k]
                    gp = gp | set(range(min(min(gp), pg), max(max(gp), pg) + 1))
                    faixas[k] = (gn, gp, _rotulo(gp))
                    baldes[k].append(r)
                    coord_saida[k][coord_PG] = faixas[k][2]
                    changes.append(f"- `{collar_fname}` {n} pág {pg}: folha sem registro no "
                                   f"coordinate, juntada ao grupo vizinho → {faixas[k][2]}")
                if len(ainda_soltas) != len(soltas):
                    _reescrever(coord_ws, coord_header, coord_saida)
                soltas = ainda_soltas

                saida = []
                for idx, (n, _, rot) in enumerate(faixas):
                    g = baldes.get(idx)
                    if not g:
                        continue
                    linha = {"arquivo": g[0].get("arquivo", pdf), PG: rot, NF: n}
                    for c in campos:
                        vals = [x.get(c) for x in g if not _vazio(x.get(c))]
                        if not vals:
                            linha[c] = None
                            continue
                        cnt = Counter(str(x).strip() for x in vals)
                        if len(cnt) > 1:
                            det = ", ".join(f"`{k}`x{q}" for k, q in cnt.most_common())
                            changes.append(f"- `{collar_fname}` {n} pág {rot} `{c}`: {det}")
                        topo = cnt.most_common(1)[0][0]
                        linha[c] = next(x for x in vals if str(x).strip() == topo)
                    for c in header:          # descritivos: não agrupam, mas saem por moda
                        if c and c.lower() in _DESCRITIVOS:
                            linha[c] = _moda([x.get(c) for x in g])
                    saida.append(linha)
                saida.extend(soltas)
                _reescrever(ws, header, saida)
                changes.append(f"- `{collar_fname}`: {len(rows)} → {len(saida)} linhas "
                               f"(espelhado no coordinate; {len(soltas)} sem grupo)")

        # 4. Elevação ausente → 9999 (sentinela)
        for fname, (wb, _) in wbs.items():
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                if "elevacao" in header:
                    h = {n: i for i, n in enumerate(header) if n}
                    for row in ws.iter_rows(min_row=2):
                        cell = row[h["elevacao"]]
                        if cell.value is None or str(cell.value).strip() == "":
                            cell.value = 9999
                            changes.append(f"- `{fname}` {ws.title} L{row}: elevacao VAZIA → 9999 (sentinela)")

            wb.save(out_pdf / fname)

        # 5. Unidade (pés/metros): PROFUNDIDADE da página → moda por furo → PDF

        # 5a. Unidade declarada na PROFUNDIDADE de cada página
        votes = {pg: page_vote(md) for pg, md in md_by_page.items()}
        decl = Counter(v for v in votes.values() if v)
        pdf_unit = decl.most_common(1)[0][0] if decl else None

        # 5b. Páginas de cada furo (união de todas as abas, furo já canônico)
        furo_pages: dict[str, set] = defaultdict(set)
        for fname, (wb, _) in wbs.items():
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                h = {n: i for i, n in enumerate(header) if n}
                fc = furo_col_of(header)
                if not fc or "pagina" not in h:
                    continue
                for row in ws.iter_rows(min_row=2):
                    furo = row[h[fc]].value
                    if not furo or not str(furo).strip():
                        continue
                    furo_pages[str(furo).strip()].update(pages_of(row[h["pagina"]].value))

        funits, mudancas, suspeitos = furo_units(votes, furo_pages, fallback=pdf_unit)

        sem_decl = sorted(set(furo_pages) - set(funits))
        resumo = Counter(u for m in funits.values() for u in set(m.values()))
        log_lines.append(f"## {pdf} — unidade\n")
        log_lines.append(f"- páginas com PROFUNDIDADE declarada: "
                         f"{sum(decl.values())}/{len(votes)} ({dict(decl)})")
        log_lines.append(f"- unidade dominante do PDF: **{pdf_unit or 'INDEFINIDA'}**")
        log_lines.append(f"- furos decididos pela própria PROFUNDIDADE: {len(funits)} {dict(resumo)}")

        if mudancas:
            log_lines.append(f"\n### Furos que MUDAM de unidade no meio ({len(mudancas)})")
            log_lines.append("Uma única troca bloco→bloco: são duas sondagens do mesmo "
                             "buraco (furo + prolongamento) que a normalização de nome fundiu.\n")
            for furo, antes, corte, depois in sorted(mudancas):
                pgs = sorted(furo_pages[furo])
                log_lines.append(f"- `{furo}`: **{antes}** até a pág {corte}, "
                                 f"**{depois}** da pág {corte + 1} em diante "
                                 f"(páginas {pgs[0]}-{pgs[-1]})")
        if suspeitos:
            log_lines.append(f"\n### Furos com unidade ALTERNANDO — revisar ({len(suspeitos)})")
            for furo, cnt, trocas, unit in sorted(suspeitos):
                log_lines.append(f"- `{furo}`: {cnt}, {trocas} trocas → aplicado **{unit}** (moda)")

        if sem_decl:
            log_lines.append(f"\n- furos sem PROFUNDIDADE legível ({len(sem_decl)}) "
                             f"— herdam da página mais próxima, senão do PDF:")
            for furo in sem_decl:
                herda = nearest_vote(votes, sorted(furo_pages[furo])) or pdf_unit
                log_lines.append(f"  - `{furo}` → {herda or 'INDEFINIDO'}")
        log_lines.append("")

        # 5c. Aplica: coluna `unidade_<campo>` logo APÓS a coluna do valor
        for fname, (wb, _) in wbs.items():
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                h = {n: i for i, n in enumerate(header) if n}
                fc = furo_col_of(header)
                numeric_cols = [c for c in h
                                if c.lower() in DEPTH_FIELDS + ELEV_FIELDS]
                for col in numeric_cols:
                    unit_col_name = f"unidade_{col.lower()}"
                    if unit_col_name in h:
                        continue
                    # insert_cols é 1-based e h é 0-based: +2 põe a coluna DEPOIS
                    ws.insert_cols(h[col] + 2)
                    ws.cell(row=1, column=h[col] + 2).value = unit_col_name
                    header = [c.value for c in ws[1]]
                    h = {n: i for i, n in enumerate(header) if n}

                    for row in ws.iter_rows(min_row=2):
                        val = row[h[col]].value
                        if val is None or str(val).strip() == "":
                            continue                      # sem valor → sem unidade
                        if col.lower() in ELEV_FIELDS:
                            if str(val).strip() != "9999":   # sentinela de ausente
                                row[h[unit_col_name]].value = "metros"
                            continue
                        furo = row[h[fc]].value if fc else None
                        furo = str(furo).strip() if furo else ""
                        pgs = pages_of(row[h["pagina"]].value) if "pagina" in h else []
                        unit = None
                        por_pagina = funits.get(furo)
                        if por_pagina:
                            # furo que muda de unidade: vale a página desta linha
                            unit = next((por_pagina[p] for p in pgs if p in por_pagina), None)
                            if not unit:
                                unit = Counter(por_pagina.values()).most_common(1)[0][0]
                        if not unit:      # furo sem PROFUNDIDADE → vizinhança, senão PDF
                            unit = nearest_vote(
                                votes, sorted(furo_pages.get(furo, set())) or pgs) or pdf_unit
                        if unit:                          # sem evidência → deixa vazio
                            row[h[unit_col_name]].value = unit
                    changes.append(f"- `{fname}` {ws.title}: criada coluna `{unit_col_name}`")

            wb.save(out_pdf / fname)

        # Passo C: a boca do furo (depth=0) sai vazia porque a extração lê
        # página a página — o cabeçalho com DIREÇÃO/INCLINAÇÃO está numa folha
        # e a tabela de leituras noutra (R-643: cabeçalho na pág 4-7, boca
        # gravada na 5, leituras na 7). O collar do MESMO furo já foi
        # consolidado numa linha pelo 3b, e a direção do cabeçalho é, por
        # definição, a direção na boca. Copia o valor COMO ESTÁ (sem converter
        # `horizontal` em 0 — converter seria interpretar) e registra a fonte.
        cab: dict[str, tuple] = {}
        cw = wbs.get(f"{pdf}.collar.xlsx")
        if cw:
            cws = cw[0].worksheets[0]
            ch = {str(c.value).strip().lower(): i for i, c in enumerate(cws[1]) if c.value}
            if "nome_do_furo" in ch:
                for r in cws.iter_rows(min_row=2):
                    nm = str(r[ch["nome_do_furo"]].value or "").strip().upper()
                    if nm:
                        cab[nm] = (r[ch["direcao"]].value if "direcao" in ch else None,
                                   r[ch["inclinacao"]].value if "inclinacao" in ch else None)

        # Votos de letra cardeal por furo: as leituras já válidas do survey mais
        # a DIREÇÃO do cabeçalho (collar). É o que decide a letra trocada e a
        # letra lida como dígito, sem mapa de substituição.
        votos: dict[str, tuple] = {}
        sv = wbs.get(f"{pdf}.survey.xlsx")
        if sv:
            sws = sv[0].worksheets[0]
            sh = {str(c.value).strip().lower(): i for i, c in enumerate(sws[1]) if c.value}
            if "bhid" in sh and "rumo_verdadeiro" in sh:
                por_furo: dict[str, list] = {}
                for r in sws.iter_rows(min_row=2):
                    fu = str(r[sh["bhid"]].value or "").strip().upper()
                    if fu:
                        por_furo.setdefault(fu, []).append(r[sh["rumo_verdadeiro"]].value)
                for fu, vals in por_furo.items():
                    d_cab = cab.get(fu, (None, None))[0]
                    votos[fu] = rumo_votos(vals + ([d_cab] if d_cab else []))

        # Inclinação correta por página, só onde o marcador de grau veio
        # corrompido no OCR (ver inclinacao_do_md)
        inc_md = {pg: inclinacao_do_md(md) for pg, md in md_by_page.items()}

        # 6. Normalizar rumo_verdadeiro (survey)
        for fname, (wb, _) in wbs.items():
            for ws in wb.worksheets:
                header = [c.value for c in ws[1]]
                if "rumo_verdadeiro" not in header:
                    continue
                h = {n: i for i, n in enumerate(header) if n}
                for row in ws.iter_rows(min_row=2):
                    cell = row[h["rumo_verdadeiro"]]
                    # passo C: boca do furo vazia ← cabeçalho do mesmo furo
                    fc0 = furo_col_of(header)
                    dep = row[h["depth"]].value if "depth" in h else None
                    if fc0 and dep is not None and str(dep).strip() in ("0", "0.0"):
                        nm = str(row[h[fc0]].value or "").strip().upper()
                        d_cab, i_cab = cab.get(nm, (None, None))
                        pg0 = row[h["pagina"]].value if "pagina" in h else ""
                        # O cabeçalho é fonte CANDIDATA, não autorização para
                        # copiar qualquer DIREÇÃO: o R-646 tem `DIREÇÃO B` (a
                        # direção não saiu no OCR, sobrou uma letra solta) e
                        # copiar isso põe ruído na boca como se fosse dado.
                        serve = (not _vazio(d_cab)
                                 and rumo_motivo(d_cab) not in ("sem número",
                                                                "sem letra cardeal"))
                        if _vazio(cell.value) and serve:
                            cell.value = d_cab
                            changes.append(f"- `{fname}` pág {pg0} {nm}: boca do furo "
                                           f"rumo_verdadeiro ← `{d_cab}` (cabeçalho do furo)")
                        elif _vazio(cell.value) and not _vazio(d_cab):
                            rumo_diag.append(f"- `{fname}` pág {pg0} {nm}: boca do furo vazia "
                                             f"e o cabeçalho traz `{d_cab}`, que não é um rumo "
                                             f"— fica vazio, revisar no PDF")
                        ic = row[h["inclinacao"]] if "inclinacao" in h else None
                        if ic is not None and _vazio(ic.value) and not _vazio(i_cab):
                            ic.value = i_cab
                            changes.append(f"- `{fname}` pág {pg0} {nm}: boca do furo "
                                           f"inclinacao ← `{i_cab}` (cabeçalho do furo)")
                        if _vazio(cell.value) and _vazio(d_cab):
                            rumo_diag.append(f"- `{fname}` pág {pg0} {nm}: boca do furo sem "
                                             f"rumo e o cabeçalho também não tem — revisar no PDF")
                    # passo D: inclinação cujo separador de grau o OCR
                    # corrompeu, recuperada do markdown pela chave
                    # página + profundidade
                    ic2 = row[h["inclinacao"]] if "inclinacao" in h else None
                    pgi = row[h["pagina"]].value if "pagina" in h else None
                    if ic2 is not None and dep is not None:
                        try:
                            atual = float(str(ic2.value).replace(",", "."))
                            certo = inc_md.get(int(pgi), {}).get(round(float(dep), 2))
                        except (TypeError, ValueError):
                            certo = None
                        if certo is not None and abs(atual - certo) >= 0.01:
                            nmi = str(row[h[fc0]].value or "") if fc0 else ""
                            changes.append(f"- `{fname}` pág {pgi} {nmi}: inclinacao "
                                           f"`{ic2.value}` → `{round(certo, 4)}` — "
                                           f"separador de grau corrompido no OCR")
                            ic2.value = round(certo, 4)
                    if cell.value is None:
                        continue
                    old = str(cell.value).strip()
                    novo = normalize_rumo(old)
                    if novo != old:
                        cell.value = novo
                        changes.append(f"- `{fname}` {ws.title} L{row}: rumo_verdadeiro `{old}` → `{novo}`")
                    mot = rumo_motivo(cell.value)
                    fc = furo_col_of(header)
                    furo = row[h[fc]].value if fc else ""
                    pg = row[h["pagina"]].value if "pagina" in h else ""
                    # Regras de rumo, da mais segura para a menos (cada uma só
                    # age se o resultado passar na validação geométrica):
                    #   1. separador de grau perdido — a posição do corte é única
                    #   2. letra cardeal trocada — maioria das leituras do furo
                    #   3. letra cardeal lida como dígito — idem, com o grau
                    #      tendo de bater; nunca quando o grau já é válido
                    ini, fim = votos.get(str(furo).upper(), (Counter(), Counter()))
                    for _ in range(2):      # grau e letra podem coexistir
                        if not mot or mot == "vazio":
                            break
                        antes = str(cell.value)
                        for regra in (rumo_grau_zero,
                                      lambda x: rumo_letra(x, ini, fim),
                                      lambda x: rumo_inicial(x, _maioria(ini)),
                                      lambda x: rumo_final(x, _maioria(fim))):
                            novo_v, por = regra(antes)
                            if novo_v and not rumo_motivo(novo_v):
                                cell.value = novo_v
                                mot = rumo_motivo(novo_v)
                                changes.append(f"- `{fname}` pág {pg} {furo}: rumo "
                                               f"`{antes}` → `{novo_v}` — {por}")
                                break
                        else:
                            mot = f"{mot}; nenhuma regra resolve"
                            break
                    # formato canônico, por último: age sobre o valor já
                    # corrigido pelas regras acima
                    fmt = rumo_formata(cell.value)
                    if fmt:
                        changes.append(f"- `{fname}` pág {pg} {furo}: formato "
                                       f"`{cell.value}` → `{fmt}`")
                        cell.value = fmt
                    # passo A: o que sobrou reprovado fica só registrado
                    if mot:
                        rumo_diag.append(f"- `{fname}` pág {pg} {furo}: rumo "
                                         f"`{cell.value}` — {mot}")

            wb.save(out_pdf / fname)

        if rumo_diag:
            log_lines.append(f"\n## {pdf} — rumo: {len(rumo_diag)} linhas "
                             f"reprovadas na geometria (passo A: só diagnóstico)\n")
            log_lines += rumo_diag
            print(f"  rumo: {len(rumo_diag)} linhas reprovadas na geometria")

        if changes:
            log_lines.append(f"## {pdf} — mudanças aplicadas ({len(changes)})\n")
            log_lines.extend(changes)
            log_lines.append("")
        print(f"{pdf}: {len(changes)} mudanças")

    LOG.write_text("\n".join(log_lines), encoding="utf-8")
    print(f"Log salvo: {LOG}")


if __name__ == "__main__":
    import argparse
    main()