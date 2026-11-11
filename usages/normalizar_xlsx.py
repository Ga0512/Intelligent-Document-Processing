"""Normaliza dados nos XLSX consolidados.

Regras:
  1. Texto → lowercase
  2. Data → dd/mm/aaaa (troca "." por "/", completa ano 2→4 digitos)
  3. Coordenada → texto com separador de milhar (ex: "106532968" → "106.532.968")
  4. Furo → padrao "r-numero" (ex: "R-748" → "r-748")

Uso:
    python usages/normalizar_xlsx.py                          # todos
    python usages/normalizar_xlsx.py output/xlsx/FPM/FPM.xlsx # um
"""

import re
import sys
from pathlib import Path

import openpyxl

_COL_COORD = {"coordenada_s", "coordenada_w"}
_COL_FURO = {"nome_do_furo"}
_COL_DATA = {"data_inicio", "data_termino", "data_descricao"}
# Colunas numericas: string que E um numero vira numero (o resto fica texto).
# `de`/`inclinacao`/`s1` carregam texto de verdade ("horizontal", "bif", "boca"),
# entao a conversao e por valor, nunca por coluna.
_COL_NUM = {"elevacao", "profundidade", "de", "ate", "depth",
            "intervalo_inicio", "intervalo_fim", "inicio", "fim",
            "teor_au", "teor_as2o3", "teor_s", "percentual_recuperado",
            "compr_teste", "compr_amostra", "inclinacao", "s1", "s2"}


def _is_text(val) -> bool:
    return isinstance(val, str)


def _is_date(val: str) -> bool:
    return bool(re.match(r"^\d{1,2}[./\-]\d{1,2}[./\-]\d{2,4}$", val.strip()))


def _lowercase(val: str) -> str:
    return val.lower()


def _normalizar_data(val: str) -> str:
    v = val.strip().replace("-", "/").replace(".", "/")
    parts = v.split("/")
    if len(parts) != 3:
        return v
    d, m, a = parts
    d = d.zfill(2)
    m = m.zfill(2)
    if len(a) == 2:
        a = "19" + a if int(a) >= 30 else "20" + a
    elif len(a) == 3:
        a = "1" + a  # "971" → "1971"
    return f"{d}/{m}/{a}"


def _extrair_digitos(val) -> str:
    """Extrai digitos de string ou numero."""
    if isinstance(val, (int, float)):
        return str(int(val))
    return re.sub(r"[^\d]", "", str(val))


def _normalizar_coordenada(val) -> str:
    digits = _extrair_digitos(val)
    if not digits:
        return str(val)
    return ".".join(reversed(
        [digits[max(0, i - 3):i]
         for i in range(len(digits), 0, -3)]
    ))


def _to_number(val):
    """Converte para numero se a string for um numero; senao devolve como veio.

    Aceita virgula decimal (`0,00`, `-90,0000`) e milhar com ponto quando ha
    virgula decimal (`1.234,56`). `24.363` e decimal, nao milhar — e como a
    elevacao aparece no documento (`24.363 m`)."""
    if isinstance(val, (int, float)):
        return val
    s = str(val).strip()
    if not s:
        return val
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        f = float(s)
    except ValueError:
        return val
    return int(f) if f.is_integer() and "." not in s else f


_ELEV_LIMITE = 10_000


def _normalizar_elevacao(val):
    """Devolve o ponto decimal que a extracao perdeu na elevacao.

    O modelo alterna entre ler `24.363 m` como decimal e como separador de
    milhar, NA MESMA extracao: o R-833 sai `24.462` em cinco folhas e
    `24462.0` em quatro. Nao e o OCR nem este normalizador que criam o erro —
    ele chega pronto da extracao, e por isso `_to_number` (que ja trata
    `24.363` como decimal) nao o alcanca.

    A consequencia nao era so o valor errado: o passo 3b do pos_processamento
    agrupa as folhas do furo pela regra "valores diferentes nao juntam", e
    `22.771` contra `22771` partia o furo em varias linhas. O R-823 ficou com
    5 linhas de coordenada e sem posicao no desenho da trajetoria por causa
    disso.

    Limite 10000, medido no corpus: das 2400 elevacoes, 2356 estao abaixo de
    1000 e 38 passam de 10000 — e as 38, divididas por 1000, caem em valor
    plausivel (de 20.771 a 753.455). A prova esta no proprio dado: o
    `-37931` vira `-37.931`, que ja existe em outra folha do mesmo furo.
    Nada legitimo cai entre 10000 e o maximo observado, e a sentinela 9999
    de elevacao ausente fica abaixo do limite, intocada.
    """
    if isinstance(val, str):
        n = _to_number(val)
        if isinstance(n, str):
            return val
    else:
        n = val
    if not isinstance(n, (int, float)) or abs(n) < _ELEV_LIMITE:
        return n
    return round(n / 1000, 3)


def _normalizar_furo(val: str) -> str:
    """Normaliza nome do furo: prefixo maiusculo, traco, numero.

    Ex: r-723 → R-723, fpm-07 → FPM-07, 12968 → R-12968
    """
    v = str(val).strip()
    m = re.match(r"^([a-zA-Z]+)[\s.\-_]*(\d+)$", v)
    if m:
        return m.group(1).upper() + "-" + m.group(2)
    m = re.match(r"^(\d+)$", v)
    if m:
        return "R-" + m.group(1)
    return v.lower()


def normalizar(xlsx_path: Path):
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active

    # Read headers
    headers = [str(c).strip().lower() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]

    changes = 0
    for row in ws.iter_rows(min_row=2, values_only=False):
        for cell in row:
            val = cell.value
            if val is None:
                continue
            if isinstance(val, str) and val.strip().lower() in ("null", "none"):
                cell.value = None
                changes += 1
                continue
            col_idx = cell.column - 1
            if col_idx >= len(headers):
                continue
            col_name = headers[col_idx]

            novo = str(val)

            # Texto → lowercase (se nao estiver ja normalizado)
            if isinstance(val, str) and val != val.lower():
                novo = _lowercase(novo)

            # Data
            if col_name in _COL_DATA and _is_date(str(val)):
                novo = _normalizar_data(str(val))

            # Coordenada
            if col_name in _COL_COORD:
                novo = _normalizar_coordenada(val)

            # Furo
            if col_name in _COL_FURO:
                novo = _normalizar_furo(val)

            # Numerico: texto que e numero vira numero (alinha a direita no Excel)
            if col_name in _COL_NUM:
                num = (_normalizar_elevacao(val) if col_name == "elevacao"
                       else _to_number(val))
                if not isinstance(num, str):
                    if num != val or isinstance(val, str):
                        cell.value = num
                        changes += 1
                    continue

            if novo != str(val):
                cell.value = novo
                changes += 1

    if changes:
        wb.save(xlsx_path)
    wb.close()
    return changes


def _process_all():
    src = Path("output/xlsx")
    total = 0
    for folder in sorted(src.iterdir()):
        if not folder.is_dir():
            continue
        for xlsx in sorted(folder.glob("*.xlsx")):
            changes = normalizar(xlsx)
            if changes:
                print(f"  {xlsx.parent.name}/{xlsx.name}: {changes} celulas")
                total += changes
    print(f"\nTotal: {total} celulas normalizadas")
    return total


def main():
    if len(sys.argv) > 1:
        path = Path(sys.argv[1])
        if path.is_dir():
            total = 0
            for xlsx in sorted(path.glob("*.xlsx")):
                c = normalizar(xlsx)
                total += c
                print(f"  {xlsx.name}: {c} celulas")
            print(f"\nTotal: {total} celulas normalizadas")
        elif path.suffix == ".xlsx":
            c = normalizar(path)
            print(f"{path.name}: {c} celulas normalizadas")
        else:
            print(f"Invalido: {path}")
    else:
        _process_all()


if __name__ == "__main__":
    main()
