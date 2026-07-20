"""Refina codigo_rocha: LLM extrai termos → RockNormalizer resolve.

Uso:
    uv run python usages/refine_codes_llm.py                         # todos
    uv run python usages/refine_codes_llm.py output/mistral/X/rocha.json

Gera: {nome}_1.json (com codigo_rocha) + {nome}_1.xlsx
"""

import json
import re
import unicodedata
import sys
from pathlib import Path

import openpyxl
from openai import OpenAI

_HERE = Path(__file__).resolve().parent
_PROJECT = _HERE.parent


# ── LLM ───────────────────────────────────────────────────

def _load_key() -> str:
    text = (_PROJECT / ".env").read_text()
    m = re.search(r"OPENROUTER_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("OPENROUTER_API_KEY not found in .env")
    return m.group(1)


_LLM_CLIENT: OpenAI | None = None


def _llm() -> OpenAI:
    global _LLM_CLIENT
    if _LLM_CLIENT is None:
        _LLM_CLIENT = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=_load_key())
    return _LLM_CLIENT


_SYSTEM_PROMPT = """Voce e um geologo especialista em litotipos de mineracao.

Dada uma descricao litologica de sondagem, retorne APENAS uma lista JSON dos
TIPOS DE ROCHA presentes. Cada item deve ser o NOME DA ROCHA em portugues
(ex: "Xisto", "Formacao Ferrifera", "Quartzo Leitoso", "Diabasio").

REGRAS IMPORTANTES:
- NUNCA retorne codigos como "X1", "FF", "BIF" — retorne apenas descricoes
  em portugues. Um sistema posterior fara o mapeamento para codigos.
- EXCECAO: se houver "Sintese da descricao:" no texto, voce PODE extrair os
  codigos literais que aparecem ali (ex: "X1", "FF").
- Retorne APENAS o tipo de rocha PRINCIPAL, nao minerais individuais.
  Ex: "Xisto Carbonato-quartzo-clorita-xisto" → "Xisto", nao "Quartzo"
- Seja especifico: "Quartzo branco" → "Quartzo Leitoso"
- Se houver multiplas rochas (ex: intercalacao), retorne todas
- "COROAMENTO" / capeamento = superficie, retorne []
- "Idem", "Recuperacao:", angulos, "LEVANTAMENTO" = sem rocha, retorne []
- Nao invente rochas que nao estejam no texto
- Considere todos os tipos de rocha: sedimentares, metamorficas e igneas
- Retorne sempre array JSON, mesmo que vazio

Exemplos:
Descricao: "Formacao de Ferro Formacao cinza, com magnetismo acentuado"
Resposta: ["Formacao Ferrifera"]

Descricao: "Formacao de Ferro e Xisto"
Resposta: ["Formacao Ferrifera", "Xisto"]

Descricao: "X3 Carbonato-clorita-quartzo xisto verde escuro"
Resposta: ["Xisto"]

Descricao: "XISTO Carbonato-quartzo-clorita-xisto, esverdeado, untuoso ao tato"
Resposta: ["Xisto"]

Descricao: "Quartzo branco."
Resposta: ["Quartzo Leitoso"]

Descricao: "intercalacao de clorita-xisto"
Resposta: ["Clorita Xisto"]

Descricao: "COROAMENTO"
Resposta: []

Descricao: "Idem, com sulfeto aspecto fraco"
Resposta: []"""


def _llm_extract(desc: str | None) -> list[str]:
    if not desc:
        return []
    t = desc.strip()
    if not t or t[:6].lower().startswith("idem"):
        return []
    resp = _llm().chat.completions.create(
        model="google/gemini-2.5-flash",
        messages=[
            {"role": "system", "content": _SYSTEM_PROMPT},
            {"role": "user", "content": f"Descricao: {t}"},
        ],
        temperature=0.0,
        max_tokens=256,
    )
    text = resp.choices[0].message.content or "[]"
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip(), flags=re.MULTILINE)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return []


# ── Normalizador ──────────────────────────────────────────

def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    s = s.encode("ascii", "ignore").decode("ascii")
    s = s.lower().strip()
    s = re.sub(r"[-,/]+", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s


class RockNormalizer:
    def __init__(self, codes_path: str | Path | None = None):
        path = Path(codes_path) if codes_path else _HERE / "rock_type_codes.json"
        self._codes = json.loads(path.read_text())

        self._by_code: dict[str, dict] = {}
        self._by_short_norm: dict[str, dict] = {}
        self._by_long_norm: dict[str, dict] = {}
        self._shorts_norm: list[tuple[str, dict]] = []
        self._longs_norm: list[tuple[str, dict]] = []

        for entry in self._codes:
            code = entry["code"]
            sn = _norm(entry["short_description"])
            ln = _norm(entry["long_description"])

            self._by_code[code] = entry
            self._by_short_norm[sn] = entry
            self._by_long_norm[ln] = entry
            self._shorts_norm.append((sn, entry))
            self._longs_norm.append((ln, entry))

        self._shorts_norm.sort(key=lambda x: -len(x[0]))
        self._longs_norm.sort(key=lambda x: -len(x[0]))

    def resolve(self, items: list[str]) -> list[str]:
        codes: list[str] = []
        seen: set[str] = set()
        for item in items:
            code = self._match_one(item)
            if code and code not in seen:
                codes.append(code)
                seen.add(code)
        return codes

    def _match_one(self, item: str) -> str | None:
        n = _norm(item)
        if not n:
            return None

        code = item.strip().upper()
        if code in self._by_code:
            return code

        if n in self._by_short_norm:
            return self._by_short_norm[n]["code"]
        if n in self._by_long_norm:
            return self._by_long_norm[n]["code"]

        n_tokens = n.split()
        if len(n_tokens) < 2:
            return None

        for sn, entry in self._shorts_norm:
            sn_tokens = sn.split()
            common = set(n_tokens) & set(sn_tokens)
            min_len = min(len(n_tokens), len(sn_tokens))
            if len(common) >= min_len * 0.5:
                return entry["code"]

        for ln, entry in self._longs_norm:
            ln_tokens = ln.split()
            common = set(n_tokens) & set(ln_tokens)
            min_len = min(len(n_tokens), len(ln_tokens))
            if len(common) >= min_len * 0.5:
                return entry["code"]

        return None


# ── Iteracao sobre o JSON ────────────────────────────────

def _records(data: dict):
    for v in data.values():
        if isinstance(v, dict):
            for records in v.values():
                yield from records


# ── Processamento ────────────────────────────────────────

def process(path: Path):
    json_out = path.with_stem(path.stem + "_1")
    xlsx_out = json_out.with_suffix(".xlsx")
    if json_out.exists() and xlsx_out.exists():
        data = json.loads(path.read_text())
        total = sum(1 for _ in _records(data))
        print(f"  {total:3d} registros → {json_out.name} (ja existe, pulando)")
        return

    total = 0
    llm_calls = 0

    if json_out.exists():
        data = json.loads(json_out.read_text())
        total = sum(1 for _ in _records(data))
    else:
        data = json.loads(path.read_text())
        norm = RockNormalizer()
        for r in _records(data):
            terms = _llm_extract(r.get("tipos_de_rocha"))
            codes = norm.resolve(terms) if terms else []
            r["codigo_rocha"] = codes
            total += 1
            if terms:
                llm_calls += 1
        json_out.write_text(json.dumps(data, indent=2, ensure_ascii=False))

    wb = openpyxl.Workbook()
    first_sheet = True
    for pg_key in sorted(data.keys(), key=lambda x: int(x.split("_")[1])):
        for records in data[pg_key].values():
            if not records:
                continue
            ws = wb.active if first_sheet else wb.create_sheet()
            ws.title = pg_key
            first_sheet = False
            ws.append(list(records[0].keys()))
            for r in records:
                row = []
                for v in r.values():
                    if isinstance(v, list):
                        row.append(", ".join(str(x) for x in v))
                    elif v is None:
                        row.append("")
                    else:
                        row.append(v)
                ws.append(row)

    xlsx_out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(xlsx_out)
    print(f"  {total:3d} registros, {llm_calls} LLM calls → {json_out.name} + {xlsx_out.name}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        base = Path(__file__).resolve().parent.parent / "output" / "mistral"
        for folder in sorted(base.iterdir()):
            for f in sorted(folder.glob("*.rocha.json")):
                print(f"\n{folder.name}/")
                process(f)
    else:
        path = Path(sys.argv[1])
        if not path.is_absolute():
            path = Path(__file__).resolve().parent.parent / sys.argv[1]
        process(path)
