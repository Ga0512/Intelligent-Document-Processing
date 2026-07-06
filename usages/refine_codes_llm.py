"""Refina codigo_rocha usando LLM para descricoes complexas.

Uso:
    uv run python usages/refine_codes_llm.py pdfs/968\ E\ 977\ -\ 979.rocha.json
"""

import json
import re
import sys
from pathlib import Path

_HERE = Path(__file__).resolve().parent
_PROJECT = _HERE.parent
sys.path.insert(0, str(_PROJECT))

from openai import OpenAI
from usages.rock_type_matcher import RockTypeMatcher


def _load_key() -> str:
    text = (_PROJECT / ".env").read_text()
    m = re.search(r"OPENROUTER_API_KEY=(\S+)", text)
    if not m:
        raise ValueError("OPENROUTER_API_KEY not found in .env")
    return m.group(1)


_CODES = json.loads((_HERE / "rock_type_codes.json").read_text())
_CODE_SET = {c["code"] for c in _CODES}


def _codigo_list() -> str:
    lines = []
    for c in _CODES:
        code = c["code"]
        sd = c.get("short_description", "")
        ld = c.get("long_description", "")
        parts = [f"  - {code}"]
        if sd:
            parts.append(sd)
        if ld and ld != sd:
            parts.append(f"({ld})")
        lines.append(" ".join(parts))
    return "\n".join(lines)


_SYSTEM_PROMPT = """Voce e um geologo especialista em litotipos de mineracao.
Dada uma descricao litologica, retorne APENAS uma lista dos codigos de rocha que melhor correspondem.

Regras:
- Retorne apenas codigos EXISTENTES na lista fornecida
- Nao invente codigos
- Se a descricao mencionar "Sintese da descricao:" ou "do mapeamento" ou "0,00m-XX,XXm - CODIGO", use ESSE codigo
- Se comecar com "BIF" ou "BIFC", retorne ["BIF", "FF"]
- Se comecar com "FORMACAO DE FERRO", retorne ["FF"]
- "XISTO" generico sem mineralogia adicional → ["X"]
- Retorne sempre array JSON, mesmo que vazio

Exemplos:
Descricao: "FF"
Resposta: ["FF"]

Descricao: "BIF Formacao ferrifera bandada"
Resposta: ["BIF", "FF"]

Descricao: "BIFC = BIF Formacao ferrifera bandada, carbonatica"
Resposta: ["BIF", "FF"]

Descricao: "XISTO E FORMACAO DE FERRO Quartzo-carbonato-sericita-grafita-xisto (...)
Sintese da descricao: 0,00m-36,10m - X1"
Resposta: ["X1", "FF"]

Descricao: "XISTO De 60,42m-77,27m, meta-andesito (...) Sintese da descricao: 60,42-68,50m - manx"
Resposta: ["MANX"]

Descricao: "XISTO Carbonato-quartzo-clorita-talco, xisto, esverdeado e untuoso ao tato."
Resposta: ["X3", "TX"]

Descricao: "FORMACAO DE FERRO Formacao quartzo-carbonatica"
Resposta: ["FF"]

Descricao: "X1 com niveis de Xs"
Resposta: ["X1"]"""


def _llm_match(client: OpenAI, description: str, codes_list: str) -> list[str]:
    resp = client.chat.completions.create(
        model="google/gemini-2.5-flash",
        messages=[
            {"role": "system", "content": _SYSTEM_PROMPT},
            {"role": "user", "content": f"Codigos disponiveis:\n{codes_list}\n\nDescricao: {description}"},
        ],
        temperature=0.0,
        max_tokens=512,
    )
    text = resp.choices[0].message.content or "[]"
    text = re.sub(r"^```json\s*|\s*```$", "", text.strip(), flags=re.MULTILINE)
    text = re.sub(r"^```\s*|\s*```$", "", text.strip(), flags=re.MULTILINE)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return []


def _is_complex(desc: str, rule_codes: list[str]) -> bool:
    if desc.strip().upper() in _CODE_SET:
        return False
    if len(rule_codes) == 0:
        return True
    if len(rule_codes) > 2:
        return True
    return False


def main():
    path = sys.argv[1] if len(sys.argv) > 1 else "pdfs/968 E 977 - 979.rocha.json"
    path = Path(path)
    if not path.is_absolute():
        path = _PROJECT / path
    data = json.loads(path.read_text())

    matcher = RockTypeMatcher()
    api_key = _load_key()
    client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=api_key)
    codes_list = _codigo_list()

    total = 0
    llm_calls = 0

    for page_key in data:
        for records in data[page_key].values():
            for r in records:
                desc = r.get("tipos_de_rocha", "")
                rule_codes = [m[0] for m in matcher.match(desc)]
                total += 1

                if _is_complex(desc, rule_codes):
                    llm_codes = _llm_match(client, desc, codes_list)
                    # filter out IC unless description mentions itabirito
                    if "itabirito" not in desc.lower():
                        llm_codes = [c for c in llm_codes if c != "IC"]
                    r["codigo_rocha"] = llm_codes if llm_codes else rule_codes
                    llm_calls += 1
                    print(f"  LLM: {desc[:60]}... -> {r['codigo_rocha']}")
                else:
                    r["codigo_rocha"] = rule_codes

    path.write_text(json.dumps(data, indent=2, ensure_ascii=False))
    print(f"\nFeito: {total} registros, {llm_calls} LLM calls")


if __name__ == "__main__":
    main()
