"""Extrai sub-intervalos do tipos_de_rocha (Minor).

Uso:
    uv run python usages/minor.py                         # todos os PDFs
    uv run python usages/minor.py output/mistral/X/rocha.json

Gera: {nome}.minor.json + {nome}.minor.xlsx
Compativel com consolidate_xlsx (sheets por pagina).
"""

import json
import re
import sys
import time
from pathlib import Path

import openpyxl
from openai import OpenAI

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from usages.refine_codes_llm import RockNormalizer, _llm_extract as _refine_extract

_HERE = Path(__file__).resolve().parent
_PROJECT = _HERE.parent

# ── LLM ────────────────────────────────────────────────────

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
        _LLM_CLIENT = OpenAI(
            base_url="https://openrouter.ai/api/v1",
            api_key=_load_key(),
            timeout=30,
            max_retries=2,
        )
    return _LLM_CLIENT


_SCHEMA_PATH = _PROJECT / "schemas" / "tabelas" / "minor.md"

def _build_system_prompt() -> str:
    schema_text = _SCHEMA_PATH.read_text().strip() if _SCHEMA_PATH.exists() else ""
    return f"""Voce e um geologo especialista em litotipos de mineracao.

Dado um texto de "tipo de rocha" de sondagem, extraia os sub-intervalos 
presentes. O texto pode conter sub-intervalos com profundidades explicitas,
nos formatos "De X - Y descricao", "X-Y descricao", "Até Y descricao" (sem
inicio explicito), etc.

O intervalo principal (De, Ate) sera fornecido como contexto. Use o valor De
como inicio padrao quando o sub-intervalo disser "Até Y" sem inicio explicito.

Retorne APENAS um objeto JSON com as listas definidas no schema abaixo, tres
listas PARALELAS de mesmo comprimento, uma entrada por sub-intervalo.

Schema:
{schema_text}

Se nao houver sub-intervalos no texto, retorne listas vazias.
Nao invente intervalos que nao estejam explicitos no texto.
Retorne apenas JSON valido, sem markdown, sem explicacoes."""


_SYSTEM_PROMPT = _build_system_prompt()


def _llm_extract(tipos_text: str, parent_de: float | None = None, parent_ate: float | None = None) -> tuple[dict, int, int]:
    """Returns (result_dict, prompt_tokens, completion_tokens)."""
    ctx = f"Intervalo principal: De={parent_de}, Ate={parent_ate}\n" if parent_de is not None else ""
    for attempt in range(3):
        try:
            resp = _llm().chat.completions.create(
                model="google/gemini-2.5-flash",
                messages=[
                    {"role": "system", "content": _SYSTEM_PROMPT},
                    {"role": "user", "content": f"{ctx}Texto: {tipos_text}"},
                ],
                temperature=0.0,
                max_tokens=512,
            )
            text = resp.choices[0].message.content or "{}"
            usage = resp.usage
            pt = usage.prompt_tokens if usage else 0
            ct = usage.completion_tokens if usage else 0
            text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip(), flags=re.MULTILINE)
            try:
                return json.loads(text), pt, ct
            except json.JSONDecodeError:
                return {}, pt, ct
        except Exception:
            if attempt == 2:
                return {}, 0, 0
            continue
    return {}, 0, 0


# ── Processamento ──────────────────────────────────────────

def _records(data: dict):
    for v in data.values():
        if isinstance(v, dict):
            for records in v.values():
                yield from records


def _iter_pages(data: dict):
    """Yield (page_key, schema_name, records) for each page."""
    for pg_key in sorted(data.keys(), key=lambda x: int(x.split("_")[1])):
        if isinstance(data[pg_key], dict):
            for schema_name, records in data[pg_key].items():
                yield pg_key, schema_name, records


def process(path: str | Path):
    path = Path(path)
    json_out = path.with_stem(path.stem + ".minor")
    xlsx_out = json_out.with_suffix(".xlsx")
    rocha_1_path = path.with_stem(path.stem + "_1")

    data = json.loads(path.read_text())
    total_parent = sum(1 for _ in _records(data))

    if json_out.exists():
        data_minor = json.loads(json_out.read_text())
        total_minor = sum(1 for _ in _records(data_minor))
        print(f"  {total_parent:3d} registros, {total_minor} minors (cache)")
        _save_xlsx(data_minor, xlsx_out)
        return

    # Load rocha_1 for parent codigo_rocha (indexed by flat position)
    parent_codes_map = {}
    if rocha_1_path.exists():
        r1 = json.loads(rocha_1_path.read_text())
        flat_idx = 0
        for r in _records(r1):
            parent_codes_map[flat_idx] = r.get("codigo_rocha", [])
            flat_idx += 1

    norm = RockNormalizer()
    data_minor = {}
    llm_calls = 0
    flat_idx = 0
    total_prompt_tok = 0
    total_completion_tok = 0
    t0 = time.time()

    for pg_key, schema_name, records in _iter_pages(data):
        minor_records = []
        for rec in records:
            texto = rec.get("tipos_de_rocha", "")
            if texto:
                result, prompt_tok, completion_tok = _llm_extract(
                    texto, parent_de=rec.get("De"), parent_ate=rec.get("Ate")
                )
                inicios = result.get("intervalo_inicio", [])
                fins = result.get("intervalo_fim", [])
                tipos_list = result.get("tipos_de_rocha", [])

                if len(inicios) == len(fins) == len(tipos_list) and inicios:
                    llm_calls += 1
                    total_prompt_tok += prompt_tok
                    total_completion_tok += completion_tok
                    furo = rec.get("nome_do_furo", "")
                    parent_codes = parent_codes_map.get(flat_idx, [])

                    for j in range(len(inicios)):
                        codes = _resolve_codes(tipos_list[j], parent_codes, norm)
                        minor_records.append({
                            "nome_do_furo": furo,
                            "inicio": inicios[j],
                            "fim": fins[j],
                            "tipo_rocha": tipos_list[j],
                            "codigo_rocha": codes,
                        })
            flat_idx += 1

        if minor_records:
            print(f"      pg {pg_key.split('_')[1]:>3}: {len(minor_records):>2} minors | {time.time()-t0:.0f}s")
            data_minor[pg_key] = {"Minor": minor_records}

    elapsed = time.time() - t0
    json_out.write_text(json.dumps(data_minor, indent=2, ensure_ascii=False))
    _save_xlsx(data_minor, xlsx_out)
    total_minor = sum(1 for _ in _records(data_minor))
    input_cost = total_prompt_tok * 0.30e-6
    output_cost = total_completion_tok * 2.50e-6
    total_cost = input_cost + output_cost
    print(f"  {total_parent:3d} registros, {llm_calls} LLM, {total_minor} minors")
    print(f"  Tokens: {total_prompt_tok} in / {total_completion_tok} out | Custo: ${total_cost:.6f}")
    print(f"  Tempo: {elapsed/60:.1f} min | {json_out.name} + {xlsx_out.name}")


def _resolve_codes(sub_texto: str, parent_codes: list, norm: RockNormalizer) -> list:
    if not sub_texto:
        return []
    upper = sub_texto.upper()
    # Try to inherit parent codes
    for pc in parent_codes:
        if pc.upper() in upper:
            return [pc]
    # Fallback: run normalizer on sub-texto
    terms = _refine_extract(sub_texto)
    codes = norm.resolve(terms) if terms else []
    return codes


def _save_xlsx(data: dict, xlsx_out: Path):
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


# ── CLI ────────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) < 2:
        base = _PROJECT / "output" / "mistral"
        for folder in sorted(base.iterdir()):
            for f in sorted(folder.glob("*.rocha.json")):
                if "_1" not in f.stem and ".minor" not in f.stem:
                    print(f"\n{folder.name}/")
                    process(f)
    else:
        path = Path(sys.argv[1])
        if not path.is_absolute():
            path = _PROJECT / sys.argv[1]
        process(path)
