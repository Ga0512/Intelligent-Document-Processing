# AngloDoc

Extrai dados estruturados de sondagem (furos de sonda) a partir de PDFs escaneados: OCR → classificação de layout → parsing de tabelas → extração custom por schema geológico.

## Pipeline

```
PDF → Mistral OCR → LLM classify → parse_tables → to_xlsx
                                         ↳ extract_custom() → 6 schemas (collar, coordinate, assay, recovery, rocha, estrutura)
```

Cada etapa é cacheada (`.pages.json`, `.document.json`). Reexecução com `--force` ignora cache.

## Setup

```bash
uv sync
pre-commit install
```

Crie `.env`:
```
MISTRAL_API_KEY=...
OPENROUTER_API_KEY=...
GOOGLE_API_KEY=...
```

## Uso

### CLI

```bash
# Pipeline completo (OCR → classificar → extrair → XLSX)
python parse.py documento.pdf

# Especificar providers
python parse.py documento.pdf --ocr mistral --llm openrouter

# Extração custom com schema específico
python parse.py documento.pdf --schema schemas/coordinate.md

# Forçar reprocessamento
python parse.py documento.pdf --force
```

### SDK

```python
from parse import AngloDoc

doc = AngloDoc(output_dir="./out")
doc.ocr("documento.pdf")
doc.classify(provider="openrouter")
doc.parse_tables()
doc.to_xlsx()

# Extração custom
result = doc.extract_custom("schemas/coordinate.md", provider="openrouter", context="descrição do domínio")
doc.to_custom_xlsx(result)
```

### Pipeline completa em lote

```bash
uv run python3 usages/run_all_pdfs.py
```

Consolida sheets multi-página em uma única aba:
```bash
uv run python3 usages/consolidate_xlsx.py
```

## Schemas

| Schema | Arquivo | Descrição |
|--------|---------|-----------|
| collar | `schemas/collar.md` | Cabeçalho do furo (ID, profundidade, orientação, datas) |
| coordinate | `schemas/coordinate.md` | Coordenadas S/W e elevação |
| assay | `schemas/tabelas/assay.md` | Teores Au/As/S por amostra |
| recovery | `schemas/tabelas/recovery.md` | Percentual de recuperação por intervalo |
| rocha | `schemas/tabelas/rocha.md` | Litologia: intervalos e descrição |
| estrutura | `schemas/tabelas/estrutura.md` | Ângulo xistosidade/eixo do furo |

## Providers

**OCR:** Mistral (recomendado), Datalab, Marker (local)
**LLM:** OpenRouter/Gemini 2.5 Flash (recomendado), Google Gemini, RunPod vLLM

## Custos

Rastreados automaticamente. Resumo impresso ao final da pipeline e salvo em `.cost.xlsx`.

## Projetos relacionados

- `usages/run_all_pdfs.py` — pipeline batch com contextos por schema
- `usages/consolidate_xlsx.py` — flatten multi-sheet XLSX para single-sheet
- `usages/refine_codes_llm.py` — normalização de códigos litológicos

## Desenvolvimento

```bash
ruff check .
mypy .
pytest
```
