# AngloDoc — Pipeline Architecture

## Inspiração: Google Document AI

Assim como o Document AI da Google divide processamento de documentos em
**processadores especializados** (OCR, Classificação de Entidades, Tabelas),
o AngloDoc separa cada etapa em **serviços independentes**.

Cada serviço tem:
- **Contrato de I/O** — o que entra e o que sai (tipado via Pydantic)
- **Zero dependência** dos outros serviços — pode ser chamado isoladamente
- **Cache próprio** — resultados intermediários são preservados

O contrato central entre todos os serviços é o **`Document`**: um modelo
Pydantic com páginas e elementos classificados. Qualquer serviço pode ler
ou escrever nesse contrato.

---

## Serviços

```
┌─────────────────────────────────────────────────────────────────┐
│                         PDF                                     │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼
┌─────────────────────────────────────────────────────────────────┐
│                       1. OCR Service                            │
│  Input:  PDF                                                    │
│  Output: Page[] = [{index, markdown}]                           │
│  Cache:  .pages.json, .md                                       │
│  Motor:  Mistral (default), Marker (fallback local) ou Datalab Ch2 │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼ Page[]
┌─────────────────────────────────────────────────────────────────┐
│                  2. Layout Classification Service                │
│  Input:  Page[] + Prompt (tipos: title, text, table)            │
│  Output: Document = {pages: [{page, elements: [...]}]}          │
│  Cache:  .document.json                                         │
│  Motor:  Gemini / OpenRouter / RunPod (LLM)                     │
│  Obs:    Classifica blocos, NUNCA extrai dados de tabela        │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼ Document (elements com content bruto)
┌─────────────────────────────────────────────────────────────────┐
│                  3. Table Parsing Service                        │
│  Input:  Document (elements do tipo table com .content)         │
│  Output: Document (mesmo doc, com .headers + .rows populados)   │
│  Motor:  Determinístico (parse de pipe table)                   │
│  Obs:    Sem LLM. Zero alucinação.                              │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼ Document (elements com headers + rows)
┌─────────────────────────────────────────────────────────────────┐
│                  4. Custom Extraction Service                    │
│  Input:  Document + Schema (.md ou .py Pydantic)                │
│  Output: dict[str, list[dict]] = {"Entidade": [registros]}      │
│  Cache:  .custom.json                                           │
│  Motor:  Gemini / OpenRouter / RunPod (LLM)                     │
│  Obs:    Opcional. Só roda se schema for fornecido.             │
└──────────────────────────┬──────────────────────────────────────┘
                           ▼ dict
┌─────────────────────────────────────────────────────────────────┐
│                  5. Export Services                              │
│                                                                  │
│  XLSX Service:     Document → .xlsx (uma aba por tabela)        │
│  Custom XLSX:      dict → .custom.xlsx (uma aba por entidade)   │
│  Motor:            openpyxl (determinístico)                     │
└─────────────────────────────────────────────────────────────────┘
```

---

## Contratos dos Serviços

### 1. OCR Service (`src/ocr/`)

```
Entrada:  bytes do PDF
Saída:    list[dict] — cada dict tem {index: int, markdown: str}
```

Extrai o texto de cada página via OCR. Motores disponíveis:

| Motor | Biblioteca | Custo |
|-------|-----------|-------|
| `mistral` | `mistralai` SDK | Free (default) |
| `marker` | `marker-pdf` | Local (~3.3GB de modelos) |
| `datalab` | `requests` | ~$4/1k págs (Chandra 2, via hosted API) |

**Cache**: `.pages.json` (lista de páginas). `--force` ignora.

**Independência**: só depende do PDF. Se o arquivo não muda, o resultado
é sempre o mesmo.

---

### 2. Layout Classification Service (`src/llm/`)

```
Entrada:  Page[] (do OCR)
Saída:    Document = {pages: [{page: int, elements: [PageElement]}]}
```

Para cada página, o LLM classifica blocos contíguos de markdown em **3 tipos**:

| Tipo | O que é | Exemplo |
|------|---------|---------|
| `title` | Títulos de seção | `# Header`, `FURO Nº R-789` |
| `text` | Parágrafos, metadados | `LOCALIDADE MINA DE RAPOSOS`, `PROFUNDIDADE 765.01` |
| `table` | Tabela pipe-delimited | `\| DE — A \| TIPOS DE ROCHA \|` |

**Regra fundamental**: o LLM **nunca extrai dados** — só identifica blocos.
O conteúdo da tabela é preservado como markdown bruto em `.content`.
Quem parseia é o Table Parsing Service.

**Provedores** (trocáveis via `--llm`):

| Provider | Modelo | Custo |
|----------|--------|-------|
| `google` | `gemini-2.5-flash-lite` | Free (20 req/dia) |
| `openrouter` | `nvidia/nemotron-3-ultra-550b-a55b:free` | Free (50 req/dia) |
| `runpod` | `qwen/qwen2.5-14b-instruct` | Endpoint próprio |

**Cache**: `.document.json`. `--force` re-executa o LLM.

---

### 3. Table Parsing Service (`src/extract/tables.py`)

```
Entrada:  Document (com .content preenchido nos TableBlock)
Saída:    Document (com .headers + .rows populados nos TableBlock)
```

Parseia **deterministicamente** o markdown das tabelas.

```python
# Linha do cabeçalho → colunas
headers = line.split("|")[1:]  # [1:] tolera pipe final ausente

# Cada linha seguinte → células
for line in rows:
    cells = line.split("|")[1:]  # mesma lógica
```

**Por que `[1:]` e não `[1:-1]`?**
O LLM frequentemente trunca células vazias no final da linha (remove o `|`
final). `[1:-1]` perderia a última coluna. `[1:]` tolera linhas truncadas.

**Sem LLM**, sem alucinação. O resultado é previsível e testável.

---

### 4. Custom Extraction Service (`src/extract/`)

```
Entrada:  Document (já com tabelas parseadas) + Schema
Saída:    dict[str, list[dict]] = {"Furo": [{...}], "Amostra": [{...}]}
```

**Quando roda**: só se `--schema <arquivo>` for passado.

**Schema**: define as entidades e campos a extrair. Dois formatos:

`.md` (descritivo, sem dependências):
```markdown
# Furo
- furo: string, código do furo como R-789
- profundidade: float, profundidade total em pés

# Amostra
- numero: string, número da amostra
- teor_au: float, teor de Au em g/t
```

`.py` (Pydantic, com validação):
```python
class Furo(BaseModel):
    furo: str
    profundidade: float
```

O schema é convertido em **JSON Schema** e enviado ao LLM junto com
cada página do documento.

**Formato da página para o LLM** (após a mudança estrutural):
```
--- PAGE 2 ---
[TEXT] FURO Nº R-789
PROFUNDIDADE 765.0'

[TABLE]
Colunas: DE - A | Nº Amostra | Teor Au g/t
Linha 1: 158.2' - 351.4' | 0798 0799 0800 0801 | 1.0 0.4 0.8 1.2
Linha 2:  | **Amostras** | 
...
[/TABLE]
```

Em vez de markdown bruto, a tabela chega **já estruturada** (colunas +
linhas). O LLM enxerga claramente os cabeçalhos e os valores,
facilitando o mapeamento coluna → campo do schema.

**Processamento página por página**:
1. Formata a página (texto + tabela estruturada)
2. Envia schema + página ao LLM
3. LLM retorna JSON com entidades daquela página
4. Mescla com resultados anteriores (dedup por hash)

---

### 5. Export Services (`src/extract/xlsx.py`)

```
XLSX Service:     Document → .xlsx (uma aba por tabela)
Custom XLSX:      dict → .custom.xlsx (uma aba por entidade)
```

Puramente formatadores. Usam `openpyxl`. Sem LLM, sem dependência
externa.

---

## Como os serviços se conversam

O **contrato entre serviços** é sempre o `Document` Pydantic:

```python
class Document(BaseModel):
    pages: list[Page]

class Page(BaseModel):
    page: int
    elements: list[Title | Text | TableBlock]

class TableBlock(BaseModel):
    content: str       # markdown bruto (vem do OCR)
    headers: list[str] # populado pelo Table Parsing
    rows: list[list[str]]  # populado pelo Table Parsing
```

Cada serviço **enriquece** o `Document` sem quebrar o que veio antes:

```
OCR                → Document com .content nas tabelas (markdown bruto)
Layout Class.      → Document com elementos classificados
Table Parsing      → Document com .headers + .rows populados
Custom Extraction  → dict separado (não modifica o Document)
```

Isso permite:

```python
doc = AngloDoc()
doc.ocr("arquivo.pdf")            # Service 1
doc.classify(provider="google")   # Service 2
doc.parse_tables()                # Service 3
doc.to_xlsx()                     # Service 5

# Dias depois, reaproveita o cache:
doc.classify()                    # carrega .document.json
result = doc.extract_custom(...)  # Service 4
doc.to_custom_xlsx(result)        # Service 5
```

---

## Cache hierárquico

```
.pages.json     ─── Service 1 (OCR)
.document.json  ─── Service 2 (Layout) + Service 3 (Tables)
.custom.json    ─── Service 4 (Custom Extraction)
```

Cada cache é **independente**. Se você já tem `.document.json`,
pode pular OCR e Layout e ir direto pro Table Parsing.

`--force` reseta o cache do serviço afetado. `doc.ocr(force=True)`
re-executa só o OCR, reaproveitando o layout se existir.

---

## Por que essa arquitetura?

### 1. Separação LLM / Determinístico
O LLM só faz o que ele é bom: **classificar** blocos e **entender
semântica**. Tudo que é mecânico (extrair colunas de pipe table,
gerar XLSX) é código determinístico — previsível, testável,
sem alucinação.

### 2. Serviços independentes (como Doc AI)
Cada etapa roda sozinha, com cache próprio. Dá para:
- Processar 100 PDFs só com OCR e depois classificar 1
- Reclassificar com outro provider sem re-OCR
- Extrair custom schema sem gerar XLSX

### 3. Cache em 2 níveis
OCR é caro (API externa). LLM também (tokens, latência, custo).
O cache evita re-executar qualquer um dos dois se o dado já foi
processado. Útil durante desenvolvimento e调试.

### 4. Extração custom é aditiva
Não substitui nem modifica a extração default. São duas saídas
independentes a partir do mesmo `Document` classificado. O usuário
pode usar só tabelas, só extração custom, ou ambos.

### 5. Provedores intercambiáveis
Cada provider LLM implementa a mesma interface:

```python
def run(pages, system_prompt, model, doc_path) -> list[dict]
def extract(system_prompt, user_prompt, model, doc_path) -> str
```

Trocar de OpenRouter pra Gemini é `--llm google` — sem mudar código.
