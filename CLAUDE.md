# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Critical rules (from AGENTS.md)

- **Always ask before running pipeline commands.** Never execute `run_all_pdfs.py`, `parse.py`, or any script that calls OCR/LLM providers without first showing the exact command and getting explicit user confirmation. These cost money and can overwrite hours of processing.
- **Never fix silently.** If anything goes wrong (timeout, API error, unexpected output), stop and tell the user immediately. Do not attempt fixes, workarounds, or retries without informing the user first and getting their go-ahead.
- See `AGENTS.md` for the full running log of prior decisions/tradeoffs on this project (OCR/LLM provider comparisons, prompt architecture history, known quality issues). Check it before re-deciding something that may already have been tried.

## What this project does

Extracts structured borehole/drilling-log data (furos de sonda) from scanned mining PDFs: OCR → LLM layout classification → deterministic table parsing → optional schema-driven custom extraction → XLSX. Domain is in Portuguese (mining/geology terms: furo=borehole, teor=assay grade, litologia=lithology, recuperação=core recovery).

## Commands

```bash
uv sync                        # install deps (Python 3.12+, uv-managed)
ruff check .                   # lint
mypy .                         # type check
pytest                         # no tests currently exist in the repo despite this being wired up — don't assume coverage
```

Single-document pipeline:
```bash
python parse.py <pdf> [--ocr {mistral,marker,datalab}] [--llm {openrouter,google,runpod}] \
    [--force] [--hint "..."] [--context "..."] [--schema schemas/coordinate.md] \
    [--xlsx output.xlsx] [--output dir] [--model provider/model-name]
```

Batch pipeline (all PDFs in `pdfs/`, all 7 schemas, plus post-processing chain — see below):
```bash
uv run python usages/run_all_pdfs.py [--ocr mistral] [--llm openrouter] [--pdf "name.pdf"] [--force] [--transpose [2,4,6]]
```
`--transpose` corrects upside-down/mirrored scanned pages before OCR (auto-detect via keyword heuristic, or explicit page list).

On Windows run `parse.py` with `PYTHONUTF8=1`: `src/ocr` and `parse.py` call `read_text()` without an encoding, which decodes the UTF-8 caches as cp1252 — it crashes on some characters (`Í` in `INÍCIO`) and silently mangles the rest. The pipeline originally ran under WSL, where UTF-8 is the default. Also note that `parse.py --output` **overwrites `<stem>.cost.xlsx`** and rewrites `<stem>.document.json`/`<stem>.xlsx`; back them up first. With `--schema X` only schema X is extracted (OCR and classification come from cache) — the way to add a missing schema without redoing the others.

Both entry points require API keys in `.env`: `MISTRAL_API_KEY`, `OPENROUTER_API_KEY`, `GOOGLE_API_KEY`, `DATALAB_API_KEY`, `RUNPOD_ENDPOINT_ID`/`RUNPOD_API_KEY`/`RUNPOD_MODEL_NAME`.

## Architecture

Pipeline modeled after Google Document AI: independent services connected by one typed contract (`Document`, a Pydantic model), each with its own cache file, callable in isolation.

```
PDF → OCR service → Layout Classification (LLM) → Table Parsing (deterministic) → Custom Extraction (LLM, per-schema) → XLSX export
```

1. **OCR** (`src/ocr/`, factory `run_ocr()`) — PDF → per-page markdown. Providers: `mistral` (default, free, 48h), `datalab` (~$4/1k pages, Chandra 2, hosted API), `marker` (local CPU, ~3.3GB models, fallback). Cache: `.pages.json` + human-readable `.md`.
2. **Layout classification** (`src/llm/`, factory `parse_pages()`) — splits each page's markdown into `title`/`text`/`table` blocks. **Never extracts table data**, only identifies where tables are — table `.content` is preserved as raw markdown. Providers: `openrouter` (recommended, `google/gemini-2.5-flash`), `google` (Gemini direct), `runpod` (vLLM, OpenAI-compatible). Cache: `.document.json`. Classification is resumable — `.document.json.partial` and `.document.json.run` track in-flight batch progress and are cleaned up on success.
3. **Table parsing** (`src/extract/tables.py`) — deterministic, no LLM. Parses pipe-table markdown into `headers`/`rows`. Uses `line.split("|")[1:]` (not `[1:-1]`) because the LLM often truncates the trailing `|`, so `[1:]` tolerates truncated lines without losing the last column.
4. **Custom extraction** (`src/extract/`, `run_extraction()`) — optional, only runs if a schema is passed. Schema (`.md` field list, no rules) + a fixed `_SYSTEM_PROMPT` (agnostic anti-hallucination rules: never invent, null is not the string `"null"`, dedup, valid-JSON-only) go to the LLM per page; produces `dict[entity_name, list[record]]`. Cache: `.{schema}.json`.
5. **Export** (`src/extract/xlsx.py`, openpyxl) — `Document` → `.xlsx` (one sheet per table/page); custom `dict` → `.{schema}.xlsx` (one sheet per entity). Deterministic, no LLM.

Data models (`src/models.py`): `Document` → `Page[]` → `PageElement` = `Title | Text | TableBlock` (Pydantic v2 discriminated union via `type` field). `element_from_dict()` tolerates legacy/alternate type names (`plain_text`→Text, `markdown_table`→TableBlock).

Cost tracking (`src/cost.py`): singleton `CostTracker`, accumulates OCR/classification/extraction cost+tokens across a run, printed as a summary and saved to `.cost.xlsx`.

`parse.py` exposes both the CLI and the `AngloDoc` SDK class (chainable: `.ocr().classify().parse_tables().refine_tables().to_xlsx()`, plus optional `.extract_custom().to_custom_xlsx()`). See `PIPELINE.md` for the full service-contract writeup and rationale, including why LLM/deterministic responsibilities are split this way.

### Prompt architecture (custom extraction)
```
system_prompt = _SYSTEM_PROMPT (fixed, in src/extract/__init__.py — generic anti-hallucination rules)
              + schema field definitions (from the .md file — fields only, no domain instructions)

user_prompt   = domain context (--context, or per-schema entries in schemas/contexts.txt)
              + classified document text (page-by-page, tables pre-structured as columns+rows)
```
Keep domain-specific extraction hints in `schemas/contexts.txt` / `--context`, not in the schema `.md` files or `_SYSTEM_PROMPT` — this separation is intentional so schemas stay reusable and provider-agnostic rules stay in one place.

### Schemas (`schemas/`, `schemas/tabelas/`)
Seven entities extracted per document, each a plain-field `.md` definition: `collar` (furo header metadata), `coordinate` (S/W + elevation), `assay` (Au/As/S grades per sample), `recovery` (core recovery %), `rocha` (lithology intervals), `estrutura` (schistosity/borehole-axis angle), `survey` (deviation log). Domain hints for each live in `schemas/contexts.txt` and are baked into `usages/run_all_pdfs.py`'s `SCHEMAS` list.

### Post-processing chain (`usages/`)
`run_all_pdfs.py` runs OCR→classify→parse→export→custom-extraction for every schema, then chains, in order: `refine_codes_llm.py` (LLM-assisted lithology code normalization → `*_1.json/xlsx`) → `minor.py` (extracts sub-intervals from `rocha` → `.minor.json/xlsx`) → `consolidate_xlsx.py` (flattens per-page sheets into one sheet with `arquivo`+`pagina` columns, `output/mistral/*` → `output/xlsx/*`).

Standalone, read-only QA scripts (run manually, none mutate source outputs):
- `validar_tudo.py` — checks extracted values exist somewhere in the OCR markdown (formatting differences ignored).
- `validar_formatacao.py` — stricter: checks *formatting* correctness against the markdown (decimals vs. thousands separators, `"null"` strings, swapped S/W coordinates, furo-name format drift).
- `quality_score.py` — domain rule validation across all processed PDFs → `output/quality_report.xlsx`.
- `diagnostico.py` — read-only survey across xlsx+md outputs → `output/diagnostico_furos.md`.

`normalizar_xlsx.py` and `pos_processamento.py` are the exception — they write normalized/corrected data. `normalizar_xlsx.py` rewrites `output/xlsx/` **in place** (lowercase, dates, thousands separators, `L-NNN` furo names, and text-that-is-a-number → number; the numeric coercion is per *value*, never per column — `inclinacao` holds 1995 `horizontal` cells and `s1` holds `bif`/`x3`). `pos_processamento.py` writes copies to `output/xlsx_pos/` (or `--out`), never overwriting `output/xlsx/`.

### `pos_processamento.py` — the seven steps
```
0   load the OCR markdown (pages.json) — raw material for step 5
1   open every XLSX of the PDF in memory; collect all furo names
2   furo-name normalization (dominant PDF prefix → L-NNN) + mode of coordinates per furo
3   apply corrections: divergent coordinate → furo mode; decimal format; 3-decimal elevation (as a NUMBER)
3a  restore collar Profundidade the model converted to meters (value ≈ PROFUNDIDADE × 0.3048, or ≈ survey bottom × 0.3048 when the header number is unreadable)
3b  GROUP BY FURO — coordinate decides, collar mirrors (see below)
4   missing elevation → 9999 sentinel
5   unit (feet/meters) → unidade_<field> column (see below)
6   normalize survey rumo_verdadeiro
```
Step order matters: 3b runs **after** the coordinate mode correction and **before** unit detection. Grouping earlier loses the unit columns and the mode fix; grouping later finds `coordinate` already merged by the legacy 3b and cannot undo it.

### Grouping by furo — step 3b
`collar` and `coordinate` read the **same borehole header**, so they are one record per *furo*, not per page. Extraction runs page by page, so a 6-folha furo yields 6 records, in two shapes that split the corpus roughly in half: **(A)** every folha repeats the header (374 furos in collar, 362 in coordinate), differing only by OCR noise (`S89°20'41"W` vs `889°20'41"W`, the `S` read as `8`); **(B)** only the first is filled and the rest carry a blank form — the OCR reads bare labels (`ELEVAÇÃO`, `PROFUNDIDADE` with no value), 349 / 346 furos.

**Coordinate decides** (3 fields, groups cleanly); **collar mirrors** it (13 fields — any single noisy one would block the row). Two rows of the same furo merge when, field by field: equal → merge; one empty → merge (the non-empty value wins); different values → do **not** merge. `None`/`""` is empty; **`9999` is a value**, not empty. In collar, fields that diverge inside a group resolve by mode, each logged. `pagina` becomes a range (`2 A 7`), which `pages_of` already parses.

**Contiguity is mandatory.** The legacy 3b keyed on `(furo, S, W, elevacao)` with no positional check: `R-809` in `826 - 880` appears on pages **1-5 and again on 418-421** with identical values, and collapsed into a single `1 A 421` row. Folhas of one furo are neighbouring pages — a gap > 2 starts a new block.

**The forward-fill is gone.** The legacy 3b copied the elevation from a filled folha into a blank one (`R-435`, `R_379_438` pages 2-3), producing a row asserting "page 3 has elevation 115.224" when page 3 says nothing about elevation. It patched over the structural problem; with one row per furo there is no empty row to fill. (Its visible symptom was left-aligned cells: all 24 `left`-aligned elevations were exactly the rows with an empty `coordenada_s`.)

**Orphan collar folhas.** On a blank-header folha the model sometimes returns `{}` for coordinate (not even the furo name) while collar still reads the name, so that folha had no coordinate group to mirror. It now joins the group of the **same furo on an adjacent page** and the page range grows in both files — only the range changes on the coordinate side; no value is invented.

### Furo-name correction — `output/xlsx_pos_nfuro/` (human-reviewed)
Normalization only fixes the *format*; a well-formed but wrong name (`B-708`, `R-2437`, `E. 473`) needs a person.
1. `usages/diagnostico_nfuro.py <stem> [folder]` → `output/diagnostico_furo_<stem>.csv` (`pagina, furo_atual, folhas, correcao_sugerida, confianca, motivo`). Signals: the FOLHA number wins (folha N right after folha N-1 of another furo continues it, unless the previous is "folha 1 de 1"); non-dominant prefix (letter-only swap = `alta`); wrong digit count. Never suggests a non-dominant prefix. If the CSV exists it writes `_novo.csv` — it never overwrites human decisions without `--force`.
2. A person reviews the CSV. Optional value fixes go in `output/correcoes_valor_<stem>.csv` (per row by page+sample, or per furo with `pagina=*`; `valor_errado=fundo` targets the survey bottom of a no-survey furo).
3. `usages/aplica_nfuro.py <stem> [folder]` copies `output/xlsx/`, renames per page in every schema (uppercase), re-groups the survey, applies value fixes and only then runs `pos_processamento` → `output/xlsx_pos_nfuro/<stem>/`. **Correction must precede grouping**: renaming the final output leaves one furo split across rows (the hand-made 15/09 `R_379_438` had 7 furos with duplicated survey collars for exactly this reason).
The diagnostic reads names from collar only, so a name wrong only in coordinate (`R-2437` where collar says `R-437`) must be added by hand.

Order for a new PDF: `consolidate_xlsx → consolidate_survey → normalizar_xlsx (survey) → pos_processamento → diagnostico_nfuro → review → aplica_nfuro`. `normalizar_xlsx` must come **after** `consolidate_survey`, which rewrites the sheet from JSON.

### Furo names — what still breaks
Step 2 normalizes to `L-NNN` via the PDF's dominant prefix, and `furo_col_of()` covers `nome_do_furo` **and** `bhid`, so survey is included. But `bhid` still comes out wrong: `normalizar_xlsx` runs first and lowercases everything; `nome_do_furo` is protected by `_COL_FURO` (returned uppercase), `bhid` is not. `normalize_furo` then receives `r-700`, matches `^[A-Za-z]{1,4}-\d+$` on its first line and returns it **untouched** — so collar has `R-723` while survey has `r-703`, and the files no longer join on the furo key. Fix: add `bhid` to `_COL_FURO` and make that first rule return `v.upper()`.

**Wrong OCR prefix (`B-708` vs `R-708`) is unsolved** and is the largest remaining noise source. "Adopt the dominant prefix" does not work: `B` appears 173× in `R1 - 196` and 113× in `596 - 660` — a legitimate furo family. The signal that does work is **page adjacency**, measured across the corpus: 68 numbers appear with 2+ prefixes; **60 have touching page blocks** (same furo: `R-708[74-78]` + `B-708[75]`) and **8 are far apart** (genuinely different: `R-12[page 19]` vs `B-12[page 94]`). Implementing it needs two passes (collect name+page, decide the map, rewrite); the current `_normalizar_furo` is per-cell and has no page context.

### Unit detection (feet vs. meters) — `pos_processamento.py`

The XLSX carries only bare numbers, so the unit has to be recovered from the OCR markdown. **The borehole's `PROFUNDIDADE` is the anchor**: whatever unit it declares, every other depth measurement of that furo is in — `De`/`Ate`, assay sample intervals, `survey.depth`. `elevacao` is the sole exception and is always meters (holds across all 31 PDFs; it is written `477.374 m`). The `9999` elevation sentinel means "missing" and gets no unit.

A page votes on three signals, in order of confidence, all of them *positive* evidence only:
1. marker on the page's `PROFUNDIDADE` (canonical anchor);
2. marker in the depth-column **header** — `DE-A (m)`, `INTERVALOS (ft)`. Never `ELEVAÇÃO`, which is always metres and would poison the vote. Agrees with the anchor on 100% of the 2142 corpus pages where both are present;
3. marker glued to the interval values themselves (`238.65m-254.19m`, `0.0'- 2.0'`). Requires a decimal (`783.0'`), because azimuth minutes (`N 16º 21' W`) never carry one and would otherwise vote feet.

Levels 2 and 3 rescue 545 pages that level 1 alone leaves mute (1593 → 1048 of 3535).

Two OCR shapes break level 1 and must be handled when reading `PROFUNDIDADE`: the value lives in **its own table cell** (the rest of the row carries `DIREÇÃO: N23001' E`, whose apostrophe reads as feet), and the labels are sometimes **stacked before their values** (`PROFUNDIDADE / DIREÇÃO / 390.12 m / S24010'52"W`), so a label-only line must be skipped rather than treated as the value.

Resolution order: page vote → mode across the furo's pages (ties break to the PDF's dominant unit) → nearest decided page → PDF-dominant unit. **No default** — a field with no value, or a furo with no evidence anywhere, is left blank rather than guessed.

Markers recognized: `'` `′` `´` `’`, `(ft)`, `(m)`, `m`, `metros`, plus the apostrophe forms Mistral OCR commonly corrupts (`765.0ª`, `602.0º`, `318.0%`, `605,0*`).

Two traps, both hit during development:
- **Do not read absence of an apostrophe in a `De - A` cell as meters.** The OCR drops apostrophes in contiguous blocks — `R_379_438` loses them from page 45 onward, but its `PROFUNDIDADE` stays marked (several pages read `(ft)` explicitly) and the whole document is feet. Absence of the marker is absence of evidence.
- **Do not anchor on the label's line.** The OCR usually splits label and value across lines (`PROFUNDIDADE\n\n391.0'`), so a regex over the label's own line finds no number ~47% of the time.

Cross-check when a document's unit is in doubt: the last interval of a furo ends at its total depth, so `max(De-A) ≈ PROFUNDIDADE` when both share a unit (e.g. `PROFUNDIDADE 222.0' (ft)` ↔ `De-A 48.5 - 222.0`). A ratio near 3.28 instead would mean the intervals are metric while the depth is in feet.

Corpus baseline: feet — `596-660`, `700-727`, `728 A 747`, `DOC`, `R 748-789`, `R1-196`, `R661-699`, `R_204_298`, `R_379_438`, `R_442_523`, `r_298_318`, `790-826`; meters — `3`, `881-R1008`, `FCV`, `FED`, `FMG`, `FPM`, `FPML`, `FRA`, `FSC`, `SEM NOME`; **`826 - 880` is the only genuinely mixed one** (148 pages feet × 176 meters) and is where the per-furo mode actually matters.

### Fixed on 2026-09-22
- `schemas/collar.md` asked for Profundidade "em metros"; now "as written in the document" (+ step 3a for old extractions).
- `format_elev` returned a string → elevations stored as text; now a number.
- `consolidate_survey` compared `NI` case-sensitively; after `normalizar_xlsx` lowercases it, no-survey furos were treated as measured. Now `sintetico()` ignores case.

### The survey `DEPTH=0` row — which source feeds it

The folha carries the direction twice, and the two mean different things:

- the **header** (`DIREÇÃO`, `INCLINAÇÃO`) says how the hole was *started*, at the collar;
- the **TRO-PARI / Sperry-Sun table** says what was *measured* at each depth.

One row, one source: `DEPTH=0` comes from the header, `DEPTH>0` from the table. The defect is that the `DEPTH=0` row gets the table's **first reading** — a measurement taken tens of feet down. Two things go wrong at once: the starting direction, which exists nowhere else, is lost; and one measurement appears twice, at its own depth and at zero, where it was never taken. `R-308`: header `N 71°21' E`, first reading at 70 ft `N 63°00' E`, and the collar row carried `N 63°00' E` — the hole left the surface 8 degrees off. This was the origin of 4 of the 5 points raised in the 2026-10 review.

**Detection is mechanical; the correction is not.** Two conditions together:

```
DEPTH=0 row is IDENTICAL to the first table row
   AND
the furo's header, where legible, says something else
```

The first alone is worthless: a hole that barely deviates in its first 50 ft legitimately has the collar equal to the first reading. On this corpus the first condition alone flagged 318 rows (nearly all false), both together 33.

**Do not let the header fix it automatically.** The header is the part the scan degrades most, and a corrupted header still validates: in `826 - 880` page 388 the degree mark was lost and `N 0°50'37" E` reads as `N 50°37' E` — a perfectly legal rumo. Applying the OCR'd header would swap one wrong value for another, and the error repeats identically across folhas, so "all folhas agree" is no defense either. The 25 rumo corrections of 2026-10-28 were each read off the rendered PDF page by eye.

The **inclination** is the exception and is applied automatically: the header carries the *word* `Horizontal`/`Vertical`, which either survives OCR or does not — it cannot decay into another plausible number. Guarded by: all folhas agree on the word, and the collar value equals the first reading (26 rows).

**What generalizes and what does not.** The detection carries over to any PDF — it compares two rows and a header, and lives in `diagnostico_rumo.py` / `diagnostico_inclinacao.py`. The correction always needs a person at the image. What is specific to these forms is `campos_do_cabecalho()`: it looks for `DIREÇÃO`/`INCLINAÇÃO`/`FURO N.º` and knows these folhas sometimes stack every label before its values. Another mine's form would need that reader adjusted.

**Still open on this corpus:** 282 furos have the collar row identical to the first reading. Only the 33 with a legible contradicting header were verifiable; of those, 25 were genuinely wrong. For the rest the OCR could not read the header, so telling a real copy from a coincidence needs the image, one by one.

### Known bugs found but not fixed
- **`build_custom_xlsx` writes values by position, not by name** (`src/extract/xlsx.py`): the header comes from `rows[0].keys()` and values from `row.values()`; `run_extraction` strips fields outside the schema but never fills missing ones or reorders. In `881 - R1008` recovery page 133 row 12 the LLM returned `Ate` before `De`, and the XLSX recorded `De=113.45, Ate=112.83` — a backwards interval inside 48 otherwise correct rows. 5 pages corpus-wide.
- **`consolidate_xlsx` writes only the first sheet's header** and stacks the rest beneath it without checking columns. 31 XLSX have inconsistent headers across sheets; `700 - 727.xlsx` has **125 distinct headers across 139 sheets**.
- **`_load_md` reads schemas without an encoding** (`src/extract/schema.py`): on Windows it decodes UTF-8 as cp1252, so all 7 schemas' field descriptions reach the LLM mangled (`cÃ³digo do furo`). Fix: `read_text(encoding="utf-8")`.
- **`local_sondagem` is fabricated.** The field does not exist in the documents — in 3407 of 3610 extractions (94%) the word appears nowhere on the page, and 157 furos contradict themselves across folhas (`Subsolo` on one, `Superfície` on the next, identical header). The model likely infers it from `HORIZONTE Nível 600`. Grouping resolves it by mode, which stops the contradiction without making it true.

### Directory layout
- `pdfs/datilografados/`, `pdfs/manuscritos/` — source PDFs (typed vs. handwritten drilling logs).
- `output/mistral/<stem>/` — per-document OCR+classification+extraction cache and raw multi-sheet XLSX.
- `output/xlsx/<stem>/` — consolidated (single-sheet) XLSX per document.
- `output/xlsx_pos/` — post-processed/normalized copies (never the source of truth for re-runs).
- `output/xlsx_pos_nfuro/<stem>/` — same, plus human-reviewed furo-name and value corrections (`aplica_nfuro.py`); inputs `output/diagnostico_furo_<stem>.csv` and `output/correcoes_valor_<stem>.csv` hold the human decisions — do not regenerate them blindly.
- `testes/` — sample PDFs and captured provider outputs used for manual OCR/LLM comparison, not a pytest suite.
