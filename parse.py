"""AngloDoc SDK — pipeline steps independentes e reutilizáveis.

Uso como SDK:
    from parse import AngloDoc

    doc = AngloDoc()
    doc.ocr("documento.pdf")
    doc.classify(provider="google")
    doc.parse_tables()
    doc.to_xlsx("output.xlsx")

    # Extração custom (opcional):
    result = doc.extract_custom("schemas/borehole.md", provider="google")

Uso como CLI:
    python parse.py documento.pdf --llm google
    python parse.py documento.pdf --llm google --schema schemas/borehole.md
"""

import argparse
import json
import sys
from pathlib import Path
from importlib import import_module

from dotenv import load_dotenv
load_dotenv()

sys.path.insert(0, str(Path(__file__).parent))

from src.models import Document, TableBlock
from src.ocr import run_ocr
from src.llm import parse_pages
from src.extract.tables import parse_table_markdown
from src.extract.xlsx import build_xlsx, build_custom_xlsx
from src.extract.schema import load_schema
from src.extract import run_extraction
from src.cost import track as track_cost

_PROVIDERS = {"openrouter": "src.llm.openrouter", "google": "src.llm.gemini", "runpod": "src.llm.runpod"}


class AngloDoc:
    """Pipeline de documentos em etapas independentes.

    Cada etapa pode ser chamada separadamente. Resultados
    intermediários ficam em .pages, .doc para inspeção.

    Uso:
        doc = AngloDoc()
        doc.ocr("relatorio.pdf")
        doc.classify()
        doc.parse_tables()
        doc.to_xlsx()
    """

    def __init__(self, output_dir: str | None = None):
        self.pdf_path: str | None = None
        self.pages: list[dict] | None = None
        self.doc: Document | None = None
        self.output_dir: str | None = output_dir
        self._last_schema: str = ""

    # ── helpers internos ──────────────────────────────────────────

    def _resolve(self, suffix: str) -> Path:
        """Caminho do arquivo de cache/output."""
        base = Path(self.pdf_path) if self.pdf_path else Path(".")
        if self.output_dir:
            out = Path(self.output_dir)
            out.mkdir(parents=True, exist_ok=True)
            return out / f"{base.stem}{suffix}"
        return base.with_suffix(suffix)

    def _save_doc(self):
        path = self._resolve(".document.json")
        path.write_text(self.doc.model_dump_json(indent=2, exclude_none=True))

    # ── etapa 1: OCR ──────────────────────────────────────────────

    def ocr(self, pdf_path: str, engine: str = "datalab", force: bool = False):
        """Extrai markdown de cada página via OCR.

        Gera .pages.json (cache) e .md (legível).
        """
        self.pdf_path = pdf_path
        pdf = Path(pdf_path)
        if not pdf.exists():
            raise FileNotFoundError(f"Arquivo não encontrado: {pdf}")

        print(f"OCR ({engine}): {pdf}")
        self.pages = run_ocr(
            pdf_path,
            engine=engine,
            force=force,
            pages_path=str(self._resolve(".pages.json")),
            md_path=str(self._resolve(".md")),
        )
        print(f"  {len(self.pages)} páginas extraídas")
        return self

    # ── etapa 2: classificação de layout ──────────────────────────

    def classify(self, provider: str = "google", hint: str = "",
                 force: bool = False, model: str | None = None):
        """Classifica blocos de cada página (title / text / table).

        Gera .document.json (cache). LLM nunca extrai dados de
        tabelas — só identifica onde estão.
        """
        if not self.pages:
            raise RuntimeError("Nenhuma página. Execute .ocr() primeiro.")

        doc_path = self._resolve(".document.json")

        # Clean up partial progress on force
        if force:
            partial = Path(str(doc_path) + ".partial")
            if partial.exists():
                partial.unlink()

        if not force and doc_path.exists():
            print(f"Cache hit: {doc_path}")
            self.doc = Document.model_validate_json(doc_path.read_text())
            return self

        print(f"LLM ({provider}) [{model or 'default'}] :")
        self.doc = parse_pages(
            self.pages,
            provider=provider,
            hint=hint,
            context="",
            doc_path=str(doc_path),
            model=model,
        )
        self._save_doc()
        print(f"  Documento salvo: {doc_path}")
        return self

    # ── etapa 3: extração default de tabelas ──────────────────────

    def parse_tables(self):
        """Parseia blocos table → cabeçalhos + linhas (determinístico).

        Sem LLM. Transforma o markdown bruto em estrutura
        de colunas e linhas para exportação.
        """
        if not self.doc:
            raise RuntimeError("Nenhum documento. Execute .classify() primeiro.")

        for page in self.doc.pages:
            for el in page.elements:
                if isinstance(el, TableBlock) and not el.headers:
                    el.headers, el.rows = parse_table_markdown(el.content)

        n = sum(1 for p in self.doc.pages for e in p.elements
                if isinstance(e, TableBlock) and e.headers)
        self._save_doc()
        print(f"  Tabelas parseadas: {n}")
        return self

    # ── refinamento opcional via hint ─────────────────────────────

    def refine_tables(self, hint: str, provider: str = "google"):
        """Transforma tabelas default segundo uma instrução (LLM).

        Ex: doc.refine_tables("split coluna DE — A em DE e A")
        """
        if not hint or not self.doc:
            return self

        mod = import_module(_PROVIDERS.get(provider, provider))
        for page in self.doc.pages:
            for el in page.elements:
                if not isinstance(el, TableBlock) or not el.content:
                    continue
                system = (
                    "You are a table transformation assistant. "
                    "Given a pipe table and a hint, transform the table according to the hint. "
                    "Keep ALL content, do not add or remove data. "
                    "Keep pipe table format. "
                    f"HINT: {hint}\n\n"
                    "Return ONLY the transformed pipe table, no explanations, no markdown fences."
                )
                raw = mod.extract(system, f"ORIGINAL TABLE:\n{el.content}")
                cleaned = raw.strip().removeprefix("```").removeprefix("json").removesuffix("```").strip()
                if cleaned.startswith("|"):
                    h, r = parse_table_markdown(cleaned)
                    if h and len(h) == len(el.headers) + 1:
                        el.headers = h
                        el.rows = r
                    elif h and len(r) >= len(el.rows) - 1:
                        el.headers = h
                        el.rows = r
        return self

    # ── export default XLSX ───────────────────────────────────────

    def to_xlsx(self, path: str | None = None):
        """Exporta tabelas default para .xlsx (uma aba por página)."""
        if not self.doc:
            raise RuntimeError("Nenhum documento. Execute .classify() primeiro.")
        if not path:
            path = str(self._resolve(".xlsx"))
        build_xlsx(self.doc, path)
        return self

    # ── etapa 4: extração custom (opcional) ───────────────────────

    def extract_custom(self, schema_path: str, provider: str = "google",
                       context: str = "", model: str | None = None) -> dict:
        """Extrai entidades seguindo um schema (LLM).

        Schema pode ser .md (descrições) ou .py (Pydantic).
        Retorna dict {nome_entidade: [registros]}.
        """
        if not self.doc:
            raise RuntimeError("Nenhum documento. Execute .classify() primeiro.")

        schema_name = Path(schema_path).stem
        self._last_schema = schema_name
        schemas, pydantic_models = load_schema(schema_path)
        result = run_extraction(
            self.doc, schemas, pydantic_models,
            provider=provider,
            context=context,
            model=model,
            doc_path=str(self._resolve(".document.json")),
        )
        path = self._resolve(f".{schema_name}.json")
        path.write_text(json.dumps(result, indent=2, ensure_ascii=False))
        print(f"Extração custom: {path}")
        return result

    def to_custom_xlsx(self, data: dict, path: str | None = None):
        """Exporta extração custom para .xlsx (uma aba por entidade)."""
        if not path:
            path = str(self._resolve(f".{self._last_schema}.xlsx"))
        build_custom_xlsx(data, path)

    # ── executar tudo (atalho) ────────────────────────────────────

    def run_all(self, pdf_path: str, engine: str = "mistral",
                provider: str = "google", hint: str = "", context: str = "",
                force: bool = False, schema_path: str | None = None):
        """Executa pipeline completa: OCR → classificação → tabelas → XLSX.

        Equivalente a encadear .ocr().classify().parse_tables().to_xlsx()
        com extração custom opcional.
        """
        self.ocr(pdf_path, engine=engine, force=force)
        self.classify(provider=provider, hint=hint, force=force)
        self.parse_tables()
        self.refine_tables(hint, provider=provider)
        self.to_xlsx()
        if schema_path:
            result = self.extract_custom(schema_path, provider=provider, context=context)
            self.to_custom_xlsx(result)
        return self


# ── CLI (thin) ────────────────────────────────────────────────────


def main():
    ap = argparse.ArgumentParser(description="AngloDoc — PDF → markdown → XLSX")
    ap.add_argument("pdf", type=str, help="Arquivo PDF")
    ap.add_argument("--ocr", choices=["mistral", "marker", "datalab"], default="datalab")
    ap.add_argument("--llm", choices=["openrouter", "google", "runpod"], default="openrouter")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--hint", type=str, default="")
    ap.add_argument("--context", type=str, default="")
    ap.add_argument("--schema", type=str, default=None)
    ap.add_argument("--xlsx", type=str, default=None)
    ap.add_argument("--output", type=str, default=None)
    ap.add_argument("--model", type=str, default=None,
                    help="Override model name (ex: google/gemini-2.5-flash, opencode/deepseek-v4-flash-free)")
    args = ap.parse_args()

    doc = AngloDoc(output_dir=args.output)

    # 1. OCR
    doc.ocr(args.pdf, engine=args.ocr, force=args.force)

    # 2. Classificação de layout
    doc.classify(provider=args.llm, hint=args.hint, force=args.force, model=args.model)

    # 3. Tabelas default
    doc.parse_tables()
    doc.refine_tables(hint=args.hint, provider=args.llm)
    doc.to_xlsx(path=args.xlsx)

    # 4. Extração custom (opcional)
    if args.schema:
        result = doc.extract_custom(args.schema, provider=args.llm, context=args.context, model=args.model)
        doc.to_custom_xlsx(result)

    print()
    tc = track_cost()
    print(tc.summary())

    if args.output:
        cost_path = Path(args.output) / f"{Path(args.pdf).stem}.cost.xlsx"
        tc.to_xlsx(str(cost_path))
        print(f"Cost saved: {cost_path}")


if __name__ == "__main__":
    main()
