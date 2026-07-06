"""Itera todos os PDFs em pdfs/ e executa extracao completa para todos os schemas.

Uso:
    python usages/run_all_pdfs.py
    python usages/run_all_pdfs.py --ocr mistral --llm openrouter
    python usages/run_all_pdfs.py --pdf pdfs/968_E_977_-_979.pdf  # apenas 1 PDF

Nao altera codigo do projeto (src/, parse.py, schemas/).
"""

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from parse import AngloDoc

# ── Schemas e seus contextos ────────────────────────────

SCHEMAS: list[dict] = [
    {
        "path": "schemas/collar.md",
        "name": "collar",
        "context": "Cabecalho do furo: identificacao, profundidade, orientacao, datas. Um registro por pagina.",
    },
    {
        "path": "schemas/coordinate.md",
        "name": "coordinate",
        "context": "Coordenadas S/W e elevacao do colar. Extraia apenas digitos e o ponto decimal. Remova separadores de milhar (pontos que agrupam milhares).",
    },
    {
        "path": "schemas/tabelas/assay.md",
        "name": "assay",
        "context": "Teores Au/As/S por amostra. Coluna INTERVALOS contem inicio-fim de cada amostra. Multiplos intervalos na celula = registros separados.",
    },
    {
        "path": "schemas/tabelas/recovery.md",
        "name": "recovery",
        "context": "Percentual de recuperacao (0-100) por intervalo. Aparece como 'Recuperacao: X%' no texto.",
    },
    {
        "path": "schemas/tabelas/rocha.md",
        "name": "rocha",
        "context": "Litologia: extraia da coluna DE-A (primeira coluna) e sub-divisoes da 'Sintese da descricao'. NAO extraia linhas de amostra (coluna INTERVALOS ou linhas com 'Amostra' / codigo de amostra), NAO extraia intervalos que sao descricao de amostra individual.",
    },
    {
        "path": "schemas/tabelas/estrutura.md",
        "name": "estrutura",
        "context": "Angulo entre xistosidade/aleitamento e eixo do furo. Extraia da coluna S1/S2 ou do texto 'formam angulo de X°'. NAO extraia codigos de rocha (X1, X2, FF, manx) como S1/S2.",
    },
]

SCHEMAS_DIR = Path(__file__).resolve().parent.parent / "schemas"
PDFS_DIR = Path(__file__).resolve().parent.parent / "pdfs"
OUTPUT_BASE = Path(__file__).resolve().parent.parent / "output" / "mistral"


def _resolve_schema(rel_path: str) -> str:
    return str(SCHEMAS_DIR.parent / rel_path)


def run_pdf(pdf_path: Path, ocr: str, llm: str, force: bool = False):
    stem = pdf_path.stem
    output_dir = OUTPUT_BASE / stem
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"\n{'='*60}")
    print(f"PDF: {pdf_path.name}")
    print(f"Output: {output_dir}")
    print(f"{'='*60}")

    # 1. OCR
    doc = AngloDoc(output_dir=str(output_dir))
    doc.ocr(str(pdf_path), engine=ocr, force=force)

    # 2. Classificacao
    doc.classify(provider=llm, force=force)

    # 3. Tabelas default
    doc.parse_tables()
    doc.to_xlsx()

    # 4. Extracao custom para cada schema
    for s in SCHEMAS:
        schema_path = _resolve_schema(s["path"])
        if not Path(schema_path).exists():
            print(f"  Schema nao encontrado: {schema_path} — pulando")
            continue

        print(f"\n  --- Schema: {s['name']} ---")
        try:
            result = doc.extract_custom(
                schema_path,
                provider=llm,
                context=s["context"],
            )
            doc.to_custom_xlsx(result)
            print(f"  OK: {len(result)} paginas extraidas")
        except Exception as e:
            print(f"  ERRO: {e}")

    print(f"\n  Concluido: {stem}")
    print(f"  Resultados em: {output_dir}/")


def main():
    ap = argparse.ArgumentParser(description="Executa pipeline completa para todos os PDFs")
    ap.add_argument("--ocr", choices=["mistral", "marker", "datalab"], default="mistral")
    ap.add_argument("--llm", choices=["openrouter", "google", "runpod"], default="openrouter")
    ap.add_argument("--force", action="store_true", help="Ignora cache")
    ap.add_argument("--pdf", type=str, default=None, help="Apenas um PDF especifico (nome ou caminho)")
    args = ap.parse_args()

    if args.pdf:
        pdf_path = Path(args.pdf)
        if not pdf_path.exists():
            pdf_path = PDFS_DIR / args.pdf
        if not pdf_path.exists():
            print(f"PDF nao encontrado: {args.pdf}")
            sys.exit(1)
        pdfs = [pdf_path]
    else:
        pdfs = sorted(PDFS_DIR.glob("*.pdf"))
        if not pdfs:
            print(f"Nenhum PDF encontrado em {PDFS_DIR}")
            sys.exit(1)

    print(f"OCR: {args.ocr}  |  LLM: {args.llm}  |  {len(pdfs)} PDF(s)")
    print(f"Schemas: {len(SCHEMAS)} ({', '.join(s['name'] for s in SCHEMAS)})")

    for pdf_path in pdfs:
        run_pdf(pdf_path, args.ocr, args.llm, args.force)

    print(f"\n{'='*60}")
    print("TODOS OS PDFS CONCLUIDOS")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
