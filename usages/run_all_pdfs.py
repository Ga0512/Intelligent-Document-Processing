"""Itera todos os PDFs em pdfs/ e executa extracao completa para todos os schemas.
Inclui refine_codes_llm, consolidate_xlsx, transpose, e relatorio de custo + tempo.

Uso:
    python usages/run_all_pdfs.py
    python usages/run_all_pdfs.py --ocr mistral --llm openrouter
    python usages/run_all_pdfs.py --pdf pdfs/596 - 660.pdf
    python usages/run_all_pdfs.py --transpose           # auto-detect
    python usages/run_all_pdfs.py --transpose 2,4,6     # explicito
"""

import argparse
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from parse import AngloDoc
from src.cost import track as cost_tracker

_HERE = Path(__file__).resolve().parent
_PROJECT = _HERE.parent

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
    {
        "path": "schemas/tabelas/survey.md",
        "name": "survey",
        "context": "Levantamento de desvio do furo (azimute/inclinacao por profundidade). TRANSCREVA os numeros exatamente como escritos: nunca converta pes em metros nem o contrario. Inclinacao em grau-minuto-segundo vira decimal com 4 casas (- 82 graus 23' 16\" -> -82.3878), preservando o sinal do documento. Dois cenarios: (1) COM survey (tabela LEVANTAMENTO PELO TRO-PARI na folha): linha inicial DEPTH=0 com INCLINACAO e DIRECAO do cabecalho e TEST_TYPE_CODE = o instrumento (TRO-PARI, nao NI), depois uma linha por leitura da tabela. NAO crie linha terminal na profundidade total quando o levantamento parar antes (cabecalho 937, ultima leitura 850): transcreva so as leituras reais. (2) SEM survey: exatamente 2 linhas, ambas com TEST_TYPE_CODE=NI: DEPTH=0 com INCLINACAO e DIRECAO do cabecalho, e DEPTH=profundidade total do cabecalho repetindo os MESMOS valores de INCLINACAO e RUMO_VERDADEIRO da linha zero. Se o cabecalho NAO trouxer a profundidade total, use o maior valor final ja escrito na pagina: o fim do ultimo intervalo de DE-A ou de recuperacao (ex.: \"267.0' - 273.0' = 57%\" -> 273.0). Isso e leitura do documento, nao calculo. So use null se a pagina nao tiver nenhum intervalo. TEST_TYPE_CODE nunca nulo: sem levantamento medido, use NI.",
    },
]

PDFS_DIR = _PROJECT / "pdfs"
OUTPUT_BASE = _PROJECT / "output" / "mistral"


def _resolve_schema(rel_path: str) -> str:
    return str(_PROJECT / rel_path)


def run_pdf(pdf_path: Path, ocr: str, llm: str, force: bool = False,
            transpose: bool | list[int] | None = None,
            transpose_keywords: list[str] | None = None,
            transpose_threshold: int = 2,
            transpose_mode: str = "flip_top_bottom"):
    stem = pdf_path.stem
    output_dir = OUTPUT_BASE / stem
    output_dir.mkdir(parents=True, exist_ok=True)

    print(f"\n{'='*60}")
    print(f"PDF: {pdf_path.name}")
    print(f"Output: {output_dir}")
    print(f"{'='*60}")

    t0 = time.time()

    # --transpose explicito (paginas): corrige PDF antes do OCR
    actual_pdf = str(pdf_path)
    if isinstance(transpose, list):
        from usages.transpose import transpose_pdf
        corrected = transpose_pdf(str(pdf_path), transpose, mode=transpose_mode)
        # Renomeia pra usar o stem original (evita sufixo _transposed nos outputs)
        actual_pdf = str(Path(f"/tmp/{stem}.pdf"))
        Path(corrected).rename(actual_pdf)
        print(f"Rodando pipeline no PDF corrigido: {actual_pdf}")

    # 1. OCR
    doc = AngloDoc(output_dir=str(output_dir))
    doc.ocr(actual_pdf, engine=ocr, force=force)

    # --transpose auto: detecta paginas ruins e re-OCR
    if transpose is True:
        from usages.transpose import auto_transpose
        auto_transpose(str(output_dir), actual_pdf, engine=ocr,
                       keywords=transpose_keywords, threshold=transpose_threshold)
        doc.pages = json.loads((output_dir / f"{stem}.pages.json").read_text())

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

    elapsed = time.time() - t0

    # 5. refine_codes_llm
    print("\n  --- Refinando codigos de rocha ---")
    try:
        from usages.refine_codes_llm import process as refine_process
        for f in sorted(output_dir.glob("*.rocha.json")):
            if "_1" not in f.stem:
                refine_process(f)
    except Exception as e:
        print(f"  ERRO no refine_codes_llm: {e}")

    # 6. minor (sub-intervalos do tipos_de_rocha)
    print("\n  --- Extraindo sub-intervalos (Minor) ---")
    try:
        from usages.minor import process as minor_process
        # Pode ser {stem}.rocha.json ou {stem_transposed}.rocha.json
        rocha_json = list(output_dir.glob("*.rocha.json"))
        if rocha_json:
            minor_process(rocha_json[0])
    except Exception as e:
        print(f"  ERRO no minor: {e}")

    # 7. consolidate_xlsx
    print("\n  --- Consolidando XLSX ---")
    try:
        from usages.consolidate_xlsx import consolidate as xlsx_consolidate
        xlsx_dst = _PROJECT / "output" / "xlsx" / stem
        for xlsx_path in sorted(output_dir.glob("*.xlsx")):
            out_path = xlsx_dst / xlsx_path.name
            xlsx_consolidate(xlsx_path, out_path, stem)
    except Exception as e:
        print(f"  ERRO no consolidate_xlsx: {e}")

    # 8. Relatorio
    ct = cost_tracker()
    total = ct.total
    ocr_p = ct.ocr_pages
    class_p = ct.classify_pages
    class_tok = ct.classify_tokens_in + ct.classify_tokens_out
    ext_p = ct.extract_pages
    ext_tok = ct.extract_tokens_in + ct.extract_tokens_out
    total_pags = max(ocr_p, 1)

    ct.to_xlsx(str(output_dir / f"{stem}.cost.xlsx"), elapsed=elapsed)

    print(f"\n{'='*60}")
    print(f"  CONCLUIDO: {stem}")
    print(f"  Tempo: {elapsed/60:.1f} min ({elapsed:.0f}s)")
    print("  Custo:")
    print(f"    OCR:     ${ct.ocr_cost:.4f} ({ocr_p}p)")
    print(f"    Class.:  ${ct.classify_cost:.4f} ({class_p}p, {class_tok} tok)")
    print(f"    Extrac.: ${ct.extract_cost:.4f} ({ext_p}p, {ext_tok} tok)")
    print(f"    TOTAL:   ${total:.4f}  |  Media/pag: ${total/total_pags:.4f}")
    print(f"  Resultados: {output_dir}/")
    print(f"{'='*60}")


def _parse_transpose(val: str | None) -> bool | list[int] | None:
    if val is None:
        return None
    val = val.strip()
    if not val:
        return True
    try:
        return [int(p.strip()) for p in val.split(",")]
    except ValueError:
        print(f"Formato invalido para --transpose: '{val}'. Use: --transpose 2,4,6")
        sys.exit(1)


def main():
    ap = argparse.ArgumentParser(description="Executa pipeline completa para todos os PDFs")
    ap.add_argument("--ocr", choices=["mistral", "marker", "datalab"], default="mistral")
    ap.add_argument("--llm", choices=["openrouter", "google", "runpod"], default="openrouter")
    ap.add_argument("--force", action="store_true", help="Ignora cache")
    ap.add_argument("--pdf", type=str, default=None, help="Apenas um PDF especifico (nome ou caminho)")
    ap.add_argument("--transpose", type=str, nargs="?", const="",
                    help="Corrige paginas de ponta cabeca. Ex: --transpose (auto) | --transpose 2,4,6")
    ap.add_argument("--transpose-keywords", type=str, default=None,
                    help="Keywords para auto-detect (separadas por virgula). Ex: 'descricao,furo,profundidade'")
    ap.add_argument("--transpose-threshold", type=int, default=2,
                    help="Minimo de keywords para considerar pagina boa (default: 2)")
    ap.add_argument("--transpose-mode", type=str, default="flip_top_bottom",
                    choices=["flip_top_bottom", "rotate_180"],
                    help="Modo de correcao: flip_top_bottom (180°+espelho) ou rotate_180 (180° so)")
    args = ap.parse_args()
    transpose = _parse_transpose(args.transpose)
    transpose_keywords = args.transpose_keywords.split(",") if args.transpose_keywords else None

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
        run_pdf(pdf_path, args.ocr, args.llm, args.force, transpose,
                transpose_keywords, args.transpose_threshold,
                args.transpose_mode)

    print(f"\n{'='*60}")
    print("TODOS OS PDFS CONCLUIDOS")
    print(f"{'='*60}")


if __name__ == "__main__":
    main()
