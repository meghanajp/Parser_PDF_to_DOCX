from pathlib import Path
from config import (
    MODEL_PATH,
    TESSERACT_PATH,
    SAVE_MARKDOWN,
VERIFY_OUTPUT
)
from extraction import extract_pdf, collect_line_cells, collect_elements
from buildDoc import build_docx
from verifyDoc import verify_docx


def run_conversion(pdf_path: Path, out_dir: Path) -> Path:
    target_pdf = Path(pdf_path)
    out_dir = Path(out_dir)


    if not target_pdf.exists():
        raise FileNotFoundError(f"PDF file not found: {target_pdf}")
    if not MODEL_PATH.exists():
        raise FileNotFoundError(f"Docling model directory not found: {MODEL_PATH}")
    if not Path(TESSERACT_PATH).exists():
        raise FileNotFoundError(f"Tesseract executable not found: {TESSERACT_PATH}")


    out_dir.mkdir(parents=True, exist_ok=True)
    output_docx = out_dir / "converted_document.docx"


    result = extract_pdf(target_pdf)            # use the uploaded PDF, not PDF_FILE
    document = result.document


    if SAVE_MARKDOWN:
        (out_dir / "converted_document.md").write_text(
            document.export_to_markdown(), encoding="utf-8")


    elements, unplaced = collect_elements(document, line_cells={})


    build_docx(document, elements, unplaced, output_docx)   # write to this path


    if VERIFY_OUTPUT:
        verify_docx(elements, unplaced, output_docx)


    return output_docx