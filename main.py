from pathlib import Path
import threading
from mineru_client import MinerUClient
from mineru_parser import parse_mineru_result
from docx_builder import build_docx

_build_lock = threading.Lock()

def run_conversion(pdf_path: Path, out_dir: Path) -> Path:

    print("STEP 1: Entered run_conversion()", flush=True)
    print("PDF PATH:", pdf_path, flush=True)
    print("PDF EXISTS:", Path(pdf_path).exists(), flush=True)

    pdf_path = Path(pdf_path)
    out_dir = Path(out_dir)

    output_docx = out_dir / "converted_document.docx"

    print("STEP 2: Before MinerUClient initialization", flush=True)

    client = MinerUClient()

    print("STEP 3: MinerUClient initialized", flush=True)

    print("STEP 4: Before MinerU extract()", flush=True)

    result = client.extract(pdf_path)

    print("STEP 5: MinerU extract completed", flush=True)

    print("MinerU result keys:", list(result.keys()), flush=True)

    print("Images:", type(result.get("images")), flush=True)
    print("Images content:", str(result.get("images"))[:1000], flush=True)
    print("Output directory:", result.get("output_dir"), flush=True)

    print("STEP 6: Before parse_mineru_result()", flush=True)

    page_sizes, elements, unplaced = parse_mineru_result(
        result, pdf_path
    )

    print("STEP 7: After parse_mineru_result()", flush=True)

    print("Before build_docx call", flush=True)

    output_path = build_docx(
        page_sizes,
        elements,
        unplaced,
        output_docx
    )

    print("STEP 8: After build_docx()", flush=True)
    print("OUTPUT:", output_path, flush=True)

    return output_path