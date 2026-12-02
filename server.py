import tempfile
import threading
import traceback
from pathlib import Path
from flask import Flask, jsonify, request, Response
from flask_cors import CORS
from config import DOCX_MIME

from main import run_conversion


app = Flask(__name__)
CORS(app)



# Word COM and Docling/OCR are not safe to run concurrently
convert_lock = threading.Lock()




@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"}), 200




@app.route("/api/convert-pdf", methods=["POST"])
def convert_pdf():
    pdf_data = request.get_data()


    if not pdf_data:
        return jsonify({"error": "Empty request body"}), 400
    if not pdf_data.startswith(b"%PDF"):
        return jsonify({"error": "Invalid PDF file"}), 400


    try:
        with tempfile.TemporaryDirectory(prefix="pdf2docx_") as tmp:
            tmp_dir = Path(tmp)
            pdf_path = tmp_dir / "input.pdf"
            out_dir = tmp_dir / "out"
            out_dir.mkdir()


            pdf_path.write_bytes(pdf_data)


            with convert_lock:
                output_docx = run_conversion(pdf_path, out_dir)
                docx_bytes = output_docx.read_bytes()   # read before the temp folder is deleted


        # A real docx is a zip, so it starts with "PK"
        if not docx_bytes.startswith(b"PK"):
            return jsonify({"error": "Generated file is not a valid docx"}), 500


        return Response(
            docx_bytes,
            status=200,
            mimetype=DOCX_MIME,
            headers={
                "Content-Disposition": 'attachment; filename="converted_document.docx"',
                "Content-Length": str(len(docx_bytes)),
            },
        )


    except Exception as error:
        traceback.print_exc()
        return jsonify({"error": str(error)}), 500




if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False, threaded=True)