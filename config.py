from pathlib import Path

# MODEL_PATH = Path(r"E:\RFP\OCR\Final\models\docling_models")
# TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

#Docker configurations
BASE_DIR = Path(__file__).resolve().parent
MODEL_PATH = BASE_DIR / "models" / "docling_models"
TESSERACT_PATH = "/usr/bin/tesseract"


DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"



OCR_LANGUAGE = ["eng"]
OCR_PSM = 3

DEFAULT_FONT = "Arial"
MIN_FONT_SIZE = 5.0
MAX_FONT_SIZE = 60.0
TABLE_FONT_CAP = 14.0

USE_LINE_CELLS = True       # pin each original text line (best fidelity)
ADD_MISSED_LINES = True     # add OCR lines the layout step did not assign
SAVE_MARKDOWN = True
INCLUDE_PICTURE_TEXT = False
VERIFY_OUTPUT = True
DEBUG = False

FONT_FILES = {
    "arial": "arial.ttf",
    "times new roman": "times.ttf",
    "calibri": "calibri.ttf",
    "cambria": "cambria.ttc",
    "courier new": "cour.ttf",
    "verdana": "verdana.ttf",
    "tahoma": "tahoma.ttf",
}

WIDTH_SAFETY = 0.97
HEIGHT_TOLERANCE = 1.05
MIN_LINE_RATIO = 1.15
FRAME_SLACK = 1.10          # single-line frames are 10% wider: never wrap
CELL_PAD_X = 3.0
CELL_PAD_Y = 1.0