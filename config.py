"""
Central configuration for the MinerU -> DOCX converter.
Every value can be overridden with an environment variable of the same name
(handy for deployment) -- e.g.  set MINERU_API_URL=http://10.0.0.5:8003
"""
import os
from pathlib import Path

import tempfile




def _env(name, default, cast=str):
    raw = os.getenv(name)
    if raw is None:
        return default
    if cast is bool:
        return raw.strip().lower() in ("1", "true", "yes", "on")
    return cast(raw)

def _writable_dir(preferred):
    for candidate in (preferred, os.path.join(tempfile.gettempdir(),"mineru")):
        try:
            p=Path(candidate)
            p.mkdir(parents=True, exist_ok=True)
            test=p/".w"
            test.write_text("x")
            test.unlink() 
            return p
        except OSError:
            continue
    return Path(tempfile.gettempdir())





# ----------------------------------------------------------------------------
# MinerU server
# ----------------------------------------------------------------------------
# Base URL of the MinerU server your team deployed (no trailing slash needed).
MINERU_API_URL = _env("MINERU_API_URL", "http://172.195.124.216:8003")


# "tasks"      -> POST /v1/tasks, PUT upload, poll GET /v1/tasks/{id}, download
#                 GET /v1/files/{file_id}/content        (the deployed server)
# "file_parse" -> POST /v1/file_parse (sync 200 ZIP, or 202 + polling)
MINERU_API_MODE = _env("MINERU_API_MODE", "tasks")       


MINERU_TIER = _env("MINERU_TIER", "advanced")      # "advanced" or "standard"
MINERU_FORCE_OCR = _env("MINERU_FORCE_OCR", True, bool)   # True -> ocr_mode "ocr", else "auto"


MINERU_POLL_INTERVAL = _env("MINERU_POLL_INTERVAL", 2.0, float)   # seconds
MINERU_TIMEOUT = _env("MINERU_TIMEOUT", 600, int)                 # seconds, whole job
MINERU_REQUEST_TIMEOUT = _env("MINERU_REQUEST_TIMEOUT", 60, int)  # seconds, small calls


# True  -> ignore HTTP(S)_PROXY env vars when talking to MinerU (internal server).
# False -> honour the corporate proxy settings.
MINERU_BYPASS_PROXY = _env("MINERU_BYPASS_PROXY", True, bool)


# Keep a copy of what MinerU returned (ZIP contents) for debugging.
MINERU_SAVE_OUTPUT = _env("MINERU_SAVE_OUTPUT", True, bool)

# Render scale used when an image/equation has to be cropped from the PDF
# (only used if MinerU did not ship the image file). 2.0 ~= 144 dpi.
CROP_RENDER_SCALE = _env("CROP_RENDER_SCALE", 2.0, float)


# ----------------------------------------------------------------------------
# DOCX layout tuning (same names as before -- keep your own tuned values if
# you already had different numbers)
# ----------------------------------------------------------------------------
DEBUG = _env("DEBUG", False, bool)


DEFAULT_FONT = "Arial"
FONT_FILES = {                       # font name (lower case) -> TTF used for measuring
    "arial": "arial.ttf",
    "times new roman": "times.ttf",
    "calibri": "calibri.ttf",
    "liberation sans": "LiberationSans-Regular.ttf",
}


MIN_FONT_SIZE = 5.0
MAX_FONT_SIZE = 40.0
MIN_LINE_RATIO = 1.15       # line height / font size, lower bound
WIDTH_SAFETY = 0.97         # use only this share of a box width when fitting
HEIGHT_TOLERANCE = 1.05     # allow text to be this much taller than its box
FRAME_SLACK = 1.03          # single-line frames are this much wider than the text
BOLD_WIDTH_FACTOR = 1.07    # bold text is measured wider (we measure with the regular face)


CELL_PAD_X = 3.0            # points, table cell margins
CELL_PAD_Y = 1.5
TABLE_FONT_CAP = 10.0       # table text never larger than this

DOCX_MIME="application/vnd.openxmlformats-officedocument.wordprocessingml.document"



#-----------------Debug-----------------------
DEBUG_DIR = _writable_dir(_env("MINERU_OUTPUT_DIR", "/app/debug/mineru"))
MINERU_OUTPUT_DIR=str(DEBUG_DIR)
GENERATED_DOCS_DIR=_env("OUTPUT","/app/generated_docx")