import re
from docling.datamodel.base_models import InputFormat
from docling.datamodel.pipeline_options import (
        PdfPipelineOptions,
        TesseractCliOcrOptions,
        OcrMode,
        AcceleratorDevice,
        AcceleratorOptions,
    )
from docling.document_converter import DocumentConverter, PdfFormatOption
from config import (
    MODEL_PATH,
    OCR_LANGUAGE,
    OCR_PSM,
    TESSERACT_PATH,
    USE_LINE_CELLS,
    INCLUDE_PICTURE_TEXT,
    ADD_MISSED_LINES
)
from docling_core.types.doc import PictureItem, TableItem

def _init_converter() -> DocumentConverter:
    print("Initializing Docling models into RAM (CPU mode)...")
    
    options = PdfPipelineOptions(artifacts_path=str(MODEL_PATH))
    options.do_ocr = True
    options.do_table_structure = True
    options.generate_picture_images = True
    options.images_scale = 2.0

    # Force Docling to use CPU only and limit threads so chatbot isn't affected
    options.accelerator_options = AcceleratorOptions(
        num_threads=4, 
        device=AcceleratorDevice.CPU
    )

    options.ocr_options = TesseractCliOcrOptions(
        lang=OCR_LANGUAGE,
        tesseract_cmd=TESSERACT_PATH,
        psm=OCR_PSM,
        mode=OcrMode.PDF_AWARE_LAYOUT_REGIONS,
    )

    converter = DocumentConverter(
        format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)}
    )
    
    # Optional: Force eager weight loading immediately on startup
    converter.initialize_pipeline(InputFormat.PDF)
    print("Docling models loaded and ready.")
    return converter


# Runs ONCE when main.py is imported by Flask
CONVERTER = _init_converter()


def extract_pdf(target_pdf):

    # print("\nStarting Docling PDF extraction...")

    # options = PdfPipelineOptions(artifacts_path=str(MODEL_PATH))
    # options.do_ocr = True
    # options.do_table_structure = True
    # options.generate_picture_images = True
    # options.images_scale = 2.0

    # options.ocr_options = TesseractCliOcrOptions(
    #     lang=OCR_LANGUAGE,
    #     tesseract_cmd=TESSERACT_PATH,
    #     psm=OCR_PSM,
    #     mode=OcrMode.PDF_AWARE_LAYOUT_REGIONS,
    # )

    # converter = DocumentConverter(
    #     format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)}
    # )

    # result = converter.convert(str(target_pdf))
    result = CONVERTER.convert(str(target_pdf))
    print("Docling extraction completed.")
    return result


# def collect_line_cells(result):

#     pages = {}

#     doc = result.document

#     for element in doc.texts:

#         text = str(element.text or "").strip()

#         if not text:
#             continue

#         # A text element can have multiple provenance entries
#         for prov in element.prov:

#             try:
#                 page_no = int(prov.page_no)

#                 # Retrieve the corresponding page
#                 page = doc.pages[page_no]

#                 page_w = float(page.size.width)
#                 page_h = float(page.size.height)

#                 # Convert bounding box to top-left origin
#                 box = prov.bbox.to_top_left_origin(
#                     page_height=page_h
#                 )

#                 width = float(box.r - box.l)
#                 height = abs(float(box.b - box.t))

#                 if width <= 0 or height <= 0:
#                     continue

#                 cell = {
#                     "text": text,
#                     "x": float(box.l),
#                     "y": float(min(box.t, box.b)),
#                     "w": width,
#                     "h": height
#                 }

#                 if page_no not in pages:
#                     pages[page_no] = {
#                         "width": page_w,
#                         "height": page_h,
#                         "cells": []
#                     }

#                 pages[page_no]["cells"].append(cell)

#             except Exception as e:
#                 print(
#                     f"Error processing page "
#                     f"{getattr(prov, 'page_no', '?')}: {e}"
#                 )

#                 continue

#     return pages



def collect_line_cells(result):
    """
    Every text line Docling read, per page (digital text and OCR), as
    top-left-origin boxes in points. Returns {} if unavailable.
    """
    pages = {}

    for page in getattr(result, "pages", None) or []:
        try:
            page_no = int(page.page_no)
            page_w = float(page.size.width)
            page_h = float(page.size.height)
        except Exception:
            continue

        raw = []
        parsed = getattr(page, "parsed_page", None)
        for source in (getattr(parsed, "textline_cells", None),
                       getattr(page, "cells", None)):
            if source:
                raw = list(source)
                break

        cells = []
        for cell in raw:
            text = str(getattr(cell, "text", "") or "").strip()
            if not text:
                continue
            try:
                box = cell.rect.to_bounding_box().to_top_left_origin(page_height=page_h)
            except Exception:
                continue

            width = float(box.r - box.l)
            height = abs(float(box.b - box.t))
            if width <= 0 or height <= 0:
                continue

            cells.append({"text": text, "x": float(box.l),
                          "y": float(min(box.t, box.b)), "w": width, "h": height})

        if not cells:
            continue

        if (max(c["x"] + c["w"] for c in cells) > page_w * 1.1
                or max(c["y"] + c["h"] for c in cells) > page_h * 1.1):
            print(f"Page {page_no}: line cells are not in page points; ignored.")
            continue

        pages[page_no] = {"width": page_w, "height": page_h, "cells": cells}
    
    return pages


def iter_items(document):
    """Body AND furniture (page headers / footers / page numbers)."""
    kwargs = {}

    for module in ("docling_core.types.doc", "docling_core.types.doc.document"):
        try:
            mod = __import__(module, fromlist=["ContentLayer"])
            layer = mod.ContentLayer
            kwargs["included_content_layers"] = {layer.BODY, layer.FURNITURE}
            break
        except (ImportError, AttributeError):
            continue

    if INCLUDE_PICTURE_TEXT:
        kwargs["traverse_pictures"] = True

    try:
        return list(document.iterate_items(**kwargs))
    except TypeError:
        return list(document.iterate_items())


def layer_name(item):
    layer = getattr(item, "content_layer", None)
    return str(getattr(layer, "value", layer) or "body").lower()


def label_name(item):
    label = getattr(item, "label", None)
    return str(getattr(label, "value", label) or "").lower()

def extract_table_cells(item, document):
    cells = []
    data = getattr(item, "data", None)

    for cell in getattr(data, "table_cells", None) or []:
        bbox = getattr(cell, "bbox", None)
        cells.append({
            "r0": int(cell.start_row_offset_idx),
            "r1": int(cell.end_row_offset_idx),
            "c0": int(cell.start_col_offset_idx),
            "c1": int(cell.end_col_offset_idx),
            "text": str(cell.text or "").strip(),
            "header": bool(getattr(cell, "column_header", False)),
            "w": abs(float(bbox.r - bbox.l)) if bbox is not None else None,
            "h": abs(float(bbox.b - bbox.t)) if bbox is not None else None,
        })

    if not cells:
        try:
            frame = item.export_to_dataframe(doc=document)
        except Exception:
            frame = None

        if frame is not None and not frame.empty:
            for j, name in enumerate(frame.columns):
                cells.append({"r0": 0, "r1": 1, "c0": j, "c1": j + 1,
                              "text": str(name), "header": True,
                              "w": None, "h": None})
            for i, row in enumerate(frame.itertuples(index=False, name=None), 1):
                for j, value in enumerate(row):
                    cells.append({"r0": i, "r1": i + 1, "c0": j, "c1": j + 1,
                                  "text": "" if value is None else str(value),
                                  "header": False, "w": None, "h": None})

    if not cells:
        return [], 0, 0

    rows = max(int(getattr(data, "num_rows", 0) or 0), max(c["r1"] for c in cells))
    cols = max(int(getattr(data, "num_cols", 0) or 0), max(c["c1"] for c in cells))
    return cells, rows, cols

def get_element_bbox(prov, document):
    page = document.pages.get(prov.page_no)

    if page is None or page.size is None:
        return None

    page_width = float(page.size.width)
    page_height = float(page.size.height)

    bbox = prov.bbox.to_top_left_origin(page_height=page_height)

    width = float(bbox.r - bbox.l)
    height = float(bbox.b - bbox.t)

    if width <= 0 or height <= 0:
        return None

    return {
        "page": int(prov.page_no),
        "page_width": page_width,
        "page_height": page_height,
        "x": float(bbox.l),
        "y": float(bbox.t),
        "width": width,
        "height": height,
    }

def split_text_by_prov(text, provs):
    if len(provs) == 1:
        return [(provs[0], text)]

    spans = []
    for prov in provs:
        span = getattr(prov, "charspan", None)
        if not span or span[1] <= span[0] or span[1] > len(text):
            return [(provs[0], text)]
        spans.append(tuple(span))

    if len(set(spans)) < len(spans):
        return [(provs[0], text)]

    parts = []
    for prov, (start, end) in zip(provs, spans):
        piece = text[start:end].strip()
        if piece:
            parts.append((prov, piece))

    return parts or [(provs[0], text)]

def group_cells_into_lines(cells):
    """Merge word-level cells on one visual line; keep separate segments apart."""
    ordered = sorted(cells, key=lambda c: (c["y"] + c["h"] / 2, c["x"]))
    lines = []

    for cell in ordered:
        cy = cell["y"] + cell["h"] / 2
        target = None

        for line in reversed(lines[-3:]):
            same_row = abs(cy - line["cy"]) <= 0.5 * min(cell["h"], line["h"])
            gap = cell["x"] - line["right"]
            if same_row and -2.0 <= gap <= 1.2 * max(cell["h"], line["h"]):
                target = line
                break

        if target is None:
            lines.append({"parts": [cell], "cy": cy, "h": cell["h"],
                          "right": cell["x"] + cell["w"]})
        else:
            target["parts"].append(cell)
            target["right"] = max(target["right"], cell["x"] + cell["w"])

    result = []
    for line in lines:
        parts = sorted(line["parts"], key=lambda c: c["x"])
        x = min(p["x"] for p in parts)
        right = max(p["x"] + p["w"] for p in parts)
        top = min(p["y"] for p in parts)
        bottom = max(p["y"] + p["h"] for p in parts)
        result.append({
            "text": " ".join(p["text"] for p in parts),
            "x": x, "y": top, "w": right - x, "h": bottom - top,
        })

    result.sort(key=lambda l: (l["y"], l["x"]))
    return result

def _strip(text):
    return re.sub(r"[\s\-\u00ad]", "", str(text))

def _inside(cell, element, pad=2.0):
    cx = cell["x"] + cell["w"] / 2
    cy = cell["y"] + cell["h"] / 2
    return (element["x"] - pad <= cx <= element["x"] + element["width"] + pad
            and element["y"] - pad <= cy <= element["y"] + element["height"] + pad)

def attach_line_boxes(elements, page_cells):
    """
    Give each text element its original lines (exact positions), and add
    lines that no element covered (text the layout step missed).
    """
    by_page = {}
    for element in elements:
        by_page.setdefault(element["page"], []).append(element)

    orphans = []
    matched = 0

    for page_no, info in page_cells.items():
        cells = info["cells"]
        page_elements = by_page.get(page_no, [])

        covered = [False] * len(cells)
        used = [False] * len(cells)

        for element in page_elements:
            for i, cell in enumerate(cells):
                if _inside(cell, element):
                    covered[i] = True

        for element in page_elements:
            if element["type"] != "text":
                continue

            members = [i for i, c in enumerate(cells)
                       if not used[i] and _inside(c, element)]
            if not members:
                continue

            lines = group_cells_into_lines([cells[i] for i in members])
            joined = _strip("".join(l["text"] for l in lines))
            target = _strip(element["text"])
            ratio = len(joined) / max(1, len(target))

            if 0.85 <= ratio <= 1.15:
                element["line_boxes"] = lines
                matched += 1
                for i in members:
                    used[i] = True

        if ADD_MISSED_LINES:
            loose = [c for i, c in enumerate(cells) if not covered[i]]
            for line in group_cells_into_lines(loose) if loose else []:
                orphans.append({
                    "type": "text", "page": page_no,
                    "page_width": info["width"], "page_height": info["height"],
                    "x": line["x"], "y": line["y"],
                    "width": line["w"], "height": line["h"],
                    "text": line["text"], "bold": False, "layer": "body",
                    "label": "missed", "level": 1,
                    "order": 10 ** 6 + len(orphans),
                    "line_boxes": [line],
                })

    elements.extend(orphans)
    print(f"Text blocks with exact original lines: {matched}")
    print(f"Missed OCR lines added back: {len(orphans)}")


def collect_elements(document, line_cells):


    print("\nCollecting PDF elements...")

    elements = []
    unplaced = []

    for order, (item, _level) in enumerate(iter_items(document)):

        layer = layer_name(item)
        label = label_name(item)
        provs = list(getattr(item, "prov", None) or [])
        base = {"order": order, "layer": layer, "label": label}

        if isinstance(item, TableItem):

            cells, rows, cols = extract_table_cells(item, document)
            if not cells or not provs:
                continue

            box = get_element_bbox(provs[0], document)
            if box:
                elements.append({**base, **box, "type": "table",
                                 "cells": cells, "rows": rows, "cols": cols})

        elif isinstance(item, PictureItem):

            if not provs:
                continue

            try:
                image = item.get_image(document)
            except Exception as error:
                print("Image extraction failed:", error)
                continue

            if image is None:
                continue

            box = get_element_bbox(provs[0], document)
            if box:
                elements.append({**base, **box, "type": "image",
                                 "image": image.copy()})

        else:

            raw = getattr(item, "text", None) or getattr(item, "orig", None) or ""
            text = str(raw).strip()

            if not text:
                continue

            if not provs:
                unplaced.append(text)
                continue

            level = int(getattr(item, "level", 1) or 1)
            formatting = getattr(item, "formatting", None)
            bold = bool(getattr(formatting, "bold", False))
            marker = ""
            if label == "list_item":
                marker = str(getattr(item, "marker", "") or "").strip()

            for index, (prov, piece) in enumerate(split_text_by_prov(text, provs)):

                box = get_element_bbox(prov, document)

                if box is None:
                    unplaced.append(piece)
                    continue

                if marker and index == 0:
                    piece = f"{marker} {piece}"

                elements.append({**base, **box, "type": "text",
                                 "text": piece, "bold": bold, "level": level})

    has_title = any(e.get("label") == "title" for e in elements)

    for element in elements:
        if element["type"] != "text":
            continue
        if element["label"] == "title":
            element["heading"] = 1
        elif element["label"] == "section_header":
            element["heading"] = max(1, min(9, element["level"] + (1 if has_title else 0)))



    if USE_LINE_CELLS and line_cells:
        attach_line_boxes(elements, line_cells)
    elif USE_LINE_CELLS:
        print("No line cells available; placing text as blocks.")

    print("Text elements:", sum(e["type"] == "text" for e in elements))
    print("Tables:", sum(e["type"] == "table" for e in elements))
    print("Images:", sum(e["type"] == "image" for e in elements))
    print("Text without position:", len(unplaced))

    return elements, unplaced