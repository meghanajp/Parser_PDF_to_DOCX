import io
from pathlib import Path
import statistics
from config import (
    DEFAULT_FONT,
    MIN_LINE_RATIO,
    WIDTH_SAFETY,
    DEBUG,
    FRAME_SLACK,
    CELL_PAD_Y,
    CELL_PAD_X,
    TABLE_FONT_CAP,
    MIN_FONT_SIZE,
    HEIGHT_TOLERANCE,
    MAX_FONT_SIZE,
    FONT_FILES

)
from PIL import ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

_TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription",
]

_measure_font = None
_measure_loaded = False
_line_ratio = MIN_LINE_RATIO
_width_cache = {}

def get_page_dimensions(document):
    sizes = {}

    for page_no, page in document.pages.items():
        if page.size is None:
            continue
        sizes[int(page_no)] = {
            "width": float(page.size.width),
            "height": float(page.size.height),
        }

    if not sizes:
        raise RuntimeError("No page dimensions found in Docling document.")

    return sizes

def neutralize_style(style, black=False, bold=None):
    style.font.name = DEFAULT_FONT
    if black:
        style.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        style.font.bold = bold
        style.font.italic = False

    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is not None:
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            rfonts.attrib.pop(qn(f"w:{attr}"), None)

    pf = style.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.keep_with_next = False
    pf.keep_together = False
    pf.widow_control = False

def prepare_styles(doc):
    neutralize_style(doc.styles["Normal"])
    doc.styles["Normal"].paragraph_format.line_spacing = 1.0

    for level in range(1, 10):
        try:
            neutralize_style(doc.styles[f"Heading {level}"], black=True, bold=True)
        except KeyError:
            pass          

def order_page_elements(items, page_height):
    body = [e for e in items if e["layer"] != "furniture"]
    furniture = [e for e in items if e["layer"] == "furniture"]

    top = sorted((e for e in furniture if e["y"] + e["height"] / 2 < page_height / 2),
                 key=lambda e: (e["y"], e["x"]))
    bottom = sorted((e for e in furniture if e["y"] + e["height"] / 2 >= page_height / 2),
                    key=lambda e: (e["y"], e["x"]))

    return top + body + bottom

def expand_lines(items):
    """Text blocks that have original line boxes become one item per line."""
    out = []

    for element in items:
        boxes = element.get("line_boxes")

        if element["type"] != "text" or not boxes:
            out.append(element)
            continue

        for k, box in enumerate(boxes):
            child = {**element,
                     "text": box["text"],
                     "x": box["x"], "y": box["y"],
                     "width": max(1.0, box["w"]), "height": max(1.0, box["h"]),
                     "single_line": True}
            child.pop("line_boxes", None)
            if k > 0:
                child["heading"] = None
            out.append(child)

    return out

def fit_font_size(text, box_width, box_height):
    """Largest size (0.5 pt steps) whose wrapped text fits the box."""
    text = str(text).strip()

    if not text or box_width <= 0 or box_height <= 0:
        return 10.0

    _load_measure_font()
    usable = box_width * WIDTH_SAFETY
    size = float(MAX_FONT_SIZE)

    while size >= MIN_FONT_SIZE:
        lines = count_lines(text, usable, size)
        if lines * size * _line_ratio <= box_height * HEIGHT_TOLERANCE:
            return size
        size -= 0.5

    return float(MIN_FONT_SIZE)

def _load_measure_font():
    global _measure_font, _measure_loaded, _line_ratio

    if _measure_loaded:
        return _measure_font

    _measure_loaded = True
    wanted = FONT_FILES.get(DEFAULT_FONT.strip().lower())
    candidates = ([wanted] if wanted else []) + [
        "arial.ttf",
        "LiberationSans-Regular.ttf",
        "DejaVuSans.ttf",
    ]

    for candidate in candidates:
        try:
            _measure_font = ImageFont.truetype(candidate, 100)
            ascent, descent = _measure_font.getmetrics()
            _line_ratio = max(MIN_LINE_RATIO, (ascent + descent) / 100.0)
            return _measure_font
        except OSError:
            continue

    print("WARNING: no TTF font found for measuring; using rough estimate.")
    return None


def _width_at_100(text):
    cached = _width_cache.get(text)
    if cached is not None:
        return cached

    font = _load_measure_font()
    width = len(text) * 50.0 if font is None else float(font.getlength(text))
    _width_cache[text] = width
    return width

def fit_single_line(text, box_width, box_height):
    """Font size so `text` stays on ONE line inside box_width x box_height."""
    text = str(text).strip()

    if not text or box_width <= 0 or box_height <= 0:
        return 10.0

    _load_measure_font()
    by_width = box_width * WIDTH_SAFETY / max(_width_at_100(text), 1.0) * 100.0
    by_height = box_height * HEIGHT_TOLERANCE / _line_ratio
    size = min(by_width, by_height)
    size = round(size * 2) / 2
    return max(MIN_FONT_SIZE, min(size, MAX_FONT_SIZE))

def count_lines(text, box_width, size):
    scale = size / 100.0
    space_width = _width_at_100(" ") * scale
    total = 0

    for paragraph in text.split("\n"):
        words = paragraph.split()

        if not words:
            total += 1
            continue

        lines = 1
        current = 0.0

        for word in words:
            word_width = _width_at_100(word) * scale

            if current and current + space_width + word_width <= box_width:
                current += space_width + word_width
            else:
                if current:
                    lines += 1
                if word_width > box_width > 0:
                    lines += int(word_width // box_width)
                    current = word_width % box_width
                else:
                    current = word_width

        total += lines

    return total

def prepare_text_metrics(items):
    for element in items:
        if element["type"] != "text":
            continue

        w, h = element["width"], element["height"]

        if element.get("single_line"):
            size = fit_single_line(element["text"], w, h)
            element["font"] = size
            element["n_lines"] = 1
            element["pitch"] = max(MIN_LINE_RATIO * size, min(h, 1.6 * size))
        else:
            size = fit_font_size(element["text"], w, h)
            n_lines = count_lines(element["text"], w * WIDTH_SAFETY, size)
            element["font"] = size
            element["n_lines"] = n_lines
            element["pitch"] = min(max(h / n_lines, MIN_LINE_RATIO * size), 2.5 * size)

def shrink_paragraph(paragraph):
    """1 pt paragraph: the anchor the pinned items attach to on each page."""
    reset_paragraph(paragraph)
    exact_spacing(paragraph, 1.0)  

def apply_section(section, ctx):
    section.page_width = Pt(ctx["page_w"])
    section.page_height = Pt(ctx["page_h"])
    section.orientation = (
        WD_ORIENT.LANDSCAPE if ctx["page_w"] > ctx["page_h"] else WD_ORIENT.PORTRAIT
    )
    section.left_margin = Pt(0)
    section.right_margin = Pt(0)
    section.top_margin = Pt(0)
    section.bottom_margin = Pt(0)
    section.header_distance = Pt(0)
    section.footer_distance = Pt(0)   

def exact_spacing(paragraph, points):
    pf = paragraph.paragraph_format
    pf.line_spacing = Pt(points)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY

def add_text_frame(doc, element, ctx):
    size = element["font"]
    n_lines = element["n_lines"]
    pitch = element["pitch"]
    heading = element.get("heading")

    single = n_lines == 1
    width = element["width"] * FRAME_SLACK + 4 if single else element["width"]
    width = max(1.0, min(width, ctx["page_w"] - element["x"]))

    total = n_lines * pitch
    height = total + 2

    # Centre the line box on the original text box.
    y = element["y"] - max(0.0, total - element["height"]) / 2
    y = max(0.0, min(y, ctx["page_h"] - height))
    x = max(0.0, min(element["x"], ctx["page_w"] - width))

    try:
        paragraph = doc.add_paragraph(style=f"Heading {heading}" if heading else "Normal")
    except KeyError:
        paragraph = doc.add_paragraph()

    reset_paragraph(paragraph)
    exact_spacing(paragraph, pitch)
    set_frame(paragraph, x, y, width, height, exact=single)

    run = paragraph.add_run(element["text"])
    style_run(run, size, element.get("bold") or bool(heading), black=bool(heading))

    if DEBUG:
        print(f"p{element['page']} {size:5.1f}pt  x={x:6.1f} y={y:6.1f}  {element['text'][:50]!r}")

def set_tblpr(table, tag, attrs=None, children=None):
    """Insert/replace a w:tblPr child in schema order (Word is strict)."""
    tbl_pr = table._tbl.tblPr

    for old in tbl_pr.findall(qn(f"w:{tag}")):
        tbl_pr.remove(old)

    element = OxmlElement(f"w:{tag}")
    for key, value in (attrs or {}).items():
        element.set(qn(f"w:{key}"), str(value))
    for child_tag, child_attrs in children or []:
        child = OxmlElement(f"w:{child_tag}")
        for key, value in child_attrs.items():
            child.set(qn(f"w:{key}"), str(value))
        element.append(child)

    my_index = _TBLPR_ORDER.index(tag)
    for child in tbl_pr:
        name = child.tag.split("}")[1]
        if name in _TBLPR_ORDER and _TBLPR_ORDER.index(name) > my_index:
            child.addprevious(element)
            return

    tbl_pr.append(element)

def estimate_column_widths(cells, cols, total_width):
    widths = []

    for j in range(cols):
        values = [c["w"] for c in cells
                  if c["w"] and c["c0"] == j and c["c1"] - c["c0"] == 1]
        widths.append(statistics.median(values) if values else None)

    known = [w for w in widths if w]
    fallback = statistics.median(known) if known else total_width / cols
    widths = [w or fallback for w in widths]

    scale = total_width / sum(widths) if sum(widths) else 1.0
    return [max(8.0, w * scale) for w in widths]


def estimate_row_heights(cells, rows, total_height):
    heights = []

    for i in range(rows):
        values = [c["h"] for c in cells
                  if c["h"] and c["r0"] == i and c["r1"] - c["r0"] == 1]
        heights.append(statistics.median(values) if values else None)

    known = [h for h in heights if h]
    fallback = statistics.median(known) if known else total_height / rows
    heights = [h or fallback for h in heights]

    scale = total_height / sum(heights) if sum(heights) else 1.0
    return [max(6.0, h * scale) for h in heights]

def add_table_frame(doc, element, ctx):
    rows, cols, cells = element["rows"], element["cols"], element["cells"]

    col_widths = estimate_column_widths(cells, cols, element["width"])
    row_heights = estimate_row_heights(cells, rows, element["height"])

    table = doc.add_table(rows=rows, cols=cols)

    try:
        table.style = "Table Grid"
    except Exception:
        pass

    table.autofit = False

    # Floating table pinned to the page.
    set_tblpr(table, "tblpPr", {
        "leftFromText": 0, "rightFromText": 0,
        "topFromText": 0, "bottomFromText": 0,
        "vertAnchor": "page", "horzAnchor": "page",
        "tblpX": twips(element["x"]), "tblpY": twips(element["y"]),
    })
    set_tblpr(table, "tblOverlap", {"val": "overlap"})
    set_tblpr(table, "tblW", {"w": twips(sum(col_widths)), "type": "dxa"})
    set_tblpr(table, "tblCellMar", children=[
        ("top", {"w": twips(CELL_PAD_Y), "type": "dxa"}),
        ("left", {"w": twips(CELL_PAD_X), "type": "dxa"}),
        ("bottom", {"w": twips(CELL_PAD_Y), "type": "dxa"}),
        ("right", {"w": twips(CELL_PAD_X), "type": "dxa"}),
    ])

    for j, width in enumerate(col_widths):
        table.columns[j].width = Pt(width)

    for i, row in enumerate(table.rows):
        row.height = Pt(row_heights[i])
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        for j, cell in enumerate(row.cells):
            cell.width = Pt(col_widths[j])

    fits = []
    for c in cells:
        if not c["text"]:
            continue
        cell_w = sum(col_widths[c["c0"]:c["c1"]]) - 2 * CELL_PAD_X
        cell_h = sum(row_heights[c["r0"]:c["r1"]]) - 2 * CELL_PAD_Y
        fits.append(fit_font_size(c["text"], cell_w, cell_h))

    font_size = statistics.median(fits) if fits else 9.0
    font_size = max(MIN_FONT_SIZE, min(font_size, TABLE_FONT_CAP))

    for c in cells:
        try:
            target = table.cell(c["r0"], c["c0"])
            if c["r1"] - c["r0"] > 1 or c["c1"] - c["c0"] > 1:
                try:
                    target = target.merge(table.cell(c["r1"] - 1, c["c1"] - 1))
                except Exception:
                    target = table.cell(c["r0"], c["c0"])
        except IndexError:
            continue

        paragraph = target.paragraphs[0]
        reset_paragraph(paragraph)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE

        if c["text"]:
            style_run(paragraph.add_run(c["text"]), font_size, bold=c["header"])

def reset_paragraph(paragraph):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    pf.keep_with_next = False
    pf.keep_together = False
    pf.widow_control = False

def twips(points):
    return int(round(float(points) * 20))

_PPR_AFTER_FRAMEPR = (
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
    "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
    "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
    "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
    "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
    "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
    "w:pPrChange",
)

def set_frame(paragraph, x, y, width, height, exact):
    """
    Pin a paragraph to absolute page coordinates (Word text frame).
    Still ordinary, editable text in Word.
    """
    ppr = paragraph._p.get_or_add_pPr()

    for old in ppr.findall(qn("w:framePr")):
        ppr.remove(old)

    frame = OxmlElement("w:framePr")
    frame.set(qn("w:w"), str(twips(width)))
    frame.set(qn("w:h"), str(twips(height)))
    frame.set(qn("w:hRule"), "exact" if exact else "atLeast")
    frame.set(qn("w:hSpace"), "0")
    frame.set(qn("w:vSpace"), "0")
    frame.set(qn("w:wrap"), "around")
    frame.set(qn("w:vAnchor"), "page")
    frame.set(qn("w:hAnchor"), "page")
    frame.set(qn("w:x"), str(twips(x)))
    frame.set(qn("w:y"), str(twips(y)))

    ppr.insert_element_before(frame, *_PPR_AFTER_FRAMEPR)

def add_image_frame(doc, element, ctx):
    width = max(1.0, min(element["width"], ctx["page_w"] - element["x"]))
    height = element["height"] * width / element["width"]

    buffer = io.BytesIO()
    element["image"].save(buffer, format="PNG")
    buffer.seek(0)

    paragraph = doc.add_paragraph()
    reset_paragraph(paragraph)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    set_frame(paragraph, element["x"], element["y"], width, height, exact=False)

    paragraph.add_run().add_picture(buffer, width=Pt(width), height=Pt(height))



def render_page(doc, items, ctx):

    section = doc.sections[-1]

    header=None
    footer=None

    for element in items:

        target =doc
        if element["layer"] == "furniture" and element["type"] in ("text", "image"):
            in_top_half = element["y"] +element["height"]/2 < ctx["page_h"] /2

            if in_top_half:
                if header is None:
                    header=section.header
                    header.is_linked_to_previous = False
                    shrink_paragraph(header.paragraphs[0])
                target = header
            else:
                if footer is None:
                    footer =section.footer
                    footer.is_linked_to_previous=False
                    shrink_paragraph(footer.paragraphs[0])
                target = footer

        if element["type"] == "text":
            add_text_frame(target, element, ctx)
        elif element["type"] == "image":
            add_image_frame(target, element, ctx)
        elif element["type"] == "table":
            add_table_frame(doc, element, ctx)  

    for part in (header,footer):
        if part is not None:
            shrink_paragraph(part.add_paragraph())


def style_run(run, size, bold=False, black=False):
    run.font.name = DEFAULT_FONT
    run.font.size = Pt(size)
    run.font.bold = bool(bold)
    if black:
        run.font.color.rgb = RGBColor(0, 0, 0)

def build_docx(document, elements, unplaced, output_path):

    if not elements and not unplaced:
        raise RuntimeError("Nothing was extracted from the PDF.")

    page_sizes = get_page_dimensions(document)

    by_page = {}
    for element in elements:
        by_page.setdefault(element["page"], []).append(element)

    doc = Document()
    prepare_styles(doc)

    for index, page_no in enumerate(sorted(page_sizes)):

        print(f"Generating page {page_no}...")

        size = page_sizes[page_no]
        ctx = {"page_w": size["width"], "page_h": size["height"]}

        items = order_page_elements(by_page.get(page_no, []), size["height"])
        items = expand_lines(items)
        prepare_text_metrics(items)

        if index == 0:
            section = doc.sections[0]
        else:
            section = doc.add_section(WD_SECTION.NEW_PAGE)
            # The new empty paragraph that closes the previous page is the
            # anchor for that page's pinned items; keep it 1 pt tall.
            shrink_paragraph(doc.paragraphs[-1])

        apply_section(section, ctx)
        render_page(doc, items, ctx)

    # Anchor paragraph for the last page.
    shrink_paragraph(doc.add_paragraph())

    # Text Docling found but could not position: keep it on a final page.
    if unplaced:
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        shrink_paragraph(doc.paragraphs[-1])
        last = page_sizes[sorted(page_sizes)[-1]]
        apply_section(section, {"page_w": last["width"], "page_h": last["height"]})
        section.left_margin = section.right_margin = Pt(36)
        section.top_margin = section.bottom_margin = Pt(36)

        heading = doc.add_paragraph()
        style_run(heading.add_run("Text without a position in the PDF"), 11, bold=True)

        for text in unplaced:
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(4)
            style_run(paragraph.add_run(text), 10)

    output_path= Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))

    return doc

