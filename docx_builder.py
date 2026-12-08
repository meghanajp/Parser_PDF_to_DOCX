"""
Builds a DOCX in which every PDF element is pinned to its original position:
  * text   -> one Word text frame per original line (still ordinary, editable text)
  * image  -> frame holding an inline picture
  * table  -> floating, real Word table (editable cells)
  * page header/footer content -> real Word header/footer of that page's section


Input comes from mineru_parser.parse_mineru_result().
"""
import io
import statistics
from pathlib import Path


from PIL import ImageFont
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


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
    FONT_FILES,
    BOLD_WIDTH_FACTOR,
)


_TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription",
]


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


_measure_font = None
_measure_loaded = False
_line_ratio = MIN_LINE_RATIO
_width_cache = {}




# ----------------------------------------------------------------------------
# helpers
# ----------------------------------------------------------------------------
def twips(points):
    return int(round(float(points) * 20))




def _is_bold(element):
    return bool(element.get("bold") or element.get("heading"))




def _factor(bold):
    return BOLD_WIDTH_FACTOR if bold else 1.0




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




def exact_spacing(paragraph, points):
    pf = paragraph.paragraph_format
    pf.line_spacing = Pt(points)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY




def shrink_paragraph(paragraph):
    """1 pt paragraph: the anchor the pinned items attach to on each page."""
    reset_paragraph(paragraph)
    exact_spacing(paragraph, 1.0)




def style_run(run, size, bold=False, black=False):
    run.font.name = DEFAULT_FONT
    run.font.size = Pt(size)
    run.font.bold = bool(bold)
    if black:
        run.font.color.rgb = RGBColor(0, 0, 0)




# ----------------------------------------------------------------------------
# font measuring / fitting
# ----------------------------------------------------------------------------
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




def count_lines(text, box_width, size, factor=1.0):
    scale = size / 100.0 * factor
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




def fit_font_size(text, box_width, box_height, factor=1.0):
    """Largest size (0.5 pt steps) whose wrapped text fits the box."""
    text = str(text).strip()


    if not text or box_width <= 0 or box_height <= 0:
        return 10.0


    _load_measure_font()
    usable = box_width * WIDTH_SAFETY
    size = float(MAX_FONT_SIZE)


    while size >= MIN_FONT_SIZE:
        lines = count_lines(text, usable, size, factor)
        if lines * size * _line_ratio <= box_height * HEIGHT_TOLERANCE:
            return size
        size -= 0.5


    return float(MIN_FONT_SIZE)




def fit_single_line(text, box_width, box_height, factor=1.0):
    """Font size so text stays on ONE line inside box_width x box_height."""
    text = str(text).strip()


    if not text or box_width <= 0 or box_height <= 0:
        return 10.0


    _load_measure_font()
    by_width = box_width * WIDTH_SAFETY / max(_width_at_100(text) * factor, 1.0) * 100.0
    by_height = box_height * HEIGHT_TOLERANCE / _line_ratio
    size = round(min(by_width, by_height) * 2) / 2
    return max(MIN_FONT_SIZE, min(size, MAX_FONT_SIZE))




def prepare_text_metrics(items):
    for element in items:
        if element["type"] != "text":
            continue


        w, h = element["width"], element["height"]
        factor = _factor(_is_bold(element))


        if element.get("single_line"):
            size = fit_single_line(element["text"], w, h, factor)
            element["font"] = size
            element["n_lines"] = 1
            element["pitch"] = max(MIN_LINE_RATIO * size, min(h, 1.6 * size))
        else:
            size = fit_font_size(element["text"], w, h, factor)
            n_lines = count_lines(element["text"], w * WIDTH_SAFETY, size, factor)
            element["font"] = size
            element["n_lines"] = n_lines
            element["pitch"] = min(max(h / n_lines, MIN_LINE_RATIO * size), 2.5 * size)




# ----------------------------------------------------------------------------
# page-level helpers
# ----------------------------------------------------------------------------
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
                child["heading"] = None      # only the first line is the Word heading
            out.append(child)


    return out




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




def init_header_footer(section):
    """
    New sections inherit the previous header/footer ("link to previous").
    Unlink every section so a page without header/footer text shows none,
    and keep the empty paragraph at 1 pt so it can't push the body around.
    """
    for part in (section.header, section.footer):
        part.is_linked_to_previous = False
        for paragraph in part.paragraphs:
            for run in list(paragraph.runs):
                run._r.getparent().remove(run._r)
        shrink_paragraph(part.paragraphs[0])




# ----------------------------------------------------------------------------
# frames
# ----------------------------------------------------------------------------
def set_frame(paragraph, x, y, width, height, exact):
    """Pin a paragraph to absolute page coordinates (Word text frame)."""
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




def add_text_frame(doc, element, ctx):
    size = element["font"]
    n_lines = element["n_lines"]
    pitch = element["pitch"]
    heading = element.get("heading")
    bold = _is_bold(element)


    single = n_lines == 1
    if single:
        # Never narrower than the text we are about to write, otherwise Word wraps
        # the last word into the (clipped) second line and it "disappears".
        measured = _width_at_100(element["text"].strip()) * size / 100.0 * _factor(bold)
        width = max(element["width"], measured) * FRAME_SLACK + 4
    else:
        width = element["width"]
    width = max(1.0, min(width, ctx["page_w"]))


    total = n_lines * pitch
    height = total + 2


    # Centre the line box on the original text box.
    y = element["y"] - max(0.0, total - element["height"]) / 2
    y = max(0.0, min(y, ctx["page_h"] - height))
    x = max(0.0, min(element["x"], ctx["page_w"] - width))


    style = f"Heading {min(max(int(heading), 1), 9)}" if heading else "Normal"
    try:
        paragraph = doc.add_paragraph(style=style)
    except KeyError:
        paragraph = doc.add_paragraph()


    reset_paragraph(paragraph)
    exact_spacing(paragraph, pitch)
    set_frame(paragraph, x, y, width, height, exact=single)


    run = paragraph.add_run(element["text"])
    style_run(run, size, bold, black=bool(heading))


    if DEBUG:
        print(f"p{element['page']} {size:5.1f}pt  x={x:6.1f} y={y:6.1f}  {element['text'][:50]!r}")




def add_image_frame(doc, element, ctx):
    if element["width"] <= 0 or element["height"] <= 0:
        return


    width = max(1.0, min(element["width"], ctx["page_w"] - element["x"]))
    height = element["height"] * width / element["width"]
    height = min(height, ctx["page_h"])


    buffer = io.BytesIO()
    element["image"].save(buffer, format="PNG")
    buffer.seek(0)


    paragraph = doc.add_paragraph()
    reset_paragraph(paragraph)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    # +2 pt so rounding can never push the picture onto a second (clipped) line
    set_frame(paragraph, element["x"], element["y"], width + 2, height + 2, exact=False)


    paragraph.add_run().add_picture(buffer, width=Pt(width), height=Pt(height))




# ----------------------------------------------------------------------------
# tables
# ----------------------------------------------------------------------------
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




def estimate_column_widths(cells, cols, total_width, weights=None):
    if weights and len(weights) == cols and sum(weights) > 0:
        # MinerU gives HTML tables without cell geometry: size columns by content.
        total = float(sum(weights))
        return [max(8.0, total_width * w / total) for w in weights]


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




def estimate_row_heights(cells, rows, total_height, need_lines=None):
    heights = []
    for i in range(rows):
        values = [c["h"] for c in cells
                  if c["h"] and c["r0"] == i and c["r1"] - c["r0"] == 1]
        heights.append(statistics.median(values) if values else None)


    if not any(heights) and need_lines:
        heights = [float(n) for n in need_lines]   # rows as tall as their wrapped text


    known = [h for h in heights if h]
    fallback = statistics.median(known) if known else total_height / rows
    heights = [h or fallback for h in heights]


    scale = total_height / sum(heights) if sum(heights) else 1.0
    return [max(6.0, h * scale) for h in heights]




def add_table_frame(doc, element, ctx):
    rows, cols, cells = element["rows"], element["cols"], element["cells"]
    _load_measure_font()


    col_widths = estimate_column_widths(
        cells, cols, element["width"], element.get("col_weights"))


    # how many lines does each row need at a typical table font size?
    probe = min(9.0, TABLE_FONT_CAP)
    need = [1] * rows
    for c in cells:
        if c["text"] and c["r1"] - c["r0"] == 1:
            cw = sum(col_widths[c["c0"]:c["c1"]]) - 2 * CELL_PAD_X
            n = count_lines(c["text"], max(1.0, cw) * WIDTH_SAFETY, probe,
                            _factor(c["header"]))
            need[c["r0"]] = max(need[c["r0"]], n)


    row_heights = estimate_row_heights(cells, rows, element["height"], need)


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
        fits.append(fit_font_size(c["text"], cell_w, cell_h, _factor(c["header"])))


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


    # Word merges two tables that touch; a 1 pt paragraph keeps them separate
    # (and gives the floating table its anchor).
    shrink_paragraph(doc.add_paragraph())




# ----------------------------------------------------------------------------
# page rendering
# ----------------------------------------------------------------------------
def render_page(doc, items, ctx):
    section = doc.sections[-1]
    init_header_footer(section)
    header_used = False
    footer_used = False


    for element in items:
        target = doc


        if element["layer"] == "furniture" and element["type"] in ("text", "image"):
            if element["y"] + element["height"] / 2 < ctx["page_h"] / 2:
                target = section.header
                header_used = True
            else:
                target = section.footer
                footer_used = True


        if element["type"] == "text":
            add_text_frame(target, element, ctx)
        elif element["type"] == "image":
            add_image_frame(target, element, ctx)
        elif element["type"] == "table":
            add_table_frame(doc, element, ctx)


    # anchor paragraph after the pinned frames of the header / footer
    if header_used:
        shrink_paragraph(section.header.add_paragraph())
    if footer_used:
        shrink_paragraph(section.footer.add_paragraph())




def build_docx(page_sizes, elements, unplaced, output_path):
    """
    page_sizes: {page_no: {"width": pt, "height": pt}}
    elements  : see mineru_parser
    unplaced  : list[str] of text without a position
    """
    if not elements and not unplaced:
        raise RuntimeError("Nothing was extracted from the PDF.")
    if not page_sizes:
        raise RuntimeError("No page dimensions available.")


    by_page = {}
    for element in elements:
        by_page.setdefault(element["page"], []).append(element)


    stray = sorted(set(by_page) - set(page_sizes))
    if stray:
        print(f"WARNING: elements on unknown pages {stray} were ignored.")


    doc = Document()
    for paragraph in list(doc.paragraphs):           # start from a truly empty body
        paragraph._element.getparent().remove(paragraph._element)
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
            # The paragraph that closes the previous page is the anchor for that
            # page's pinned items; keep it 1 pt tall.
            shrink_paragraph(doc.paragraphs[-1])


        apply_section(section, ctx)
        render_page(doc, items, ctx)


    # Anchor paragraph for the last page.
    shrink_paragraph(doc.add_paragraph())


    # Text that has no position in the PDF: keep it on a final, normal page.
    if unplaced:
        section = doc.add_section(WD_SECTION.NEW_PAGE)
        shrink_paragraph(doc.paragraphs[-1])
        last = page_sizes[sorted(page_sizes)[-1]]
        apply_section(section, {"page_w": last["width"], "page_h": last["height"]})
        section.left_margin = section.right_margin = Pt(36)
        section.top_margin = section.bottom_margin = Pt(36)
        init_header_footer(section)


        heading = doc.add_paragraph()
        style_run(heading.add_run("Text without a position in the PDF"), 11, bold=True)


        for text in unplaced:
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(4)
            style_run(paragraph.add_run(text), 10)

    print("Before saving DOCX")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    doc.save(str(output_path))

    print("DOCX saved successfully")
    print("DOCX exists:", output_path.exists())
    print("DOCX size:", output_path.stat().st_size)

    print("Returning from build_docx")

    return output_path