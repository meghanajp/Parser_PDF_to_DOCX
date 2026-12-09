"""
Turns a MinerU result (see mineru_client.MinerUClient.extract) into the
structures docx_builder.build_docx() expects:


    page_sizes : {page_no: {"width": pt, "height": pt}}          (1-based pages)
    elements   : list of dicts (text / image / table), coordinates in PDF points,
                 origin top-left
    unplaced   : list[str]  text that has no position


Element shapes
--------------
text : {"type","page","layer","text","x","y","width","height",
        "line_boxes":[{"text","x","y","w","h"}], "heading":int|None, "bold":bool}
image: {"type","page","layer","x","y","width","height","image": PIL.Image}
table: {"type","page","layer","x","y","width","height",
        "rows","cols","cells":[{"r0","r1","c0","c1","text","header","w","h"}],
        "col_weights":[float,...]}


layer is "body" or "furniture" (page header / footer / page number).
"""
import io
import statistics
from html.parser import HTMLParser
from pathlib import Path
import re
from collections import Counter


from PIL import Image


from config import CROP_RENDER_SCALE, DEBUG


# FURNITURE_TYPES = {"header", "footer", "page_number"}
SKIPPED_DISCARDED = {"aside_text"}          # rotated margin text (e.g. arXiv stamp)
MEDIA_TYPES = {"image", "chart"}
EQUATION_TYPES = {"interline_equation", "equation"}
MAX_IMAGE_PX = 2400

# ----------------------------------------------------------------------------
# new MinerU schema: pages[].blocks[] {type, bbox, content}
# ----------------------------------------------------------------------------
FURNITURE_NAMES = {"header", "footer", "page_number", "page_header", "page_footer", "page-number"}


def _content_text(c):
    if c is None:
        return ""
    if isinstance(c, str):
        return c.strip()
    if isinstance(c, list):
        return "\n".join(t for t in (_content_text(i) for i in c) if t)
    if isinstance(c, dict):
        for k in ("content", "text", "html", "latex"):
            if c.get(k):
                return _content_text(c[k])
    return ""



def _caption_text(value):
    """
    Extract readable text from MinerU caption structures.
    Supports strings, lists, and nested dictionaries.
    """
    if value is None:
        return ""

    if isinstance(value, str):
        return value.strip()

    if isinstance(value, (list, tuple)):
        parts = [_caption_text(item) for item in value]
        return " ".join(part for part in parts if part).strip()

    if isinstance(value, dict):
        # Try the common MinerU text fields first.
        for key in ("text", "content", "latex", "value"):
            if key in value:
                result = _caption_text(value[key])
                if result:
                    return result

        # Some structures store text inside lines/spans.
        for key in ("lines", "spans", "children", "items"):
            if key in value:
                result = _caption_text(value[key])
                if result:
                    return result

    return ""


def _caption_records(value):
    """
    Return caption records as:
        [(caption_text, caption_bbox), ...]

    A caption bbox can be None when MinerU does not provide one.
    """
    records = []

    if value is None:
        return records

    if isinstance(value, str):
        text = value.strip()
        if text:
            records.append((text, None))
        return records

    if isinstance(value, (list, tuple)):
        for item in value:
            records.extend(_caption_records(item))
        return records

    if isinstance(value, dict):
        bbox = value.get("bbox") or value.get("box")
        text = _caption_text(value)

        if text:
            records.append((text, bbox))
            return records

        # Caption may be nested inside another object.
        for key, child in value.items():
            if key not in ("bbox", "box"):
                records.extend(_caption_records(child))

    return records


def _caption_bbox_to_points(bbox, page_width, page_height):
    """
    Convert a MinerU bbox into PDF-point coordinates.

    MinerU layout_struct bboxes in the diagnostic output are
    normalized to the 0..1 page range.
    """
    if not bbox:
        return None

    try:
        if isinstance(bbox, dict):
            x0 = float(bbox.get("x0", bbox.get("left")))
            y0 = float(bbox.get("y0", bbox.get("top")))
            x1 = float(bbox.get("x1", bbox.get("right")))
            y1 = float(bbox.get("y1", bbox.get("bottom")))
        else:
            x0, y0, x1, y1 = map(float, bbox[:4])

        # Normalized coordinates.
        if max(abs(x0), abs(y0), abs(x1), abs(y1)) <= 1.5:
            x0 *= page_width
            x1 *= page_width
            y0 *= page_height
            y1 *= page_height

        return (
            x0,
            y0,
            max(0, x1 - x0),
            max(0, y1 - y0)
        )

    except (TypeError, ValueError, KeyError):
        return None




def _scale_for_page(boxes, w, h):
    """Work out whether bboxes are PDF points, 0..1, 0..1000 or pixels."""
    if not boxes:
        return 1.0, 1.0, "none"
    mx = max(b[2] for b in boxes)
    my = max(b[3] for b in boxes)
    if mx <= 1.5 and my <= 1.5:
        return w, h, "normalised 0..1"
    if mx <= w * 1.02 and my <= h * 1.02:
        return 1.0, 1.0, "points"
    if mx <= 1000 and my <= 1000:
        return w / 1000, h / 1000, "normalised 0..1000"
    return w / mx, h / my, "pixels (guessed)"




def _find_image_name(images, page_no, page_idx, index):
    if index is None:
        return None
    for p in (page_no, page_idx):
        pat = re.compile(rf"^page_{p}_[a-z]+_{index}\.\w+$", re.I)
        for name in images:
            if pat.match(name):
                return name
    return None




def _from_layout(result, renderer):
    struct = result.get("layout_struct") or result.get("layout_middle")
    mid = result.get("layout_middle")
    images = result.get("images") or {}
    mid_pages = {}
    for i, p in enumerate((mid or {}).get("pages") or []):
        mid_pages[int(p.get("page_idx", i))] = p


    sizes = {}
    meta = (((struct.get("extensions") or {}).get("mineru") or {}).get("pages")) or []
    for i, mp in enumerate(meta):
        try:
            sizes[int(mp.get("page_idx", i)) + 1] = {
                "width": float(mp["width_pt"]), "height": float(mp["height_pt"])}
        except (KeyError, TypeError, ValueError):
            pass
    fallback = None


    elements, unplaced, kinds = [], [], Counter()
    for pos, page in enumerate(struct.get("pages") or []):
        page_idx = int(page.get("page_idx", pos))
        page_no = page_idx + 1
        if page_no not in sizes:
            fallback = fallback or renderer.page_sizes()
            sizes[page_no] = fallback[page_no]
        w, h = sizes[page_no]["width"], sizes[page_no]["height"]


        blocks = page.get("blocks") or []
        mblocks = (mid_pages.get(page_idx) or {}).get("blocks") or []
        boxes = [b for b in (_bbox(x.get("bbox")) for x in blocks) if b]
        sx, sy, scale_name = _scale_for_page(boxes, w, h)
        print(f"page {page_no}: {len(blocks)} blocks, bbox scale = {scale_name}")
        ctx = PageCtx(page_no, w, h, images, renderer, None, result.get("output_dir"))


        for i, blk in enumerate(blocks):
            btype = str(blk.get("type", "text")).lower()
            kinds[btype] += 1
            raw = _bbox(blk.get("bbox"))
            box = (raw[0] * sx, raw[1] * sy, raw[2] * sx, raw[3] * sy) if raw else None
            geom = ({"x": box[0], "y": box[1], "width": box[2] - box[0],
                     "height": box[3] - box[1]} if box else {})
            text = _content_text(blk.get("content"))


            index = blk.get("index")
            if index is None and i < len(mblocks):
                index = mblocks[i].get("index")
            img_name = _find_image_name(images, page_no, page_idx, index)


            is_cap = "caption" in btype or "footnote" in btype
            is_table = "table" in btype and not is_cap
            is_eq = ("equation" in btype or "formula" in btype) and not is_cap
            is_img = any(k in btype for k in ("image", "figure", "chart", "picture")) and not is_cap
            layer = "furniture" if btype in FURNITURE_NAMES else "body"


            if is_table or is_eq or is_img:
                if not box:
                    if text:
                        unplaced.append(text)
                    continue
                if is_table and "<t" in text.lower():
                    parsed = parse_html_table(text)
                    if parsed:
                        rows, cols, cells, weights = parsed
                        elements.append({
                            "type": "table",
                            "page": page_no,
                            "layer": layer,
                            **geom,
                            "rows": rows,
                            "cols": cols,
                            "cells": cells,
                            "col_weights": weights
                        })
                        continue

                img = ctx.get_image(img_name, box)

                if img is not None:
                    elements.append({
                        "type": "image",
                        "page": page_no,
                        "layer": layer,
                        "image": img,
                        **geom
                    })

                    # Extract captions attached to this image block
                    caption_items = _caption_records(blk.get("captions"))

                    for caption_text, caption_bbox in caption_items:
                        caption_text = caption_text.strip()

                        if not caption_text:
                            continue

                        elements.append({
                            "type": "text",
                            "page": page_no,
                            "layer": layer,
                            "text": caption_text,
                            "x": geom["x"],
                            "y": geom["y"] + geom["height"] + 3,
                            "width": geom["width"],
                            "height": 14,
                            "heading": None,
                            "bold": False
                        })

                        print(f"IMAGE CAPTION ADDED: {caption_text}")

                elif text:
                    elements.append({
                        "type": "text",
                        "page": page_no,
                        "layer": layer,
                        "text": text,
                        "heading": None,
                        "bold": False,
                        **geom
                    })

                continue


            if not text:
                continue
            if not box:
                unplaced.append(text)
                continue
            is_title = "title" in btype and not is_cap and layer == "body"
            level = blk.get("level") or blk.get("text_level") or 1
            elements.append({"type": "text", "page": page_no, "layer": layer, "text": text,
                             **geom, "heading": min(int(level), 9) if is_title else None,
                             "bold": bool(is_title)})


    print("Block types found:", dict(kinds))
    return sizes, elements, unplaced



# ----------------------------------------------------------------------------
# small helpers
# ----------------------------------------------------------------------------
def _bbox(value):
    """Return (x0, y0, x1, y1) floats or None."""
    try:
        if value is not None and len(value) == 4:
            x0, y0, x1, y1 = (float(v) for v in value)
            if x1 > x0 and y1 > y0:
                return (x0, y0, x1, y1)
    except (TypeError, ValueError):
        pass
    return None




def _is_cjk(ch):
    o = ord(ch)
    return 0x2E80 <= o <= 0x9FFF or 0xAC00 <= o <= 0xD7AF or 0xFF00 <= o <= 0xFFEF




def _join_spans(spans):
    text = ""
    for span in spans or []:
        piece = str(span.get("content") or span.get("text") or "").strip()
        if not piece:
            continue
        if text and not (_is_cjk(text[-1]) or _is_cjk(piece[0])):
            text += " "
        text += piece
    return " ".join(text.split())




def _collect_lines(block):
    """[(text, bbox|None), ...] for a block, descending into sub-blocks (lists etc.)."""
    out = []
    for line in block.get("lines") or []:
        text = _join_spans(line.get("spans"))
        if text:
            out.append((text, _bbox(line.get("bbox"))))
    for sub in block.get("blocks") or []:
        out.extend(_collect_lines(sub))
    if not out and isinstance(block.get("text"), str) and block["text"].strip():
        out.append((" ".join(block["text"].split()), _bbox(block.get("bbox"))))
    return out




def _iter_spans(block):
    for line in block.get("lines") or []:
        for span in line.get("spans") or []:
            yield span
    for sub in block.get("blocks") or []:
        yield from _iter_spans(sub)




# ----------------------------------------------------------------------------
# PDF rendering (only used to crop images / equations MinerU did not ship)
# ----------------------------------------------------------------------------
class PdfRenderer:
    def __init__(self, pdf_path):
        self.pdf_path = str(pdf_path)
        self._pdf = None
        self._page_no = None
        self._img = None
        self._warned = False


    def _doc(self):
        if self._pdf is None:
            import pypdfium2 as pdfium          # pip install pypdfium2
            self._pdf = pdfium.PdfDocument(self.pdf_path)
        return self._pdf


    def page_sizes(self):
        pdf = self._doc()
        sizes = {}
        for i in range(len(pdf)):
            w, h = pdf[i].get_size()
            sizes[i + 1] = {"width": float(w), "height": float(h)}
        return sizes


    def crop(self, page_no, bbox, page_w, page_h):
        try:
            if self._page_no != page_no:
                page = self._doc()[page_no - 1]
                self._img = page.render(scale=CROP_RENDER_SCALE).to_pil().convert("RGB")
                self._page_no = page_no
            img = self._img
            sx, sy = img.width / page_w, img.height / page_h
            box = (
                int(max(0, bbox[0] * sx)),
                int(max(0, bbox[1] * sy)),
                int(min(img.width, bbox[2] * sx)),
                int(min(img.height, bbox[3] * sy)),
            )
            if box[2] <= box[0] or box[3] <= box[1]:
                return None
            return img.crop(box)
        except Exception as exc:                 # missing pypdfium2, bad page, ...
            if not self._warned:
                print(f"WARNING: cannot crop from PDF ({exc}); images may be missing.")
                self._warned = True
            return None




class PageCtx:
    def __init__(self, page_no, width, height, images, renderer, body_h,
                 output_dir=None):

        self.page = page_no
        self.w = width
        self.h = height
        self.images = images or {}
        self.renderer = renderer
        self.body_h = body_h
        self.output_dir = Path(output_dir) if output_dir else None

    def get_image(self, name, bbox):

        img = None

        if name:

            image_name = Path(str(name))

            # 1. Try images returned as in-memory data
            if isinstance(self.images, dict):

                data = self.images.get(image_name.name)

                if data is None:
                    data = self.images.get(str(name))

                if data is not None:
                    try:
                        if isinstance(data, Image.Image):
                            img = data.copy()

                        elif isinstance(data, (bytes, bytearray)):
                            img = Image.open(
                                io.BytesIO(data)
                            ).convert("RGB")

                        elif isinstance(data, (str, Path)):
                            img = Image.open(data).convert("RGB")

                        if img is not None:
                            img.load()

                    except Exception as exc:
                        print(f"WARNING: Cannot load image data {name}: {exc}")

            # 2. Try loading the physical image from output_dir
            if img is None and self.output_dir:

                candidates = [
                    self.output_dir / image_name,
                    self.output_dir / image_name.name,
                    self.output_dir / "images" / image_name.name,
                    self.output_dir.parent / "images" / image_name.name,
                ]

                for candidate in candidates:

                    if candidate.is_file():

                        try:
                            img = Image.open(candidate).convert("RGB")
                            img.load()

                            print(
                                f"Loaded MinerU image: {candidate}"
                            )

                            break

                        except Exception as exc:
                            print(
                                f"WARNING: Cannot open {candidate}: {exc}"
                            )

        # 3. Fallback: crop the original PDF
        if img is None and bbox:

            img = self.renderer.crop(
                self.page, bbox, self.w, self.h
            )

        if img is not None and max(img.size) > MAX_IMAGE_PX:
            img.thumbnail((MAX_IMAGE_PX, MAX_IMAGE_PX))

        return img



# ----------------------------------------------------------------------------
# HTML table -> grid
# ----------------------------------------------------------------------------
class _TableHTML(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self._row = None
        self._cell = None
        self._depth = 0


    @staticmethod
    def _int(value):
        try:
            return max(1, int(str(value).strip()))
        except (TypeError, ValueError):
            return 1


    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "table":
            self._depth += 1
        elif self._depth > 1:                    # nested table: only keep its text
            return
        elif tag == "tr":
            self._row = []
            self.rows.append(self._row)
        elif tag in ("td", "th"):
            if self._row is None:
                self._row = []
                self.rows.append(self._row)
            self._cell = {
                "text": [],
                "rs": self._int(a.get("rowspan")),
                "cs": self._int(a.get("colspan")),
                "header": tag == "th",
            }
            self._row.append(self._cell)
        elif tag == "br" and self._cell is not None:
            self._cell["text"].append("\n")


    def handle_endtag(self, tag):
        if tag == "table":
            self._depth = max(0, self._depth - 1)
        elif self._depth > 1:
            return
        elif tag in ("td", "th"):
            self._cell = None
        elif tag == "tr":
            self._row = None


    def handle_data(self, data):
        if self._cell is not None:
            self._cell["text"].append(data)




def parse_html_table(html):
    """-> (rows, cols, cells, col_weights) or None."""
    if not html or "<t" not in html.lower():
        return None
    parser = _TableHTML()
    try:
        parser.feed(html)
        parser.close()
    except Exception:
        return None


    rows = [r for r in parser.rows if r]
    if not rows:
        return None


    n_rows = len(rows)
    occupied = set()
    cells = []
    for r, row in enumerate(rows):
        c = 0
        for cell in row:
            while (r, c) in occupied:
                c += 1
            r1 = min(n_rows, r + cell["rs"])
            c1 = c + cell["cs"]
            for rr in range(r, r1):
                for cc in range(c, c1):
                    occupied.add((rr, cc))
            raw = "".join(cell["text"])
            text = "\n".join(" ".join(l.split()) for l in raw.split("\n") if l.strip())
            cells.append({"r0": r, "r1": r1, "c0": c, "c1": c1, "text": text,
                          "header": cell["header"], "w": None, "h": None})
            c = c1


    n_cols = max(c["c1"] for c in cells)


    # column weights ~ HTML auto-layout: between "longest word" and "full text"
    weights = []
    for j in range(n_cols):
        vals = []
        for c in cells:
            if c["c0"] == j and c["c1"] - c["c0"] == 1 and c["text"]:
                longest = max(len(w) for w in c["text"].split())
                longest_line = max(len(l) for l in c["text"].split("\n"))
                vals.append((longest + min(longest_line, 60)) / 2.0)
        weights.append(max(vals) if vals else None)
    known = [w for w in weights if w]
    fallback = statistics.median(known) if known else 5.0
    weights = [max(3.0, w or fallback) for w in weights]


    return n_rows, n_cols, cells, weights




# ----------------------------------------------------------------------------
# element builders
# ----------------------------------------------------------------------------
def _heading_level(block, lines, ctx):
    level = block.get("level")
    if isinstance(level, int) and level > 0:
        return min(level, 9)
    heights = [b[3] - b[1] for _, b in lines if b]
    if heights and ctx.body_h:
        ratio = statistics.median(heights) / ctx.body_h
        return 1 if ratio >= 1.6 else 2 if ratio >= 1.25 else 3
    return 1




def _emit_text(block, layer, ctx, out, unplaced):
    lines = _collect_lines(block)
    if not lines:
        return
    text = "\n".join(t for t, _ in lines)
    box = _bbox(block.get("bbox"))
    if box is None:
        boxes = [b for _, b in lines if b]
        if boxes:
            box = (min(b[0] for b in boxes), min(b[1] for b in boxes),
                   max(b[2] for b in boxes), max(b[3] for b in boxes))
    if box is None:
        unplaced.append(text)
        return


    el = {
        "type": "text", "page": ctx.page, "layer": layer, "text": text,
        "x": box[0], "y": box[1], "width": box[2] - box[0], "height": box[3] - box[1],
        "heading": None, "bold": False,
    }
    if all(b for _, b in lines):
        el["line_boxes"] = [
            {"text": t, "x": b[0], "y": b[1], "w": b[2] - b[0], "h": b[3] - b[1]}
            for t, b in lines
        ]
    if str(block.get("type", "")).lower() == "title" and layer == "body":
        el["heading"] = _heading_level(block, lines, ctx)
        el["bold"] = True
    out.append(el)




def _emit_image(block, layer, ctx, out):

    box = _bbox(block.get("bbox"))

    if box is None:
        return False

    # Check image path at block level
    name = (
        block.get("image_path")
        or block.get("img_path")
    )

    # Check nested spans
    if not name:
        for span in _iter_spans(block):

            name = (
                span.get("image_path")
                or span.get("img_path")
            )

            if name:
                break

    img = ctx.get_image(name, box)

    if img is None:
        return False

    out.append({
        "type": "image",
        "page": ctx.page,
        "layer": layer,
        "image": img,
        "x": box[0],
        "y": box[1],
        "width": box[2] - box[0],
        "height": box[3] - box[1],
    })

    return True




def _emit_media(block, layer, ctx, out, unplaced):
    subs = block.get("blocks") or []
    if not subs:
        if not _emit_image(block, layer, ctx, out):
            _emit_text(block, layer, ctx, out, unplaced)
        return
    for sub in subs:
        stype = str(sub.get("type", "")).lower()
        if stype.endswith("_body"):
            if not _emit_image(sub, layer, ctx, out) and not _emit_image(block, layer, ctx, out):
                print(f"WARNING: page {ctx.page}: image not available, skipped.")
        else:
            _emit_text(sub, layer, ctx, out, unplaced)




def _emit_table(block, layer, ctx, out, unplaced):
    for sub in block.get("blocks") or [block]:
        stype = str(sub.get("type", "")).lower()
        if not (stype.endswith("_body") or stype == "table"):
            _emit_text(sub, layer, ctx, out, unplaced)
            continue


        box = _bbox(sub.get("bbox")) or _bbox(block.get("bbox"))
        html = None
        for s in _iter_spans(sub):
            html = s.get("html") or (s.get("content") if "<table" in str(s.get("content", "")) else None)
            if html:
                break


        parsed = parse_html_table(html) if (html and box) else None
        if parsed:
            rows, cols, cells, weights = parsed
            out.append({
                "type": "table", "page": ctx.page, "layer": layer,
                "x": box[0], "y": box[1], "width": box[2] - box[0], "height": box[3] - box[1],
                "rows": rows, "cols": cols, "cells": cells, "col_weights": weights,
            })
        elif not _emit_image(sub, layer, ctx, out):

            # Image path may be present in the parent table block
            if not _emit_image(block, layer, ctx, out):

                print(
                    f"WARNING: Table image not found on page {ctx.page}"
                )

                _emit_text(sub, layer, ctx, out, unplaced)




def _emit_block(block, layer, ctx, out, unplaced):
    btype = str(block.get("type", "text")).lower()
    if btype == "table":
        _emit_table(block, layer, ctx, out, unplaced)
    elif btype in MEDIA_TYPES:
        _emit_media(block, layer, ctx, out, unplaced)
    elif btype in EQUATION_TYPES:
        if not _emit_image(block, layer, ctx, out):
            _emit_text(block, layer, ctx, out, unplaced)     # LaTeX text as last resort
    else:
        _emit_text(block, layer, ctx, out, unplaced)




# ----------------------------------------------------------------------------
# middle.json
# ----------------------------------------------------------------------------
def _median_body_line_height(pdf_info):
    heights = []
    for page in pdf_info:
        for block in page.get("para_blocks") or []:
            if str(block.get("type", "")).lower() == "text":
                for line in block.get("lines") or []:
                    b = _bbox(line.get("bbox"))
                    if b:
                        heights.append(b[3] - b[1])
    return statistics.median(heights) if heights else 10.0




def _from_middle(result, renderer):

    print("_from_middle result type:", type(result))
    print("_from_middle keys:", list(result.keys()))
    print("Images present:", "images" in result)
    print("Images type:", type(result.get("images")))

    pdf_info = result["middle"].get("pdf_info") or []
    if not pdf_info:
        raise RuntimeError("middle.json has no pages (pdf_info is empty).")


    body_h = _median_body_line_height(pdf_info)
    fallback_sizes = None
    page_sizes, elements, unplaced = {}, [], []


    for pos, page in enumerate(pdf_info):
        page_no = int(page.get("page_idx", pos)) + 1
        size = page.get("page_size") or []
        if len(size) == 2 and size[0] and size[1]:
            pw, ph = float(size[0]), float(size[1])
        else:
            if fallback_sizes is None:
                fallback_sizes = renderer.page_sizes()
            pw, ph = fallback_sizes[page_no]["width"], fallback_sizes[page_no]["height"]
        page_sizes[page_no] = {"width": pw, "height": ph}

        for pos, page in enumerate(pdf_info):

            print(f"\nPAGE {pos + 1}")

            print("Page keys:", list(page.keys()))

            print(
                "para_blocks:",
                len(page.get("para_blocks") or [])
            )

            print(
                "preproc_blocks:",
                len(page.get("preproc_blocks") or [])
            )

            print(
                "discarded_blocks:",
                len(page.get("discarded_blocks") or [])
            )


        ctx = PageCtx(
    page_no,
    pw,
    ph,
    result.get("images"),
    renderer,
    body_h,
    result.get("output_dir")
)


        blocks = page.get("para_blocks") or page.get("preproc_blocks") or []
        for block in blocks:
            if isinstance(block, dict):
                _emit_block(block, "body", ctx, elements, unplaced)


        for block in page.get("discarded_blocks") or []:
            btype = str(block.get("type", "")).lower()
            if btype in SKIPPED_DISCARDED:
                continue
            layer = "furniture" if btype in FURNITURE_TYPES else "body"
            _emit_block(block, layer, ctx, elements, unplaced)


    return page_sizes, elements, unplaced




# ----------------------------------------------------------------------------
# content_list.json (fallback; boxes are normalised 0..1000)
# ----------------------------------------------------------------------------
def _from_content_list(result, renderer):

    print("_from_content_list result type:", type(result))
    print("_from_content_list keys:", list(result.keys()))
    print("Images present:", "images" in result)
    
    
    sizes = renderer.page_sizes()
    elements, unplaced = [], []
    ctxs = {}


    for item in result["content_list"]:
        page_no = int(item.get("page_idx", 0)) + 1
        if page_no not in sizes:
            continue
        if page_no not in ctxs:

            ctxs[page_no] = PageCtx(
                page_no,
                sizes[page_no]["width"],
                sizes[page_no]["height"],
                result.get("images"),
                renderer,
                None,
                result.get("output_dir")
            )

        ctx = ctxs[page_no]


        itype = str(item.get("type", "text")).lower()
        text = (item.get("text") or "").strip()
        if not text and item.get("list_items"):
            text = "\n".join(str(t).strip() for t in item["list_items"])


        raw = item.get("bbox")
        box = None
        if raw and len(raw) == 4:
            box = _bbox([raw[0] / 1000 * ctx.w, raw[1] / 1000 * ctx.h,
                         raw[2] / 1000 * ctx.w, raw[3] / 1000 * ctx.h])


        for key in ("image_caption", "table_caption", "image_footnote", "table_footnote"):
            unplaced.extend(str(t).strip() for t in item.get(key) or [] if str(t).strip())


        geom = {}
        if box:
            geom = {"x": box[0], "y": box[1], "width": box[2] - box[0], "height": box[3] - box[1]}


        if itype in MEDIA_TYPES or itype in EQUATION_TYPES or itype == "table":
            if not box:
                continue
            if itype == "table":
                parsed = parse_html_table(item.get("table_body"))
                if parsed:
                    rows, cols, cells, weights = parsed
                    elements.append({"type": "table", "page": page_no, "layer": "body", **geom,
                                     "rows": rows, "cols": cols, "cells": cells,
                                     "col_weights": weights})
                    continue
            img_path = (
                item.get("img_path")
                or item.get("image_path")
            )

            img = ctx.get_image(img_path, box)
            if img is not None:
                elements.append({"type": "image", "page": page_no, "layer": "body",
                                 "image": img, **geom})
            elif text:
                elements.append({"type": "text", "page": page_no, "layer": "body", "text": text,
                                 "heading": None, "bold": False, **geom})
            continue


        if not text:
            continue
        if not box:
            unplaced.append(text)
            continue
        layer = "furniture" if itype in FURNITURE_TYPES else "body"
        level = item.get("text_level")
        elements.append({
            "type": "text", "page": page_no, "layer": layer, "text": text, **geom,
            "heading": min(int(level), 9) if (level and layer == "body") else None,
            "bold": bool(level) and layer == "body",
        })


    return sizes, elements, unplaced




# ----------------------------------------------------------------------------
def describe_layout(result):
    """Structure only (key names, counts, types) -- never document text."""
    from collections import Counter
    out = []
    mid = result.get("middle")
    if isinstance(mid, dict):
        out.append(f"middle top-level keys: {sorted(mid.keys())}")
        pages = mid.get("pdf_info") or []
        out.append(f"pdf_info pages: {len(pages)}")
        for pos, page in enumerate(pages[:3]):
            if not isinstance(page, dict):
                out.append(f" page[{pos}] is a {type(page).__name__}")
                continue
            out.append(f" page[{pos}] keys={sorted(page.keys())}")
            for key in ("para_blocks", "preproc_blocks", "discarded_blocks"):
                val = page.get(key)
                if isinstance(val, list):
                    types = Counter(str(b.get("type")) if isinstance(b, dict) else type(b).__name__
                                    for b in val)
                    out.append(f"   {key}: {len(val)} blocks {dict(types)}")
            blocks = page.get("para_blocks") or page.get("preproc_blocks") or []
            first = next((b for b in blocks if isinstance(b, dict)), None)
            if first:
                out.append(f"   first block keys={sorted(first.keys())}")
                line = next(iter(first.get("lines") or []), None)
                if isinstance(line, dict):
                    out.append(f"   first line keys={sorted(line.keys())}")
                    span = next(iter(line.get("spans") or []), None)
                    if isinstance(span, dict):
                        out.append(f"   first span keys={sorted(span.keys())} type={span.get('type')!r}")
                sub = next(iter(first.get("blocks") or []), None)
                if isinstance(sub, dict):
                    out.append(f"   first sub-block keys={sorted(sub.keys())}")
    cl = result.get("content_list")
    if isinstance(cl, list):
        keys = sorted(cl[0].keys()) if cl and isinstance(cl[0], dict) else None
        out.append(f"content_list: {len(cl)} items, first item keys={keys}")
    return "\n".join(out) or "no layout data"




# def parse_mineru_result(result, pdf_path):
#     renderer = PdfRenderer(pdf_path)
#     page_sizes, elements, unplaced = {}, [], []
#     print("MinerU result keys:", list(result.keys()))
#     middle = (
#         result.get("middle")
#         or result.get("middle_json")
#     )
#     if middle:
#         page_sizes, elements, unplaced = _from_middle(result, renderer)

#     content_list = result.get("content_list")
#     # if not elements and not unplaced and result.get("content_list"):
#     #     print("middle.json gave no content; trying the content list instead.")
#     #     page_sizes, elements, unplaced = _from_content_list(result, renderer)
#     if not elements and content_list:
#         print("Processing MinerU content list...")

#         page_sizes, elements, unplaced = _from_content_list(
#             {"content_list": content_list}, renderer
#         )
#     if not elements and not unplaced:
#         raise RuntimeError(
#             "MinerU result was read, but no text/image/table could be extracted from it.\n"
#             "Structure of the result (no document text):\n" + describe_layout(result))


#     if DEBUG:
#         kinds = {}
#         for e in elements:
#             kinds[e["type"]] = kinds.get(e["type"], 0) + 1
#         print(f"Parsed {len(page_sizes)} pages: {kinds}, unplaced={len(unplaced)}")
#     return page_sizes, elements, unplaced

def parse_mineru_result(result, pdf_path):

    print("PARSER: ENTERED parse_mineru_result()", flush=True)

    renderer = PdfRenderer(pdf_path)
    result["images"] = result.get("images") or {}

    page_sizes, elements, unplaced = {}, [], []

    print("MinerU result keys:", list(result.keys()))

    if result.get("layout_struct") or result.get("layout_middle"):
        page_sizes, elements, unplaced = _from_layout(result, renderer)


    if not elements and not unplaced and result.get("middle"):
        page_sizes, elements, unplaced = _from_middle(result, renderer)

    if not elements and not unplaced and result.get("content_list"):
        print("middle.json gave no content; trying the content list instead.")

        page_sizes, elements, unplaced = _from_content_list(
            result, renderer
        )

    if not elements and not unplaced:
        raise RuntimeError(
            "MinerU result was read, but no text/image/table could be extracted."
        )

    if DEBUG:
        kinds = {}

        for e in elements:
            kinds[e["type"]] = kinds.get(e["type"], 0) + 1

        print(f"Parsed {len(page_sizes)} pages: {kinds}, unplaced={len(unplaced)}")

    return page_sizes, elements, unplaced