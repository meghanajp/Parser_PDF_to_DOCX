from docx import Document
import re

def _strip(text):
    return re.sub(r"[\s\-\u00ad]", "", str(text))

def verify_docx(elements, unplaced, output_docx):
    doc = Document(str(output_docx))

    chunks = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)

    haystack = _strip("".join(chunks))

    missing = []

    def check(*variants):
        variants = [_strip(v) for v in variants if _strip(v)]
        if variants and not any(v in haystack for v in variants):
            missing.append(variants[0])

    total = 0

    for element in elements:
        if element["type"] == "text":
            total += 1
            joined = "".join(l["text"] for l in element.get("line_boxes", []))
            check(element["text"], joined)
        elif element["type"] == "table":
            for cell in element["cells"]:
                if cell["text"]:
                    total += 1
                    check(cell["text"])

    for text in unplaced:
        total += 1
        check(text)

    print("\n========== VERIFICATION ==========")
    print("Text pieces checked :", total)
    print("Text pieces missing :", len(missing))
    for text in missing[:15]:
        print("  MISSING:", text[:90])