import math
from pathlib import Path

import pdfplumber
from pdfminer.pdfexceptions import PDFException
from pypdf.errors import PdfReadError

from ..errors import ServiceError
from ..models import Budget, ParsedDocument, location, warning
from ..preview import open_pdf

DIRECTIONS = {0: ("ttb", "ltr"), 90: ("rtl", "ttb"), 180: ("btt", "rtl"), 270: ("ltr", "btt")}


def normalized_crop(pdf_page, plumber_page) -> tuple[float, float, float, float]:
    ml, mb, mr, mt = map(float, pdf_page.mediabox)
    left, bottom, right, top = map(float, pdf_page.cropbox)
    left, right = max(ml, left), min(mr, right)
    bottom, top = max(mb, bottom), min(mt, top)
    if left >= right or bottom >= top:
        raise ServiceError("DOCUMENT_CORRUPT")
    rotation = pdf_page.rotation % 360
    width, height = mr - ml, mt - mb
    points = []
    for x, y in ((left, bottom), (left, top), (right, bottom), (right, top)):
        u, v = x - ml, y - mb
        rotated = {0: (u, height - v), 90: (v, u), 180: (width - u, v), 270: (height - v, width - u)}
        points.append(rotated[rotation])
    xs, ys = zip(*points)
    offset_x, offset_y = plumber_page.mediabox[:2]
    return (min(xs) + offset_x, min(ys) + offset_y, max(xs) + offset_x, max(ys) + offset_y)


def read_page(page, raw_page, number: int, budget: Budget) -> tuple[dict, list[str], list[dict]]:
    crop = normalized_crop(raw_page, page)
    unit = float(raw_page.user_unit)
    if not math.isfinite(unit) or not 0 < unit <= 75_000:
        raise ServiceError("DOCUMENT_CORRUPT")
    visible = page.crop(crop, strict=False)
    origin = location(page_number=number)

    def located(bounds):
        x0, top, x1, bottom = bounds
        return {
            **origin,
            "bbox": [
                round((x0 - crop[0]) * unit, 3),
                round((top - crop[1]) * unit, 3),
                round((x1 - crop[0]) * unit, 3),
                round((bottom - crop[1]) * unit, 3),
            ],
        }

    rotation = raw_page.rotation % 360
    line_dir, char_dir = DIRECTIONS[rotation]
    extracted = visible.extract_text_lines(
        return_chars=False,
        line_dir=line_dir,
        char_dir=char_dir,
        line_dir_rotated=line_dir,
        char_dir_rotated=char_dir,
        line_dir_render="ttb",
        char_dir_render="ltr",
    )
    children = []
    lines = []
    for line in extracted:
        text = line["text"].strip()
        if text:
            budget.add_text(text)
            lines.append(text)
            bounds = tuple(line[key] for key in ("x0", "top", "x1", "bottom"))
            children.append({"type": "text", "text": text, "source_location": located(bounds)})
    warnings = []
    if not lines:
        warnings.append(warning("PDF_PAGE_NO_TEXT", "No extractable text was found on this page.", origin))
    elif not rotation:
        # Keep the text blocks even when tables are recognized. A consumer can use either representation.
        try:
            for table in visible.find_tables():
                rows = []
                for row, values in zip(table.rows, table.extract()):
                    cells = [
                        {
                            "type": "cell",
                            "text": value or "",
                            "source_location": located(box) if box else None,
                        }
                        for box, value in zip(row.cells, values)
                    ]
                    rows.append(
                        {"type": "table_row", "source_location": located(row.bbox), "children": cells}
                    )
                if rows and any(cell["text"] for row in rows for cell in row["children"]):
                    children.append(
                        {"type": "table", "source_location": located(table.bbox), "children": rows}
                    )
        except (IndexError, TypeError, ValueError):
            warnings.append(warning("PDF_TABLE_SKIPPED", "Table structure could not be resolved.", origin))
    return (
        {
            "type": "pdf_page",
            "source_location": origin,
            "page_width": (crop[2] - crop[0]) * unit,
            "page_height": (crop[3] - crop[1]) * unit,
            "children": children,
        },
        lines,
        warnings,
    )


def parse_pdf(path: Path, budget: Budget) -> ParsedDocument:
    blocks = []
    body = []
    warnings = []
    try:
        with open_pdf(path) as raw, pdfplumber.open(path) as pdf:
            budget.pages(len(raw.pages))
            for number, (page, raw_page) in enumerate(zip(pdf.pages, raw.pages, strict=True), 1):
                block, lines, issues = read_page(page, raw_page, number, budget)
                blocks.append(block)
                body.extend(lines)
                warnings.extend(issues)
                page.close()
    except (
        PDFException,
        PdfReadError,
        KeyError,
        ValueError,
        TypeError,
        IndexError,
        OSError,
        OverflowError,
    ) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc
    if not body:
        raise ServiceError("PDF_NO_TEXT_LAYER")
    return ParsedDocument(blocks, "\n".join(body), warnings)
