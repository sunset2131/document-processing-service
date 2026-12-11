import io
import re
from collections.abc import Iterable, Iterator

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from .errors import ServiceError
from .models import Block, Budget, ParsedDocument

SPECIAL = re.compile(r"([\\\x60*_{}\[\]()<>#+.!|~&:@=\-])")


def escape(text: str) -> str:
    escaped = SPECIAL.sub(r"\\\1", text.replace("\r\n", "\n").replace("\r", "\n"))
    return "\n".join(line.replace("\t", " ").lstrip() for line in escaped.split("\n"))


def table_line(values: Iterable[str]) -> str:
    return "| " + " | ".join(" ".join(escape(value).splitlines()) for value in values) + " |"


def table_heading(headers: list[str]) -> Iterator[str]:
    yield table_line(headers)
    yield "| " + " | ".join("---" for _ in headers) + " |"


def marker(block: Block) -> str:
    name = block.get("alt_text") or block.get("file_name")
    kind = "图片" if block["type"] == "image" else "附件"
    return escape(f"[{kind}: {name}]" if name else f"[{kind}]")


def cell_content(block: Block) -> str:
    pieces = []
    if block["type"] in {"image", "attachment"}:
        name = block.get("alt_text") or block.get("file_name", "")
        return ("图片 " if block["type"] == "image" else "附件 ") + name
    if block.get("text"):
        pieces.append(block["text"])
    pieces.extend(filter(None, (cell_content(child) for child in block.get("children", []))))
    return " ".join(pieces)


def word_rows(table: Block) -> Iterator[str]:
    rows = table.get("children", [])
    columns = set()
    values = []
    for row in rows:
        cells = {}
        for cell in row.get("children", []):
            path = cell["source_location"].get("word_table_path", [])
            if path:
                cells[path[-1]["column_number"]] = cell_content(cell)
        columns.update(cells)
        values.append(cells)
    if not columns:
        return
    numbers = sorted(columns)
    header_is_explicit = rows[0].get("is_header") and not any(row.get("is_header") for row in rows[1:])
    if header_is_explicit:
        yield from table_heading([values[0].get(number, "") for number in numbers])
        values = values[1:]
    else:
        yield from table_heading([f"列 {number}" for number in numbers])
    for cells in values:
        yield table_line(cells.get(number, "") for number in numbers)


def word_lines(blocks: list[Block]) -> Iterator[str]:
    previous_list = False
    for block in blocks:
        kind = block["type"]
        if kind == "paragraph":
            text = escape(block.get("text", "")).strip()
            if not text:
                continue
            if level := block.get("heading_level"):
                yield "#" * level + " " + " ".join(text.splitlines())
            elif block.get("list_kind"):
                if not previous_list:
                    yield ""
                bullet = "-" if block["list_kind"] == "unordered" else f"{block.get('list_ordinal', 1)}."
                indent = "    " * (block.get("list_level", 1) - 1)
                yield f"{indent}{bullet} {' '.join(text.splitlines())}"
                previous_list = True
                continue
            else:
                if previous_list:
                    yield ""
                yield text
        elif kind == "table":
            if previous_list:
                yield ""
            yield from word_rows(block)
        elif kind in {"word_header", "word_footer", "word_textbox"}:
            if previous_list:
                yield ""
            yield from word_lines(block["children"])
        elif kind in {"image", "attachment"}:
            if previous_list:
                yield ""
            yield marker(block)
        previous_list = False
        yield ""


def sheet_lines(blocks: list[Block]) -> Iterator[str]:
    for sheet in blocks:
        if sheet.get("hidden"):
            continue
        yield "## " + " ".join(escape(sheet["source_location"]["sheet_name"]).splitlines())
        yield ""
        visible_rows = []
        columns = set()
        markers = []
        for row in sheet.get("children", []):
            if row["type"] == "attachment":
                markers.append(row)
            elif not row.get("hidden"):
                cells = {
                    coordinate_from_string(c["source_location"]["cell_address"])[0]: c.get("text")
                    or c.get("formula", "")
                    for c in row.get("children", [])
                }
                columns.update(cells)
                visible_rows.append((row["source_location"]["row_number"], cells))
        if columns:
            names = sorted(columns, key=column_index_from_string)
            yield from table_heading(["行号", *names])
            for row_number, cells in visible_rows:
                yield table_line([str(row_number), *(cells.get(name, "") for name in names)])
            yield ""
        for item in markers:
            yield marker(item)
            yield ""


def overlaps(first, second) -> bool:
    return max(first[0], second[0]) < min(first[2], second[2]) and max(first[1], second[1]) < min(
        first[3], second[3]
    )


def contains(outer, inner) -> bool:
    return outer[0] <= inner[0] and outer[1] <= inner[1] and outer[2] >= inner[2] and outer[3] >= inner[3]


def pdf_segments(page: Block) -> Iterator[Block]:
    texts = [block for block in page["children"] if block["type"] == "text"]
    claimed = set()
    insertions = {}
    for table in (block for block in page["children"] if block["type"] == "table"):
        bounds = table["source_location"]["bbox"]
        covered = [
            (idx, line["source_location"]["bbox"])
            for idx, line in enumerate(texts)
            if overlaps(bounds, line["source_location"]["bbox"])
        ]
        if not covered or any(idx in claimed or not contains(bounds, box) for idx, box in covered):
            continue
        rows = table["children"]
        if len(rows) < 2 or not rows[0]["children"] or len({len(row["children"]) for row in rows}) != 1:
            continue
        source_text = "".join("".join(texts[idx]["text"].split()) for idx, _ in covered)
        cell_text = "".join("".join(cell["text"].split()) for row in rows for cell in row["children"])
        if source_text != cell_text:
            continue
        claimed.update(idx for idx, _ in covered)
        insertions[covered[0][0]] = table
    for idx, line in enumerate(texts):
        if idx in insertions:
            yield insertions[idx]
        elif idx not in claimed:
            yield line


def pdf_lines(blocks: list[Block]) -> Iterator[str]:
    for page in blocks:
        if not any(block["type"] == "text" for block in page["children"]):
            continue
        yield f"## 第 {page['source_location']['page_number']} 页"
        yield ""
        for block in pdf_segments(page):
            if block["type"] == "text":
                yield escape(block["text"])
            else:
                rows = block["children"]
                yield from table_heading([f"列 {n}" for n in range(1, len(rows[0]["children"]) + 1)])
                for row in rows:
                    yield table_line(cell["text"] for cell in row["children"])
            yield ""


def render_markdown(document: ParsedDocument, kind: str, budget: Budget) -> str:
    if kind == "txt":
        segments = (escape(line.removesuffix("\n")) for line in io.StringIO(document.text))
    else:
        serialize = {"docx": word_lines, "xlsx": sheet_lines, "pdf": pdf_lines}[kind]
        segments = serialize(document.blocks)
    size = 0
    lines = []
    for line in segments:
        size += len(line.encode("utf-8")) + bool(lines)
        if size > budget.limits.json_bytes:
            raise ServiceError("RESULT_LIMIT_EXCEEDED")
        lines.append(line)
    return "\n".join(lines).strip()
