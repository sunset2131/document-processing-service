import math
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta

from defusedxml import ElementTree as XML
from defusedxml.common import DefusedXmlException
from openpyxl import load_workbook
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.datetime import from_excel
from openpyxl.utils.exceptions import InvalidFileException

from ..errors import ServiceError
from ..ingest import xml_parse
from ..models import Block, Budget, EmbeddedAttachment, ParsedDocument, location, warning
from ..office import OfficePackage, local_name

R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


@dataclass
class SheetData:
    formula_cache: dict[str, tuple[str, str]] = field(default_factory=dict)
    objects: list[tuple[str | None, dict]] = field(default_factory=list)


def scan_sheets(package: OfficePackage, budget: Budget) -> dict[str, SheetData]:
    try:
        return read_sheets(package, budget)
    except (OSError, XML.ParseError, DefusedXmlException, ValueError, TypeError, KeyError, IndexError) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc


def read_sheets(package: OfficePackage, budget: Budget) -> dict[str, SheetData]:
    result = {}
    with zipfile.ZipFile(package.path) as archive:
        workbook = xml_parse(archive.read(package.main))
        links = package.relationships(archive, package.main)
        sheets = workbook.find("{*}sheets")
        if sheets is None:
            raise ServiceError("DOCUMENT_CORRUPT")
        for sheet in sheets:
            link = links.get(sheet.get(R_ID, ""))
            if link is None or not link.target:
                raise ServiceError("DOCUMENT_CORRUPT")
            if link.kind == "worksheet":
                result[sheet.get("name", "")] = scan_sheet(package, archive, link.target, budget)
    return result


def scan_sheet(package: OfficePackage, archive, part: str, budget: Budget) -> SheetData:
    data = SheetData()
    links = package.relationships(archive, part)
    stack = []
    with archive.open(part) as stream:
        for event, element in XML.iterparse(stream, events=("start", "end"), forbid_dtd=True):
            if event == "start":
                stack.append(element)
                continue
            name = local_name(element.tag)
            if name == "row" and len(stack) == 3 and local_name(stack[-2].tag) == "sheetData":
                for cell in element.iterfind("{*}c"):
                    budget.add("cells", 1, budget.limits.cells)
                    raw = cell.findtext("{*}v")
                    if raw not in (None, "") and cell.find("{*}f") is not None:
                        data.formula_cache[cell.get("r", "")] = (cell.get("t", "n"), raw)
                # A drawing anchor has its own <row>. Keep it intact until the OLE object closes.
                stack[-2].remove(element)
            elif name == "mergeCell":
                x0, y0, x1, y1 = range_boundaries(element.get("ref", ""))
                # openpyxl materializes the merged rectangle even if the XML only stores its anchor.
                budget.add("cells", (x1 - x0 + 1) * (y1 - y0 + 1) - 1, budget.limits.cells)
            elif name == "oleObject":
                rel = links.get(element.get(R_ID, ""))
                data.objects.append((rel.target if rel else None, ole_anchor(element)))
            stack.pop()
    return data


def ole_anchor(element) -> dict:
    anchor = element.find(".//{*}anchor/{*}from")
    if anchor is not None:
        try:
            row = int(anchor.findtext("{*}row", "-1")) + 1
            col = int(anchor.findtext("{*}col", "-1")) + 1
        except ValueError:
            return {}
        if 0 < row <= 1_048_576 and 0 < col <= 16_384:
            return {"row_number": row, "cell_address": f"{get_column_letter(col)}{row}"}
    return {}


def frontend_value(value):
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return f"PT{value.total_seconds():g}S"
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return value


def cached_value(raw, cell, epoch):
    if raw is None:
        return None
    kind, value = raw
    if kind == "b":
        return value == "1"
    if kind not in {"n", ""}:
        return value
    number = float(value) if "." in value or "e" in value.lower() else int(value)
    if is_date_format(cell.number_format):
        return frontend_value(from_excel(number, epoch, timedelta=is_timedelta_format(cell.number_format)))
    return frontend_value(number)


def parse_xlsx(package: OfficePackage, budget: Budget) -> ParsedDocument:
    try:
        scans = scan_sheets(package, budget)
        # Use a file object because upload and embedded payload paths use generated names.
        with package.path.open("rb") as source:
            workbook = load_workbook(source, data_only=False, keep_links=False)
        try:
            result = read_workbook(workbook, scans, budget)
        finally:
            workbook.close()
    except (
        OSError,
        XML.ParseError,
        DefusedXmlException,
        ValueError,
        TypeError,
        KeyError,
        IndexError,
        OverflowError,
        InvalidFileException,
    ) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc
    if not any(sheet.get("children") for sheet in result.blocks):
        raise ServiceError("DOCUMENT_NO_USABLE_CONTENT")
    return result


def read_workbook(workbook, scans: dict[str, SheetData], budget: Budget) -> ParsedDocument:
    blocks = []
    body = []
    embedded = []
    warnings = []
    for sheet in workbook.worksheets:
        position = location(sheet_name=sheet.title)
        data = scans.get(sheet.title, SheetData())
        hidden = sheet.sheet_state != "visible"
        rows: dict[int, Block] = {}
        for (row_index, _), cell in sorted(sheet._cells.items()):
            if cell.value is None:
                continue
            row_hidden = row_index in sheet.row_dimensions and bool(sheet.row_dimensions[row_index].hidden)
            row_location = {**position, "row_number": row_index}
            row = rows.setdefault(
                row_index,
                {
                    "type": "sheet_row",
                    "source_location": row_location,
                    "hidden": row_hidden,
                    "children": [],
                },
            )
            item = {"type": "cell", "source_location": {**row_location, "cell_address": cell.coordinate}}
            if cell.data_type == "f":
                value = cached_value(data.formula_cache.get(cell.coordinate), cell, workbook.epoch)
                expression = cell.value if isinstance(cell.value, str) else getattr(cell.value, "text", None)
                if expression is not None:
                    item["formula"] = expression
            else:
                value = frontend_value(cell.value)
            item["value"] = value
            if value is not None:
                item["text"] = str(value)
                if not hidden and not row_hidden and str(value).strip():
                    budget.add_text(item["text"])
                    body.append(item["text"])
            row["children"].append(item)

        children = list(rows.values())
        for item in sheet_attachments(sheet.title, data, len(embedded)):
            embedded.append(item)
            if "cell_address" not in item.position:
                warnings.append(
                    warning(
                        "XLSX_ATTACHMENT_POSITION_UNAVAILABLE",
                        "An attachment has no usable cell anchor.",
                        position,
                    )
                )
            marker = {
                "type": "attachment",
                "source_location": item.position,
                "attachment_id": item.id,
                **({"file_name": item.name} if item.name else {}),
            }
            children.append(marker)
        ranges = sorted(str(region) for region in sheet.merged_cells.ranges)
        blocks.append(
            {
                "type": "sheet",
                "source_location": position,
                "hidden": hidden,
                "merge_ranges": ranges,
                "children": children,
            }
        )
    return ParsedDocument(blocks, "\n".join(body), warnings, embedded)


def sheet_attachments(sheet_name: str, data: SheetData, offset: int) -> list[EmbeddedAttachment]:
    return [
        EmbeddedAttachment(
            f"att_{offset + idx}",
            part,
            part.rsplit("/", 1)[-1] if part else None,
            location(sheet_name=sheet_name, **anchor),
            True,
        )
        for idx, (part, anchor) in enumerate(data.objects, 1)
    ]


def find_xlsx_attachments(sheets: dict[str, SheetData]) -> list[EmbeddedAttachment]:
    items = []
    for sheet_name, data in sheets.items():
        items.extend(sheet_attachments(sheet_name, data, len(items)))
    return items
