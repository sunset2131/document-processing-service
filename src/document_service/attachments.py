import shutil
import struct
import zipfile
from dataclasses import dataclass
from pathlib import Path

import olefile
from PIL import Image, ImageOps
from pypdf import PdfWriter
from pypdf.errors import PdfReadError
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFError, TTFont
from reportlab.pdfgen import canvas

from .errors import ServiceError
from .ingest import basename
from .models import Budget, EmbeddedAttachment, ParsedDocument, warning
from .office import OfficePackage, detect_hint, inspect_office
from .parsers.xlsx import scan_sheets
from .preview import append_office_pages, append_pages, open_pdf, write_pdf

FATAL = {
    "INPUT_LIMIT_EXCEEDED",
    "RESULT_LIMIT_EXCEEDED",
    "INTERNAL_ERROR",
    "SERVICE_UNAVAILABLE",
    "CONVERSION_ENGINE_FAILED",
}
BODY_LINES_PER_PAGE = 20


@dataclass(frozen=True)
class Payload:
    name: str
    kind: str
    path: Path
    package: OfficePackage | None = None


def decode_native(data: bytes) -> tuple[str, bytes]:
    if len(data) < 10:
        raise ServiceError("DOCUMENT_CORRUPT")
    length, flags = struct.unpack_from("<IH", data)
    if length not in {len(data), len(data) - 4} or flags != 2:
        raise ServiceError("UNSUPPORTED_FORMAT" if flags != 2 else "DOCUMENT_CORRUPT")

    def string(offset):
        end = data.find(b"\0", offset, offset + 32_768)
        if end < 0:
            raise ServiceError("DOCUMENT_CORRUPT")
        return data[offset:end], end + 1

    name, offset = string(6)
    _, offset = string(offset)
    _, offset = string(offset + 8)
    if offset + 4 > len(data):
        raise ServiceError("DOCUMENT_CORRUPT")
    size = struct.unpack_from("<I", data, offset)[0]
    begin = offset + 4
    if not size or begin + size > len(data):
        raise ServiceError("DOCUMENT_CORRUPT")
    try:
        label = name.decode("utf-8")
    except UnicodeDecodeError:
        label = name.decode("cp1252", errors="replace")
    return basename(label), data[begin : begin + size]


def unpack_ole(path: Path, target: Path, maximum: int) -> str | None:
    try:
        with olefile.OleFileIO(str(path)) as compound:
            for stream in ("\x01Ole10Native", "Package"):
                if not compound.exists(stream):
                    continue
                if compound.get_size(stream) > maximum:
                    raise ServiceError("INPUT_LIMIT_EXCEEDED")
                with compound.openstream(stream) as source:
                    data = source.read(maximum + 1)
                if len(data) > maximum:
                    raise ServiceError("INPUT_LIMIT_EXCEEDED")
                label = None
                if stream != "Package":
                    label, data = decode_native(data)
                target.write_bytes(data)
                return label
    except (OSError, ValueError, IndexError, struct.error) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc
    raise ServiceError("UNSUPPORTED_FORMAT")


def prepare_attachment(
    package: OfficePackage, item: EmbeddedAttachment, work: Path, budget: Budget
) -> Payload:
    if not item.part:
        raise ServiceError("UNSUPPORTED_FORMAT")
    payload = work / "payload"
    with (
        zipfile.ZipFile(package.path) as archive,
        archive.open(item.part) as source,
        payload.open("wb") as out,
    ):
        shutil.copyfileobj(source, out, length=64 * 1024)
    name = basename(item.name or "") or item.id
    kind = detect_hint(payload)
    if kind == "ole":
        target = work / "embedded"
        name = unpack_ole(payload, target, budget.limits.part_bytes) or name
        payload = target
        kind = detect_hint(payload)
    if kind == "office":
        child = inspect_office(payload, budget)
        return Payload(name, child.format, payload, child)
    if kind in {"pdf", "png", "jpeg"}:
        return Payload(name, kind, payload)
    raise ServiceError("UNSUPPORTED_FORMAT")


def decode_image(payload: Payload, budget: Budget, *, output: Path | None = None) -> None:
    try:
        with Image.open(payload.path, formats=[{"png": "PNG", "jpeg": "JPEG"}[payload.kind]]) as image:
            if image.width * image.height > budget.limits.image_pixels:
                raise ServiceError("INPUT_LIMIT_EXCEEDED")
            if output is None:
                image.verify()
                return
            rgba = ImageOps.exif_transpose(image).convert("RGBA")
            rgb = Image.new("RGB", rgba.size, "white")
            rgb.paste(rgba, mask=rgba.getchannel("A"))
            page = canvas.Canvas(str(output), pagesize=A4)
            width, height = A4
            scale = min((width - 48) / rgb.width, (height - 48) / rgb.height)
            x, y = rgb.width * scale, rgb.height * scale
            page.drawImage(ImageReader(rgb), (width - x) / 2, (height - y) / 2, width=x, height=y)
            page.showPage()
            page.save()
    except Image.DecompressionBombError as exc:
        raise ServiceError("INPUT_LIMIT_EXCEEDED") from exc
    except (OSError, SyntaxError, ValueError) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc


def attachment_count(items: list[EmbeddedAttachment], budget: Budget) -> None:
    if len(items) > budget.limits.attachments:
        raise ServiceError("INPUT_LIMIT_EXCEEDED")


def metadata(item: EmbeddedAttachment) -> dict:
    return {
        "id": item.id,
        "source_location": item.position,
        "blocks": [],
        "warnings": [],
        **({"file_name": item.name} if item.name else {}),
    }


def attachment_error(item: EmbeddedAttachment, exc: ServiceError) -> dict:
    message = (
        "This attachment is external or its format is unsupported."
        if exc.code == "UNSUPPORTED_FORMAT"
        else exc.detail.message
    )
    return warning(exc.code, message, item.position)


def parse_attachments(
    package: OfficePackage,
    items: list[EmbeddedAttachment],
    workspace: Path,
    budget: Budget,
    parse_document,
    document_info,
) -> list[dict]:
    attachment_count(items, budget)
    result = []
    for item in items:
        entry = metadata(item)
        work = workspace / item.id
        work.mkdir()
        try:
            payload = prepare_attachment(package, item, work, budget)
            entry["file_name"] = payload.name
            if payload.kind in {"png", "jpeg"}:
                decode_image(payload, budget)
                entry["status"] = "metadata_only"
            else:
                parsed: ParsedDocument = parse_document(payload.kind, payload.path, payload.package)
                entry.update(
                    status="parsed",
                    doc=document_info(payload.name, payload.kind, parsed),
                    blocks=parsed.blocks,
                    warnings=parsed.warnings,
                )
        except ServiceError as exc:
            if exc.code in FATAL:
                raise
            entry.update(
                status="skipped" if exc.code == "UNSUPPORTED_FORMAT" else "failed",
                warnings=[attachment_error(item, exc)],
            )
        finally:
            shutil.rmtree(work)
        result.append(entry)
    return result


@dataclass(frozen=True)
class IndexEntry:
    label: str
    anchor: str
    path: Path | None
    pages: int = 0
    failure: str | None = None


def anchor_label(item: EmbeddedAttachment) -> str:
    pos = item.position or {}
    if "sheet_name" in pos:
        return f"{pos['sheet_name']} {pos.get('cell_address', '')}".strip()
    if "block_index" in pos:
        part = pos.get("word_part")
        story = f"Word {part['kind']} {part['section_number']} ({part['variant']})" if part else "Word"
        labels = [f"{story} block {pos['block_index']}"]
        for step in pos.get("word_textbox_path", []):
            labels.extend(word_table_labels(step.get("anchor_table_path", [])))
            label = f"text box {step['textbox_index']}"
            if "block_index" in step:
                label += f" block {step['block_index']}"
            labels.append(label)
        labels.extend(word_table_labels(pos.get("word_table_path", [])))
        if xml_path := pos.get("word_xml_path"):
            labels.append("XML " + ".".join(map(str, xml_path)))
        return " / ".join(labels)
    return "Unknown position"


def word_table_labels(path: list[dict]) -> list[str]:
    labels = []
    for step in path:
        label = f"{step.get('row_number', '')}:{step.get('column_number', '')}"
        if "cell_block_index" in step:
            label += f" block {step['cell_block_index']}"
        labels.append(label)
    return labels


def appendices(
    package: OfficePackage,
    items: list[EmbeddedAttachment],
    workspace: Path,
    budget: Budget,
    soffice: str,
    main_size: int,
) -> list[IndexEntry]:
    attachment_count(items, budget)
    result = []
    total = 0
    staged = main_size
    staging_limit = 2 * budget.limits.pdf_bytes
    for item in items:
        work = workspace / item.id
        work.mkdir()
        name = item.name or item.id
        target = work / "view.pdf"
        try:
            payload = prepare_attachment(package, item, work, budget)
            name = payload.name
            writer = PdfWriter()
            if payload.package is not None:
                if payload.kind == "xlsx":
                    scan_sheets(payload.package, budget)
                append_office_pages(writer, payload.package, work / "conversion", budget, soffice)
            else:
                path = payload.path
                if payload.kind in {"png", "jpeg"}:
                    path = work / "image.pdf"
                    decode_image(payload, budget, output=path)
                try:
                    with open_pdf(path) as reader:
                        append_pages(writer, reader, budget.limits.pages)
                except (PdfReadError, ValueError, TypeError, KeyError) as exc:
                    raise ServiceError("DOCUMENT_CORRUPT") from exc
            remaining = min(staging_limit - staged, budget.limits.pdf_bytes)
            write_pdf(writer, target, budget, maximum=remaining)
            staged += target.stat().st_size
            total += len(writer.pages)
            if total > budget.limits.pages:
                raise ServiceError("RESULT_LIMIT_EXCEEDED")
            result.append(IndexEntry(name, anchor_label(item), target, len(writer.pages)))
        except ServiceError as exc:
            if exc.code in FATAL:
                raise
            result.append(IndexEntry(name, anchor_label(item), None, failure=exc.code))
        finally:
            for child in work.iterdir():
                if child == target:
                    continue
                if child.is_dir():
                    shutil.rmtree(child)
                else:
                    child.unlink()
    return result


def clipped(text: str, font: str, size: int, width: float) -> str:
    while text and pdfmetrics.stringWidth(text, font, size) > width:
        text = text[:-1]
    return text


def append_index(
    writer: PdfWriter, entries: list[IndexEntry], index_font: str, workspace: Path, budget: Budget
) -> None:
    if not entries:
        return
    name = "AttachmentIndex"
    try:
        pdfmetrics.registerFont(TTFont(name, index_font, subfontIndex=0))
    except (OSError, ValueError, TTFError):
        name = "STSong-Light"
        pdfmetrics.registerFont(UnicodeCIDFont(name))
    index = workspace / "index.pdf"
    count = (len(entries) + BODY_LINES_PER_PAGE - 1) // BODY_LINES_PER_PAGE
    cursor = len(writer.pages) + count + 1
    if cursor - 1 + sum(entry.pages for entry in entries) > budget.limits.pages:
        raise ServiceError("RESULT_LIMIT_EXCEEDED")
    width, height = A4
    page = canvas.Canvas(str(index), pagesize=A4)
    for number, entry in enumerate(entries):
        row = number % BODY_LINES_PER_PAGE
        if row == 0:
            page.setFont(name, 18)
            page.drawString(36, height - 50, "附件索引 / Attachment index")
            page.setFont(name, 10)
        detail = entry.failure or f"PDF pages {cursor}-{cursor + entry.pages - 1}"
        cursor += entry.pages
        y = height - 85 - 34 * row
        page.drawString(36, y, clipped(f"{number + 1}. {entry.label}", name, 10, width - 72))
        page.drawString(50, y - 13, clipped(f"{entry.anchor} / {detail}", name, 10, width - 86))
        if row == BODY_LINES_PER_PAGE - 1 or number == len(entries) - 1:
            page.showPage()
    page.save()
    with open_pdf(index) as reader:
        append_pages(writer, reader, budget.limits.pages)
    for entry in entries:
        if entry.path:
            with open_pdf(entry.path) as reader:
                append_pages(writer, reader, budget.limits.pages)
