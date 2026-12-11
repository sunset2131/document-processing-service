import codecs
import io
import json
import re
from pathlib import Path

from ..errors import ServiceError
from ..ingest import OLE_SIGNATURE
from ..models import Budget, ParsedDocument, location
from ..office import PDF_SIGNATURE

TEXT_BOMS = (
    ((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE), "utf-32"),
    ((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE), "utf-16"),
    ((codecs.BOM_UTF8,), "utf-8-sig"),
)
BINARY_SIGNATURES = (
    PDF_SIGNATURE,
    OLE_SIGNATURE,
    b"PK\x03\x04",
    b"PK\x05\x06",
    b"\x89PNG\r\n\x1a\n",
    b"\xff\xd8\xff",
)


def decode_text(raw: bytes) -> str:
    if raw.startswith(BINARY_SIGNATURES):
        raise ServiceError("UNSUPPORTED_FORMAT")
    for signatures, encoding in TEXT_BOMS:
        if raw.startswith(signatures):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError as exc:
                raise ServiceError("DOCUMENT_TEXT_ENCODING_UNSUPPORTED") from exc
    for encoding in ("utf-8", "gb18030"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ServiceError("DOCUMENT_TEXT_ENCODING_UNSUPPORTED")


def parse_txt(path: Path, budget: Budget) -> ParsedDocument:
    text = decode_text(path.read_bytes()).replace("\r\n", "\n").replace("\r", "\n")
    if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]", text):
        raise ServiceError("UNSUPPORTED_FORMAT")
    if not text.strip():
        raise ServiceError("DOCUMENT_NO_USABLE_CONTENT")
    budget.add_text(text)

    blocks = []
    # Charge the individual blocks before accumulating millions of very short lines.
    size = budget.text_bytes
    for number, line in enumerate(io.StringIO(text), 1):
        line = line.removesuffix("\n")
        if not line.strip():
            continue
        block = {"type": "text", "text": line, "source_location": location(line_number=number)}
        size += len(json.dumps(block, ensure_ascii=False, separators=(",", ":")).encode("utf-8")) + 1
        if size > budget.limits.json_bytes:
            raise ServiceError("RESULT_LIMIT_EXCEEDED")
        blocks.append(block)
    return ParsedDocument(blocks, text)
