import asyncio
import re
from pathlib import Path

from defusedxml import ElementTree as XML
from defusedxml.common import DefusedXmlException
from python_multipart import MultipartParser
from python_multipart.exceptions import MultipartParseError
from python_multipart.multipart import parse_options_header
from starlette.requests import Request

from .errors import ServiceError
from .models import Upload

MULTIPART_OVERHEAD = 64 * 1024
PART_HEADER_LIMIT = 16 * 1024
FORMATS = {"docx", "xlsx", "pdf", "txt"}
OLE_SIGNATURE = bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1")


def basename(value: str) -> str:
    name = re.split(r"[/\\]", value)[-1]
    name = "".join("_" if ord(char) < 32 or ord(char) == 127 else char for char in name)
    return "" if name in {".", ".."} else name


def extension(name: str) -> str:
    return Path(name).suffix.lower().removeprefix(".")


def xml_parse(data: bytes):
    try:
        return XML.fromstring(data, forbid_dtd=True)
    except (XML.ParseError, DefusedXmlException) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc


async def stage_upload(request: Request, workspace: Path, limit: int, timeout: int) -> Upload:
    kind, params = parse_options_header(request.headers.get("content-type", ""))
    boundary = params.get(b"boundary", b"")
    if kind != b"multipart/form-data" or not 1 <= len(boundary) <= 70 or not boundary.isascii():
        raise ServiceError("INVALID_REQUEST")
    declared = request.headers.get("content-length")
    if declared is not None and (len(declared) > 20 or not declared.isascii() or not declared.isdecimal()):
        raise ServiceError("INVALID_REQUEST")
    if declared is not None and int(declared) > limit + MULTIPART_OVERHEAD:
        raise ServiceError("INPUT_LIMIT_EXCEEDED")

    path = workspace / "upload"
    name = ""
    size = 0
    parts = 0
    total = 0
    headers: dict[bytes, bytes] = {}
    field = bytearray()
    value = bytearray()
    header_size = 0
    ended = False

    def on_part_begin():
        nonlocal parts
        parts += 1
        if parts != 1:
            raise ServiceError("INVALID_REQUEST")

    def collect(buffer, data, start, end):
        nonlocal header_size
        header_size += end - start
        if header_size > PART_HEADER_LIMIT:
            raise ServiceError("INVALID_REQUEST")
        buffer.extend(data[start:end])

    def on_header_end():
        key = bytes(field).lower()
        if key in headers:
            raise ServiceError("INVALID_REQUEST")
        headers[key] = bytes(value)
        field.clear()
        value.clear()

    def on_headers_finished():
        nonlocal name
        disposition, options = parse_options_header(headers.get(b"content-disposition", b""))
        if disposition != b"form-data" or options.get(b"name") != b"file":
            raise ServiceError("INVALID_REQUEST")
        name = basename(options.get(b"filename", b"").decode("utf-8", errors="replace"))
        if not name:
            raise ServiceError("INVALID_REQUEST")
        if len(name.encode("utf-8")) > 255:
            raise ServiceError("INVALID_REQUEST")

    def on_end():
        nonlocal ended
        ended = True

    with path.open("wb") as output:

        def on_part_data(data, start, end):
            nonlocal size
            size += end - start
            if size > limit:
                raise ServiceError("INPUT_LIMIT_EXCEEDED")
            output.write(data[start:end])

        parser = MultipartParser(
            boundary,
            {
                "on_part_begin": on_part_begin,
                "on_header_field": lambda *args: collect(field, *args),
                "on_header_value": lambda *args: collect(value, *args),
                "on_header_end": on_header_end,
                "on_headers_finished": on_headers_finished,
                "on_part_data": on_part_data,
                "on_end": on_end,
            },
        )
        try:
            async with asyncio.timeout(timeout):
                async for chunk in request.stream():
                    total += len(chunk)
                    if total > limit + MULTIPART_OVERHEAD:
                        raise ServiceError("INPUT_LIMIT_EXCEEDED")
                    if not ended:
                        parser.write(chunk)
                parser.finalize()
        except TimeoutError as exc:
            raise ServiceError("UPLOAD_TIMEOUT") from exc
        except MultipartParseError as exc:
            raise ServiceError("INVALID_REQUEST") from exc

    if not ended or parts != 1 or not name:
        raise ServiceError("INVALID_REQUEST")
    return Upload(name, path, size)
