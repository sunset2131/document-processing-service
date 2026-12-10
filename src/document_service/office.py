import posixpath
import stat
import zipfile
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote

import olefile

from .errors import ServiceError
from .ingest import OLE_SIGNATURE, xml_parse
from .models import Budget

MAIN_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml": "docx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml": "xlsx",
}
PDF_SIGNATURE = b"%PDF-"
CHUNK = 64 * 1024


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass(frozen=True)
class Relationship:
    kind: str
    target: str | None


@dataclass(frozen=True)
class OfficePackage:
    path: Path
    format: str
    main: str
    parts: frozenset[str]

    def relationships(self, archive: zipfile.ZipFile, part: str) -> dict[str, Relationship]:
        directory, name = posixpath.split(part)
        rels_part = posixpath.join(directory, "_rels", name + ".rels")
        if rels_part not in self.parts:
            return {}
        result = {}
        for item in xml_parse(archive.read(rels_part)):
            key, kind = item.get("Id"), item.get("Type", "").rsplit("/", 1)[-1]
            if not key:
                continue
            target = item.get("Target", "")
            path = None
            if target and item.get("TargetMode", "").lower() != "external":
                decoded = unquote(target)
                candidate = posixpath.normpath(
                    decoded.lstrip("/") if decoded.startswith("/") else posixpath.join(directory, decoded)
                )
                if "\\" not in candidate and candidate in self.parts:
                    path = candidate
            result[key] = Relationship(kind, path)
        return result


def detect_hint(path: Path) -> str | None:
    with path.open("rb") as stream:
        header = stream.read(1024)
    if header.startswith(b"PK"):
        return "office"
    if header.startswith(OLE_SIGNATURE):
        return "ole"
    if PDF_SIGNATURE in header:
        return "pdf"
    if header.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if header.startswith(b"\xff\xd8\xff"):
        return "jpeg"
    return None


def inspect_office(path: Path, budget: Budget, expected: str | None = None) -> OfficePackage:
    hint = detect_hint(path)
    if hint == "ole":
        try:
            with olefile.OleFileIO(path) as compound:
                if compound.exists("EncryptedPackage") and compound.exists("EncryptionInfo"):
                    raise ServiceError("DOCUMENT_ENCRYPTED")
        except (OSError, ValueError) as exc:
            raise ServiceError("DOCUMENT_CORRUPT") from exc
    if hint != "office":
        raise ServiceError("UNSUPPORTED_FORMAT")
    try:
        with zipfile.ZipFile(path) as archive:
            entries = archive.infolist()
            budget.add("archive_entries", len(entries), budget.limits.archive_entries)
            parts = validate_entries(entries, budget)
            if "[Content_Types].xml" not in parts:
                raise ServiceError("UNSUPPORTED_FORMAT")
            expanded_before = budget.expanded
            for item in entries:
                if not item.is_dir():
                    budget.add("expanded", verify_part(archive, item, budget), budget.limits.expanded_bytes)
            if budget.expanded == expanded_before:
                raise ServiceError("DOCUMENT_CORRUPT")
            content_types = xml_parse(archive.read("[Content_Types].xml"))
            mains = [
                (MAIN_TYPES[item.get("ContentType")], item.get("PartName", "").lstrip("/"))
                for item in content_types
                if local_name(item.tag) == "Override" and item.get("ContentType") in MAIN_TYPES
            ]
            if not mains:
                raise ServiceError("UNSUPPORTED_FORMAT")
            if len(mains) != 1 or mains[0][1] not in parts:
                raise ServiceError("DOCUMENT_CORRUPT")
            kind, main = mains[0]
            if expected and kind != expected:
                raise ServiceError("UNSUPPORTED_FORMAT")
            return OfficePackage(path, kind, main, frozenset(parts))
    except (zipfile.BadZipFile, NotImplementedError, RuntimeError, OSError) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc


def validate_entries(entries: list[zipfile.ZipInfo], budget: Budget) -> set[str]:
    paths = set()
    folded = set()
    declared = 0
    for item in entries:
        name = item.filename
        if (
            not name
            or "\\" in name
            or name.startswith("/")
            or ".." in name.split("/")
            or (len(name) > 1024 or stat.S_ISLNK(item.external_attr >> 16) or name.casefold() in folded)
        ):
            raise ServiceError("DOCUMENT_CORRUPT")
        folded.add(name.casefold())
        if item.flag_bits & 1:
            raise ServiceError("DOCUMENT_ENCRYPTED")
        if not item.is_dir():
            paths.add(name)
            declared += item.file_size
            if item.file_size > budget.limits.part_bytes or (
                budget.expanded + declared > budget.limits.expanded_bytes
            ):
                raise ServiceError("INPUT_LIMIT_EXCEEDED")
    return paths


def verify_part(archive: zipfile.ZipFile, item: zipfile.ZipInfo, budget: Budget) -> int:
    size = 0
    with archive.open(item) as stream:
        while chunk := stream.read(CHUNK):
            size += len(chunk)
            if size > budget.limits.part_bytes or budget.expanded + size > budget.limits.expanded_bytes:
                raise ServiceError("INPUT_LIMIT_EXCEEDED")
    return size
