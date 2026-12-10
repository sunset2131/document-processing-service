import shutil
import subprocess
import zipfile
from pathlib import Path
from xml.etree.ElementTree import register_namespace, tostring

from PIL import Image
from pypdf import PdfReader, PdfWriter
from pypdf.errors import PdfReadError

from .errors import ServiceError
from .ingest import xml_parse
from .models import Budget
from .office import OfficePackage, local_name

PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">
  <prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>
  <prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop>
  <prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop>
</item>
<item oor:path="/org.openoffice.Office.Writer/Content/Update">
  <prop oor:name="Link" oor:op="fuse"><value>2</value></prop>
</item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update">
  <prop oor:name="Link" oor:op="fuse"><value>1</value></prop>
</item>
</oor:items>
"""
PAGE_KEYS = {
    "/Type",
    "/Resources",
    "/Contents",
    "/MediaBox",
    "/CropBox",
    "/Rotate",
    "/UserUnit",
    "/BleedBox",
    "/TrimBox",
    "/ArtBox",
    "/Group",
}


RASTER_TYPES = {
    "image/png",
    "image/jpeg",
    "image/gif",
    "image/tiff",
    "image/bmp",
    "image/x-ms-bmp",
    "image/webp",
    "image/x-png",
}


def check_office_rasters(package: OfficePackage, budget: Budget) -> None:
    with zipfile.ZipFile(package.path) as archive:
        items = xml_parse(archive.read("[Content_Types].xml"))
        defaults = {
            item.get("Extension", "").lower(): item.get("ContentType", "")
            for item in items
            if local_name(item.tag) == "Default"
        }
        overrides = {
            item.get("PartName", "").lstrip("/"): item.get("ContentType", "")
            for item in items
            if local_name(item.tag) == "Override"
        }
        for name in package.parts:
            extension = name.rsplit(".", 1)[-1].lower()
            if overrides.get(name, defaults.get(extension, "")) not in RASTER_TYPES:
                continue
            try:
                with archive.open(name) as stream, Image.open(stream) as image:
                    if image.width * image.height > budget.limits.image_pixels:
                        raise ServiceError("INPUT_LIMIT_EXCEEDED")
            except Image.DecompressionBombError as exc:
                raise ServiceError("INPUT_LIMIT_EXCEEDED") from exc
            except (OSError, SyntaxError, ValueError) as exc:
                raise ServiceError("DOCUMENT_CORRUPT") from exc


def stage_for_preview(package: OfficePackage, target: Path) -> None:
    """Keep displayed labels and internal objects while removing external package links."""
    with zipfile.ZipFile(package.path) as source, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as sink:
        for item in source.infolist():
            if item.is_dir():
                continue
            if item.filename.endswith(".rels"):
                original = source.read(item)
                relationships = xml_parse(original)
                external = [rel for rel in relationships if rel.get("TargetMode", "").lower() == "external"]
                if external:
                    for relation in external:
                        relationships.remove(relation)
                    register_namespace("", "http://schemas.openxmlformats.org/package/2006/relationships")
                    original = tostring(relationships, encoding="utf-8", xml_declaration=True)
                sink.writestr(item.filename, original)
            else:
                with source.open(item) as body, sink.open(item.filename, "w") as out:
                    shutil.copyfileobj(body, out, length=64 * 1024)


def render_office(package: OfficePackage, workspace: Path, budget: Budget, soffice: str) -> Path:
    check_office_rasters(package, budget)
    workspace.mkdir(parents=True, exist_ok=True)
    profile = workspace / "profile"
    (profile / "user").mkdir(parents=True)
    (profile / "user" / "registrymodifications.xcu").write_text(PROFILE, encoding="utf-8")
    source = workspace / f"office.{package.format}"
    stage_for_preview(package, source)
    convert_filter = "writer_pdf_Export" if package.format == "docx" else "calc_pdf_Export"
    try:
        result = subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--nologo",
                "--nodefault",
                "--norestore",
                "--convert-to",
                f"pdf:{convert_filter}",
                "--outdir",
                str(workspace),
                str(source),
            ],
            cwd=workspace,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
        )
    except (FileNotFoundError, PermissionError) as exc:
        raise ServiceError("SERVICE_UNAVAILABLE") from exc
    pdf = workspace / "office.pdf"
    if result.returncode or not pdf.is_file():
        raise ServiceError("DOCUMENT_CONVERSION_FAILED")
    if pdf.stat().st_size > budget.limits.pdf_bytes:
        raise ServiceError("RESULT_LIMIT_EXCEEDED")
    return pdf


def open_pdf(path: Path) -> PdfReader:
    try:
        reader = PdfReader(path, strict=False)
        if reader.is_encrypted:
            raise ServiceError("DOCUMENT_ENCRYPTED")
        return reader
    except (PdfReadError, OSError, ValueError, TypeError) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc


def append_pages(writer: PdfWriter, reader: PdfReader, maximum: int) -> None:
    if len(writer.pages) + len(reader.pages) > maximum:
        raise ServiceError("RESULT_LIMIT_EXCEEDED")
    for page in reader.pages:
        writer.add_page(page, excluded_keys=[key for key in page if key not in PAGE_KEYS])


def write_pdf(writer: PdfWriter, target: Path, budget: Budget, *, maximum: int | None = None) -> None:
    if not writer.pages:
        raise ServiceError("DOCUMENT_CONVERSION_FAILED")
    # The writer emits in order and does not need to seek the output.
    with target.open("wb") as output:
        writer.write(LimitedOutput(output, budget.limits.pdf_bytes if maximum is None else maximum))


class LimitedOutput:
    def __init__(self, output, maximum: int):
        self.output = output
        self.maximum = maximum

    def tell(self) -> int:
        return self.output.tell()

    def write(self, data: bytes) -> int:
        if self.tell() + len(data) > self.maximum:
            raise ServiceError("RESULT_LIMIT_EXCEEDED")
        return self.output.write(data)

    def flush(self) -> None:
        self.output.flush()
