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
        package_links = package.relationships(source, "")
        if not any(
            link.kind == "officeDocument" and link.target == package.main for link in package_links.values()
        ):
            raise ServiceError("DOCUMENT_CORRUPT")
        for item in source.infolist():
            if item.is_dir():
                continue
            if item.filename == package.main:
                original = source.read(item)
                root = xml_parse(original)
                parent, child = ("document", "body") if package.format == "docx" else ("workbook", "sheets")
                if local_name(root.tag) != parent or root.find(f"{{*}}{child}") is None:
                    raise ServiceError("DOCUMENT_CORRUPT")
                sink.writestr(item.filename, original)
            elif item.filename.endswith(".rels"):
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
        raise ServiceError(
            "SERVICE_UNAVAILABLE", diagnostic=f"outcome=launch_failed errno={exc.errno}"
        ) from exc
    except OSError as exc:
        raise ServiceError(
            "CONVERSION_ENGINE_FAILED", diagnostic=f"outcome=launch_failed errno={exc.errno}"
        ) from exc
    pdf = workspace / "office.pdf"
    if result.returncode:
        raise ServiceError(
            "CONVERSION_ENGINE_FAILED", diagnostic=f"outcome=nonzero_exit exit_code={result.returncode}"
        )
    if not pdf.is_file():
        raise ServiceError("CONVERSION_ENGINE_FAILED", diagnostic="outcome=missing_output exit_code=0")
    size = pdf.stat().st_size
    if not size:
        raise ServiceError("CONVERSION_ENGINE_FAILED", diagnostic="outcome=empty_output exit_code=0")
    if size > budget.limits.pdf_bytes:
        raise ServiceError("RESULT_LIMIT_EXCEEDED")
    return pdf


def append_office_pages(
    writer: PdfWriter, package: OfficePackage, workspace: Path, budget: Budget, soffice: str
) -> int:
    path = render_office(package, workspace, budget, soffice)
    try:
        with open_pdf(path) as reader:
            if not len(reader.pages):
                raise ServiceError("CONVERSION_ENGINE_FAILED", diagnostic="outcome=no_pages exit_code=0")
            append_pages(writer, reader, budget.limits.pages)
    except ServiceError as exc:
        if exc.code not in {"DOCUMENT_CORRUPT", "DOCUMENT_ENCRYPTED"}:
            raise
        raise ServiceError("CONVERSION_ENGINE_FAILED", diagnostic="outcome=invalid_pdf exit_code=0") from exc
    except (PdfReadError, OSError, ValueError, TypeError, KeyError, IndexError) as exc:
        raise ServiceError("CONVERSION_ENGINE_FAILED", diagnostic="outcome=invalid_pdf exit_code=0") from exc
    return path.stat().st_size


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
