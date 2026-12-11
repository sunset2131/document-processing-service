import json
import sys
from pathlib import Path

from pypdf import PdfWriter

from .attachments import append_index, appendices, parse_attachments
from .config import Limits
from .errors import ServiceError
from .ingest import FORMATS, extension
from .markdown import render_markdown
from .models import Budget, Job, ParsedDocument, Upload
from .office import OfficePackage, detect_hint, inspect_office
from .parsers.docx import parse_docx
from .parsers.pdf import parse_pdf
from .parsers.txt import parse_txt
from .parsers.xlsx import find_xlsx_attachments, parse_xlsx, scan_sheets
from .preview import append_office_pages, write_pdf
from .sandbox import restrict_network


def write_json(path: Path, value: dict, maximum: int) -> None:
    encoder = json.JSONEncoder(ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    size = 0
    with path.open("wb") as output:
        for item in encoder.iterencode(value):
            chunk = item.encode("utf-8", errors="replace")
            size += len(chunk)
            if size > maximum:
                raise ServiceError("RESULT_LIMIT_EXCEEDED")
            output.write(chunk)


def execute(job: Job, workspace: Path, budget: Budget, soffice: str, index_font: str) -> None:
    kind = extension(job.upload.name)
    supported = FORMATS if job.operation == "parse" else {"docx", "xlsx"}
    if kind not in supported:
        raise ServiceError("UNSUPPORTED_FORMAT")

    def parse_document(file_format: str, path: Path, package: OfficePackage | None) -> ParsedDocument:
        if file_format == "pdf":
            return parse_pdf(path, budget)
        if file_format == "txt":
            return parse_txt(path, budget)
        if file_format == "docx":
            return parse_docx(package, budget)
        return parse_xlsx(package, budget)

    def document_info(name: str, file_format: str, parsed: ParsedDocument) -> dict:
        doc = {"file_name": name, "format": file_format, "text": parsed.text}
        if job.markdown:
            doc["markdown"] = render_markdown(parsed, file_format, budget)
        return doc

    package = None
    if kind == "pdf":
        if detect_hint(job.upload.path) != "pdf":
            raise ServiceError("UNSUPPORTED_FORMAT")
    elif kind != "txt":
        package = inspect_office(job.upload.path, budget, kind)

    if job.operation == "preview":
        sheets = scan_sheets(package, budget) if kind == "xlsx" else {}
        output = PdfWriter()
        main_size = append_office_pages(output, package, workspace / "main", budget, soffice)
        if job.attachments:
            items = (
                parse_docx(package, None, require_content=False).embedded
                if kind == "docx"
                else find_xlsx_attachments(sheets)
            )
            entries = appendices(package, items, workspace, budget, soffice, main_size)
            append_index(output, entries, index_font, workspace, budget)
        write_pdf(output, workspace / "result.pdf", budget)
        return

    result = parse_document(kind, job.upload.path, package)
    attachments = []
    if job.attachments and package is not None:
        attachments = parse_attachments(
            package, result.embedded, workspace, budget, parse_document, document_info
        )
    value = {
        "request_id": job.request_id,
        "doc": document_info(job.upload.name, kind, result),
        "blocks": result.blocks,
        "attachments": attachments,
        "warnings": result.warnings,
    }
    write_json(workspace / "result.json", value, budget.limits.json_bytes)


def main(workspace: Path) -> None:
    try:
        manifest = json.loads((workspace / "job.json").read_text(encoding="utf-8"))
        raw = manifest["job"]
        raw["upload"]["path"] = Path(raw["upload"]["path"])
        raw["upload"] = Upload(**raw["upload"])
        # Begin the policy before any document is opened.
        restrict_network()
        execute(
            Job(**raw),
            workspace,
            Budget(Limits(**manifest["limits"])),
            manifest["soffice"],
            manifest["index_font"],
        )
    except ServiceError as exc:
        (workspace / "error.json").write_text(
            json.dumps({"code": exc.code, "diagnostic": exc.diagnostic}), encoding="utf-8"
        )


if __name__ == "__main__":
    main(Path(sys.argv[1]))
