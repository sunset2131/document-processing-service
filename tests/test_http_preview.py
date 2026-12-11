import io
import logging
import shutil
import sys
import zipfile

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook
from pypdf import PdfReader

from document_service.app import create_app
from document_service.config import Settings

PREVIEW = "/v1/office/preview.pdf"


@pytest.fixture
def workbook_file():
    workbook = Workbook()
    workbook.active["A1"] = "print this"
    workbook.active["D10"] = "outside the print area"
    workbook.active.print_area = "A1:A2"
    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_converts_writer_and_calc(client, word_file, workbook_file):
    response = client.post(PREVIEW, files={"file": ("材料.docx", word_file)})
    assert response.status_code == 200, response.text
    assert response.headers["content-type"] == "application/pdf"
    assert response.headers["content-disposition"].startswith("inline")
    pdf = PdfReader(io.BytesIO(response.content))
    assert "审核说明" in "".join(page.extract_text() for page in pdf.pages)

    response = client.post(f"{PREVIEW}?download=true", files={"file": ("清单.xlsx", workbook_file)})
    assert response.status_code == 200, response.text
    assert response.headers["content-disposition"].startswith("attachment")
    pdf = PdfReader(io.BytesIO(response.content))
    assert "print this" in pdf.pages[0].extract_text()
    assert "outside" not in pdf.pages[0].extract_text()


def test_preview_rejects_old_and_pdf_inputs(client, word_file):
    assert client.post(PREVIEW, files={"file": ("a.doc", word_file)}).status_code == 415
    assert client.post(PREVIEW, files={"file": ("a.pdf", b"%PDF-1.4")}).status_code == 415


def test_inline_office_images_respect_pixel_limit(tmp_path):
    from docx import Document
    from fastapi.testclient import TestClient
    from PIL import Image

    from document_service.app import create_app
    from document_service.config import Limits, Settings

    picture = io.BytesIO()
    Image.new("RGB", (40, 40)).save(picture, "PNG")
    picture.seek(0)
    document = Document()
    document.add_picture(picture)
    output = io.BytesIO()
    document.save(output)
    settings = Settings(tokens={"tests": "test"}, work_root=tmp_path, limits=Limits(image_pixels=1024))
    with TestClient(create_app(settings), headers={"Authorization": "Bearer test"}) as client:
        parsed = client.post("/v1/office/parse", files={"file": ("image.docx", output.getvalue())})
        assert parsed.status_code == 200 and any(b["type"] == "image" for b in parsed.json()["blocks"])
        response = client.post(PREVIEW, files={"file": ("image.docx", output.getvalue())})
    assert response.status_code == 413 and response.json()["code"] == "INPUT_LIMIT_EXCEEDED"


@pytest.mark.parametrize(
    "command, outcome, exit_code",
    [
        ("raise SystemExit(42)", "nonzero_exit", 42),
        ("pass", "missing_output", 0),
        ("Path('office.pdf').touch()", "empty_output", 0),
        ("Path('office.pdf').write_bytes(b'not a PDF')", "invalid_pdf", 0),
    ],
)
def test_converter_failure_is_retryable_service_error(
    tmp_path, word_file, caplog, command, outcome, exit_code
):
    engine = tmp_path / "soffice"
    engine.write_text(f"#!{sys.executable}\nfrom pathlib import Path\n{command}\n", encoding="utf-8")
    engine.chmod(0o700)
    jobs = tmp_path / "jobs"
    settings = Settings(tokens={"tests": "test"}, work_root=jobs, soffice=str(engine))
    with TestClient(create_app(settings), headers={"Authorization": "Bearer test"}) as client:
        with caplog.at_level(logging.WARNING, logger="document_service"):
            response = client.post(PREVIEW, files={"file": ("normal.docx", word_file)})
        assert response.status_code == 503, response.text
        error = response.json()
        assert error["code"] == "CONVERSION_ENGINE_FAILED" and error["retryable"] is True
        assert response.headers["X-Request-ID"] == error["request_id"]
        assert f"request_id={error['request_id']}" in caplog.text
        assert f"outcome={outcome} exit_code={exit_code}" in caplog.text
        assert outcome not in response.text
        assert not list(jobs.iterdir())
        assert client.post("/v1/office/parse", files={"file": ("normal.docx", word_file)}).status_code == 200


def test_invalid_office_input_keeps_file_error_without_converter(tmp_path, word_file):
    broken = io.BytesIO()
    missing_relationship = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(word_file)) as source,
        zipfile.ZipFile(broken, "w") as target,
        zipfile.ZipFile(missing_relationship, "w") as unrelated,
    ):
        for name in source.namelist():
            data = source.read(name)
            target.writestr(name, b"<document>" if name == "word/document.xml" else data)
            if name != "_rels/.rels":
                unrelated.writestr(name, data)
    encrypted = bytearray(word_file)
    central_header = encrypted.index(b"PK\x01\x02")
    encrypted[central_header + 8] |= 1  # The ZIP entry declares encryption.
    settings = Settings(tokens={"tests": "test"}, work_root=tmp_path, soffice=str(tmp_path / "missing"))
    with TestClient(create_app(settings), headers={"Authorization": "Bearer test"}) as client:
        for payload, code in (
            (broken.getvalue(), "DOCUMENT_CORRUPT"),
            (missing_relationship.getvalue(), "DOCUMENT_CORRUPT"),
            (bytes(encrypted), "DOCUMENT_ENCRYPTED"),
        ):
            response = client.post(PREVIEW, files={"file": ("document.docx", payload)})
            assert (response.status_code, response.json()["code"]) == (422, code)
        response = client.post(PREVIEW, files={"file": ("normal.docx", word_file)})
    assert (response.status_code, response.json()["code"]) == (503, "SERVICE_UNAVAILABLE")
