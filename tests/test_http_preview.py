import io
import shutil

import pytest
from openpyxl import Workbook
from pypdf import PdfReader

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
