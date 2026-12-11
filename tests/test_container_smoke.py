import io
import os
import time

import httpx
import pytest
from docx import Document
from docx.shared import Inches
from openpyxl import Workbook
from PIL import Image
from pypdf import PdfReader
from test_attachments import embed
from test_pdf_parse import source_pdf
from test_word_stories import assert_word_deleted_cell_outputs
from test_xlsx_parse import workbook_bytes


@pytest.fixture
def running_service():
    url = os.getenv("DOCUMENT_E2E_URL")
    if not url:
        pytest.skip("Set DOCUMENT_E2E_URL to test a running Linux container")
    token = os.environ["DOCUMENT_E2E_TOKEN"]
    with httpx.Client(
        base_url=url, headers={"Authorization": f"Bearer {token}"}, timeout=85, trust_env=False
    ) as client:
        yield client


def test_container_word_deleted_cell_outputs(running_service):
    assert_word_deleted_cell_outputs(running_service)


def test_container_routes_with_attachments(running_service, word_file):
    client = running_service
    for endpoint in ("/health/live", "/health/ready"):
        check = client.get(endpoint, headers={"Authorization": ""})
        assert check.status_code == 200 and check.json() == {"status": "ok"}
    nested_word = embed(word_file, [("deeper.pdf", source_pdf())])
    png = io.BytesIO()
    Image.new("RGB", (120, 90), (20, 120, 200)).save(png, format="PNG")
    host = embed(
        word_file,
        [
            ("chapter.pdf", source_pdf()),
            ("bad.pdf", b"%PDF-1.4\nbad"),
            ("nested.docx", nested_word),
            ("nested.xlsx", workbook_bytes()),
            ("picture.png", png.getvalue()),
        ],
    )
    result = client.post(
        "/v1/office/parse?includeMarkdown=true&parseAttachments=true", files={"file": ("材料.docx", host)}
    )
    assert result.status_code == 200, result.text
    assert "# 审核说明" in result.json()["doc"]["markdown"]
    attached = result.json()["attachments"]
    assert [entry["status"] for entry in attached] == [
        "parsed",
        "failed",
        "parsed",
        "parsed",
        "metadata_only",
    ]
    assert any(block["type"] == "attachment" for block in attached[2]["blocks"])
    assert "## 设备清单" in attached[3]["doc"]["markdown"]
    for name, payload in (("材料.docx", host), ("清单.xlsx", workbook_bytes())):
        start = time.monotonic()
        result = client.post("/v1/office/preview.pdf?renderAttachments=true", files={"file": (name, payload)})
        assert result.status_code == 200, result.text[:200]
        doc = PdfReader(io.BytesIO(result.content))
        assert len(doc.pages) >= 1
        if name.endswith(".docx"):
            assert "审核说明" in doc.pages[0].extract_text()
            index_text = doc.pages[1].extract_text()
            assert all(
                name in index_text for name in ("chapter.pdf", "nested.docx", "nested.xlsx", "picture.png")
            )
            assert "deeper.pdf" not in index_text
            assert len(doc.pages) > 5
        print(f"{name[-4:]} preview: {time.monotonic() - start:.2f}s, {len(result.content)} bytes")


def test_container_larger_synthetic_materials(running_service):
    workbook = Workbook(write_only=True)
    sheet = workbook.create_sheet("合成清单")
    for row in range(1, 12001):
        sheet.append([row, "equipment", row * 10, "研发"] * 2)
    package = io.BytesIO()
    workbook.save(package)
    start = time.monotonic()
    res = running_service.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("large.xlsx", package.getvalue())}
    )
    assert res.status_code == 200, res.text[:200]
    assert len(res.json()["blocks"][0]["children"]) == 12000
    print(f"96,000 XLSX cells with Markdown: {time.monotonic() - start:.2f}s, {len(res.content)} bytes")

    document = Document()
    document.add_paragraph("多图验证")
    for image_id in range(12):
        buf = io.BytesIO()
        Image.new("RGB", (640, 480), (image_id * 19, 90, 160)).save(buf, format="PNG")
        document.add_picture(buf, width=Inches(5))
    package = io.BytesIO()
    document.save(package)
    start = time.monotonic()
    res = running_service.post("/v1/office/preview.pdf", files={"file": ("images.docx", package.getvalue())})
    assert res.status_code == 200
    pdf = PdfReader(io.BytesIO(res.content))
    painted_images = 0
    for page in pdf.pages:
        resources = page["/Resources"]["/XObject"]
        for operands, operation in page.get_contents().operations:
            if operation == b"Do" and resources[operands[0]].get("/Subtype") == "/Image":
                painted_images += 1
    assert painted_images == 12
    print(f"12-image DOCX preview: {time.monotonic() - start:.2f}s, {len(pdf.pages)} pages")
