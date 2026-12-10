import io

import pytest
from pypdf import PdfWriter
from reportlab.pdfgen.canvas import Canvas


def source_pdf(*, blank=False, rotate=0, password=None):
    buffer = io.BytesIO()
    canvas = Canvas(buffer, pagesize=(300, 300))
    if not blank:
        canvas.drawString(100, 190, "STAYS")
        canvas.drawString(100, 160, "SECOND")
        canvas.drawString(5, 10, "OUTSIDE")
    canvas.showPage()
    canvas.showPage()
    canvas.save()
    writer = PdfWriter(io.BytesIO(buffer.getvalue()))
    page = writer.pages[0]
    page.cropbox.lower_left = (80, 100)
    page.cropbox.upper_right = (250, 210)
    page.rotate(rotate)
    if password:
        writer.encrypt(password)
    pdf = io.BytesIO()
    writer.write(pdf)
    return pdf.getvalue()


@pytest.mark.parametrize("angle", [0, 90, 180, 270])
def test_rotated_crop_and_empty_page(client, angle):
    result = client.post("/v1/office/parse", files={"file": ("input.pdf", source_pdf(rotate=angle))})
    assert result.status_code == 200, result.text
    data = result.json()
    assert data["doc"]["text"] == "STAYS\nSECOND"
    page, empty = data["blocks"]
    assert empty["source_location"]["page_number"] == 2
    assert data["warnings"][0]["code"] == "PDF_PAGE_NO_TEXT"
    assert (page["page_width"], page["page_height"]) == ((110, 170) if angle % 180 else (170, 110))
    x0, top, x1, bottom = page["children"][0]["source_location"]["bbox"]
    assert 0 <= x0 < x1 <= page["page_width"]
    assert 0 <= top < bottom <= page["page_height"]


def test_pdf_without_text_and_encryption(client):
    for sample, code in (
        (source_pdf(blank=True), "PDF_NO_TEXT_LAYER"),
        (source_pdf(password="test"), "DOCUMENT_ENCRYPTED"),
        (b"%PDF-1.4\nbad", "DOCUMENT_CORRUPT"),
    ):
        response = client.post("/v1/office/parse", files={"file": ("input.pdf", sample)})
        assert response.status_code == 422
        assert response.json()["code"] == code


def test_pdf_user_unit_scales_geometry(client):
    from pypdf.generic import FloatObject, NameObject

    writer = PdfWriter(io.BytesIO(source_pdf()))
    writer.pages[0][NameObject("/UserUnit")] = FloatObject(2.0)
    out = io.BytesIO()
    writer.write(out)
    result = client.post("/v1/office/parse", files={"file": ("unit.pdf", out.getvalue())})
    assert result.status_code == 200, result.text
    page = result.json()["blocks"][0]
    assert (page["page_width"], page["page_height"]) == (340, 220)
    assert page["children"][0]["source_location"]["bbox"][0] == 40
