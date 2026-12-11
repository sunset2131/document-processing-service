import io
import shutil
import struct
import zipfile

import pytest
from lxml import etree as ET
from pypdf import PdfReader, PdfWriter
from pypdf.annotations import Link
from test_pdf_parse import source_pdf

from document_service.attachments import anchor_label
from document_service.models import EmbeddedAttachment, location

REL = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OLE = "urn:schemas-microsoft-com:office:office"


def test_appendix_textbox_positions_identify_the_host_cell_and_block():
    positions = [
        location(
            block_index=3,
            word_textbox_path=[
                {
                    "textbox_index": 1,
                    "block_index": 2,
                    "anchor_table_path": [
                        {"row_number": 1, "column_number": column, "cell_block_index": block}
                    ],
                }
            ],
        )
        for column, block in ((1, 1), (2, 1), (1, 2))
    ]
    assert [anchor_label(EmbeddedAttachment("att", None, None, pos)) for pos in positions] == [
        "Word block 3 / 1:1 block 1 / text box 1 block 2",
        "Word block 3 / 1:2 block 1 / text box 1 block 2",
        "Word block 3 / 1:1 block 2 / text box 1 block 2",
    ]


def embed(word, items):
    source = zipfile.ZipFile(io.BytesIO(word))
    body = ET.fromstring(source.read("word/document.xml"))
    rels = ET.fromstring(source.read("word/_rels/document.xml.rels"))
    types = ET.fromstring(source.read("[Content_Types].xml"))
    paragraph = body.find(f"./{{{WORD}}}body/{{{WORD}}}p")
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as dest:
        for index, (name, payload) in enumerate(items):
            ref = f"rId{200 + index}"
            attrs = {"Id": ref, "Type": OFFICE + "/package", "Target": f"embeddings/{name}"}
            if payload is None:
                attrs.update(TargetMode="External", Target="https://example.org/material.pdf")
            else:
                path = f"word/embeddings/{name}"
                dest.writestr(path, payload)
                ET.SubElement(
                    types,
                    f"{{{TYPES}}}Override",
                    {
                        "PartName": f"/{path}",
                        "ContentType": "application/octet-stream",
                    },
                )
            ET.SubElement(rels, f"{{{REL}}}Relationship", attrs)
            run = ET.SubElement(paragraph, f"{{{WORD}}}r")
            obj = ET.SubElement(run, f"{{{WORD}}}object")
            ET.SubElement(obj, f"{{{OLE}}}OLEObject", {f"{{{OFFICE}}}id": ref})
        changed = {
            "word/document.xml": ET.tostring(body),
            "word/_rels/document.xml.rels": ET.tostring(rels),
            "[Content_Types].xml": ET.tostring(types),
        }
        for item in source.namelist():
            dest.writestr(item, changed.get(item) or source.read(item))
    source.close()
    return output.getvalue()


def test_attachment_switches_and_failed_payload(client, word_file):
    host = embed(
        word_file, [("chapter.pdf", source_pdf()), ("bad.pdf", b"%PDF-1.4\nbad"), ("link.pdf", None)]
    )
    args = {"files": {"file": ("host.docx", host)}}
    base = client.post("/v1/office/parse?includeMarkdown=true", **args)
    assert base.status_code == 200, base.text
    assert base.json()["attachments"] == []
    assert "chapter" in base.json()["doc"]["markdown"]
    parsed = client.post("/v1/office/parse?includeMarkdown=true&parseAttachments=true", **args)
    assert parsed.status_code == 200, parsed.text
    first, failed, external = parsed.json()["attachments"]
    assert first["status"] == "parsed"
    assert "STAYS" in first["doc"]["markdown"]
    assert first["blocks"][0]["source_location"]["page_number"] == 1
    assert first["source_location"]["block_index"] == 1
    assert failed["status"] == "failed" and external["status"] == "skipped"
    assert "STAYS" not in parsed.json()["doc"]["markdown"]


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_appendix_ranges_and_no_pdf_navigation_objects(client, word_file):
    input_pdf = PdfWriter(io.BytesIO(source_pdf()))
    input_pdf.add_attachment("metadata.txt", b"only in source pdf")
    input_pdf.add_annotation(0, Link(rect=(0, 0, 20, 20), url="https://example.org/"))
    pdf = io.BytesIO()
    input_pdf.write(pdf)
    host = embed(word_file, [("chapter.pdf", pdf.getvalue()), ("bad.pdf", b"%PDF-1.4\nbad")])
    result = client.post("/v1/office/preview.pdf?renderAttachments=true", files={"file": ("host.docx", host)})
    assert result.status_code == 200, result.text
    output = PdfReader(io.BytesIO(result.content))
    assert len(output.pages) == 4
    assert "chapter.pdf" in output.pages[1].extract_text()
    assert "bad.pdf" in output.pages[1].extract_text()
    assert "STAYS" in output.pages[2].extract_text()
    assert not output.attachments
    assert all(not page.get("/Annots") and not page.get("/AA") for page in output.pages)


def test_ole_native_wrapper_rejects_inconsistent_length():
    from document_service.attachments import decode_native
    from document_service.errors import ServiceError

    data = b"%PDF-1.4"
    content = (
        struct.pack("<H", 2)
        + b"chapter.pdf\0C:\\chapter.pdf\0"
        + bytes(8)
        + b"chapter.pdf\0"
        + struct.pack("<I", len(data))
        + data
    )
    label, actual = decode_native(struct.pack("<I", len(content)) + content)
    assert label == "chapter.pdf" and actual == data
    with pytest.raises(ServiceError):
        decode_native(struct.pack("<I", len(content)) + content[:-1])
