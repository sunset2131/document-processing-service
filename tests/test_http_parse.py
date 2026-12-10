import io
import zipfile

PARSE = "/v1/office/parse"


def test_docx_order_and_positions(client, word_file):
    response = client.post(PARSE, files={"file": ("材料.docx", word_file)})
    assert response.status_code == 200, response.text
    body = response.json()
    assert response.headers["x-request-id"] == body["request_id"]
    assert "第一段" in body["doc"]["text"]
    assert "markdown" not in body["doc"]
    assert [block["type"] for block in body["blocks"]] == ["paragraph", "paragraph", "table", "paragraph"]
    first_cell = body["blocks"][2]["children"][0]["children"][0]
    assert first_cell["column_span"] == 2
    assert first_cell["source_location"] == {
        "origin": "original",
        "block_index": 3,
        "word_table_path": [{"row_number": 1, "column_number": 1}],
    }


def test_upload_errors(client, word_file):
    assert (
        client.post(
            PARSE, files={"file": ("a.docx", word_file)}, headers={"Authorization": "Bearer wrong"}
        ).status_code
        == 401
    )
    assert client.post(PARSE).status_code == 400
    assert (
        client.post(
            PARSE, files=[("file", ("a.docx", word_file)), ("file", ("b.docx", word_file))]
        ).status_code
        == 400
    )
    assert client.post(PARSE, files={"file": ("a.doc", word_file)}).status_code == 415
    assert client.post(PARSE, files={"file": ("a.xlsx", word_file)}).status_code == 415
    res = client.post(PARSE, files={"file": ("bad.docx", b"PK\x03\x04corrupt")})
    assert res.status_code == 422
    assert res.json()["code"] == "DOCUMENT_CORRUPT"


def test_archive_part_limit(client, word_file):
    output = io.BytesIO()
    with (
        zipfile.ZipFile(io.BytesIO(word_file)) as source,
        zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as dest,
    ):
        for name in source.namelist():
            dest.writestr(name, source.read(name))
        dest.writestr("word/oversized.bin", bytes(32 * 1024**2 + 1))
    res = client.post(PARSE, files={"file": ("limited.docx", output.getvalue())})
    assert res.status_code == 413
    assert res.json()["code"] == "INPUT_LIMIT_EXCEEDED"


def test_unsupported_word_cell_block_keeps_source_index_and_warning(client):
    from docx import Document
    from docx.oxml import OxmlElement

    output = io.BytesIO()
    doc = Document()
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    cell._tc.insert(1, OxmlElement("w:sdt"))
    cell.paragraphs[0].text = "可定位"
    doc.save(output)
    response = client.post(PARSE, files={"file": ("table.docx", output.getvalue())})
    assert response.status_code == 200
    data = response.json()
    paragraph = data["blocks"][0]["children"][0]["children"][0]["children"][0]
    assert paragraph["source_location"]["word_table_path"][0]["cell_block_index"] == 2
    warning = next(w for w in data["warnings"] if w["code"] == "WORD_BLOCK_SKIPPED")
    assert warning["source_location"]["word_table_path"][0]["cell_block_index"] == 1
