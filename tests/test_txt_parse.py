import pytest
from fastapi.testclient import TestClient

from document_service.app import create_app
from document_service.config import Limits, Settings

PARSE = "/v1/office/parse"


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16", "utf-32", "gbk", "gb18030"])
def test_text_encoding_and_original_lines(client, encoding):
    payload = "第一行\r\n\r第二行\n带\t列\r\n".encode(encoding)
    response = client.post(f"{PARSE}?parseAttachments=true", files={"file": ("材料.TXT", payload)})
    assert response.status_code == 200, response.text
    parsed = response.json()
    assert parsed["doc"] == {"file_name": "材料.TXT", "format": "txt", "text": "第一行\n\n第二行\n带\t列\n"}
    assert parsed["attachments"] == []
    assert [(block["source_location"]["line_number"], block["text"]) for block in parsed["blocks"]] == [
        (1, "第一行"),
        (3, "第二行"),
        (4, "带\t列"),
    ]


@pytest.mark.parametrize(
    "payload, status, code",
    [
        (b" \r\n\t", 422, "DOCUMENT_NO_USABLE_CONTENT"),
        (b"\xef\xbb\xbf\xff", 422, "DOCUMENT_TEXT_ENCODING_UNSUPPORTED"),
        (b"a\x00b", 415, "UNSUPPORTED_FORMAT"),
        (b"%PDF-1.4\ntext", 415, "UNSUPPORTED_FORMAT"),
    ],
)
def test_invalid_text(client, payload, status, code):
    response = client.post(PARSE, files={"file": ("sample.txt", payload)})
    assert (response.status_code, response.json()["code"]) == (status, code)


@pytest.mark.parametrize(
    "text",
    ["“Audit owner”: André\r\n", "José’s café — ‘ready’\r\n\r\nStatus\tReady"],
    ids=["synthetic-double-quotes", "synthetic-single-quotes"],
)
def test_resaving_synthetic_western_text_as_utf8(client, text):
    legacy = client.post(PARSE, files={"file": ("synthetic.txt", text.encode("cp1252"))})
    assert (legacy.status_code, legacy.json()["code"]) == (422, "DOCUMENT_TEXT_ENCODING_UNSUPPORTED")

    resaved = client.post(PARSE, files={"file": ("synthetic.txt", text.encode("utf-8"))})
    assert resaved.status_code == 200, resaved.text
    parsed = resaved.json()
    normalized = text.replace("\r\n", "\n")
    assert parsed["doc"]["text"] == normalized
    assert [(block["source_location"]["line_number"], block["text"]) for block in parsed["blocks"]] == [
        (number, line) for number, line in enumerate(normalized.split("\n"), 1) if line
    ]
    assert parsed["warnings"] == []


def test_text_markdown_and_preview_contract(client):
    payload = b"PK description\r\n\r\n# <tag> [external](https://example.com)"
    response = client.post(f"{PARSE}?includeMarkdown=true", files={"file": ("readme.txt", payload)})
    assert response.status_code == 200, response.text
    assert response.json()["doc"]["markdown"].startswith("PK description\n\n\\# \\<tag\\>")
    response = client.post("/v1/office/preview.pdf", files={"file": ("readme.txt", payload)})
    assert (response.status_code, response.json()["code"]) == (415, "UNSUPPORTED_FORMAT")


def test_text_line_blocks_count_toward_response_limit(tmp_path):
    settings = Settings(tokens={"tests": "test"}, work_root=tmp_path, limits=Limits(json_bytes=700))
    with TestClient(create_app(settings), headers={"Authorization": "Bearer test"}) as client:
        response = client.post(PARSE, files={"file": ("sample.txt", b"x\n" * 50)})
    assert (response.status_code, response.json()["code"]) == (422, "RESULT_LIMIT_EXCEEDED")
