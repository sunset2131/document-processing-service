from fastapi.testclient import TestClient
from test_pdf_parse import source_pdf
from test_xlsx_parse import workbook_bytes

from document_service.app import create_app
from document_service.config import Limits, Settings

PARSE = "/v1/office/parse"


def test_markdown_is_opt_in_and_keeps_positions(client, word_file):
    args = {"files": {"file": ("材料.docx", word_file)}}
    base = client.post(PARSE, **args).json()
    version = client.post(f"{PARSE}?includeMarkdown=true", **args).json()
    assert "markdown" not in base["doc"]
    md = version["doc"].pop("markdown")
    assert "# 审核说明" in md
    assert "第一段" in md
    assert md.count("汇总") == 1
    assert base.pop("request_id") != version.pop("request_id")
    assert base == version


def test_spreadsheet_and_pdf_markdown(client):
    xlsx = client.post(f"{PARSE}?includeMarkdown=true", files={"file": ("a.xlsx", workbook_bytes())}).json()
    md = xlsx["doc"]["markdown"]
    assert "## 设备清单" in md and "| 行号 | C | F |" in md and "| 8 | 交换机 |" in md
    assert "=2" in md
    assert "隐藏页" not in md and "隐藏证据" not in md

    pdf = client.post(f"{PARSE}?includeMarkdown=true", files={"file": ("a.pdf", source_pdf())}).json()
    assert "## 第 1 页" in pdf["doc"]["markdown"] and "## 第 2 页" not in pdf["doc"]["markdown"]


def test_markdown_added_size_counts_toward_json_budget(client, word_file, tmp_path):
    args = {"files": {"file": ("材料.docx", word_file)}}
    total = len(client.post(PARSE, **args).content)
    settings = Settings(tokens={"platform": "example"}, work_root=tmp_path, limits=Limits(json_bytes=total))
    with TestClient(create_app(settings), headers={"Authorization": "Bearer example"}) as small_client:
        assert small_client.post(PARSE, **args).status_code == 200
        over = small_client.post(f"{PARSE}?includeMarkdown=true", **args)
    assert over.status_code == 422
    assert over.json()["code"] == "RESULT_LIMIT_EXCEEDED"


def test_pdf_table_preserves_visible_text_when_cells_are_incomplete():
    from document_service.config import Limits
    from document_service.markdown import render_markdown
    from document_service.models import Budget, ParsedDocument

    def text(value, bbox):
        return {"type": "text", "text": value, "source_location": {"bbox": bbox}}

    rows = [{"children": [{"text": "甲"}, {"text": "乙"}]}, {"children": [{"text": "丙"}, {"text": "丁"}]}]
    blocks = [
        {
            "type": "pdf_page",
            "source_location": {"page_number": 1},
            "children": [
                text("甲 补充说明 乙", [2, 2, 30, 10]),
                text("丙 丁", [2, 12, 30, 20]),
                {"type": "table", "source_location": {"bbox": [0, 0, 50, 24]}, "children": rows},
            ],
        }
    ]
    md = render_markdown(ParsedDocument(blocks, ""), "pdf", Budget(Limits()))
    assert "补充说明" in md
    assert "| 列" not in md
    blocks[0]["children"][0]["text"] = "甲 乙"
    md = render_markdown(ParsedDocument(blocks, ""), "pdf", Budget(Limits()))
    assert "| 甲 | 乙 |" in md and "甲 乙" not in md
