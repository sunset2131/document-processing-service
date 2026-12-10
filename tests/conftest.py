import io

import pytest
from docx import Document
from fastapi.testclient import TestClient

from document_service.app import create_app
from document_service.config import Settings


@pytest.fixture
def client(tmp_path):
    settings = Settings(tokens={"platform": "test-token", "other": "test-other"}, work_root=tmp_path)
    with TestClient(create_app(settings), headers={"Authorization": "Bearer test-token"}) as test_client:
        yield test_client


@pytest.fixture
def word_file():
    doc = Document()
    doc.add_heading("审核说明", level=1)
    doc.add_paragraph("第一段")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(0, 1)).text = "汇总"
    table.cell(1, 0).text = "交换机"
    doc.add_paragraph("结束")
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()
