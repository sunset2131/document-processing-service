import io

from openpyxl import Workbook


def workbook_bytes():
    book = Workbook()
    sheet = book.active
    sheet.title = "设备清单"
    sheet["C8"] = "交换机"
    sheet["F8"] = "=2+3"
    sheet["G9"] = "隐藏证据"
    sheet.row_dimensions[9].hidden = True
    sheet.merge_cells("A2:C2")
    book.create_sheet("秘密").sheet_state = "hidden"
    book["秘密"]["A1"] = "隐藏页"
    data = io.BytesIO()
    book.save(data)
    return data.getvalue()


def test_preserves_excel_coordinates(client):
    result = client.post("/v1/office/parse", files={"file": ("清单.xlsx", workbook_bytes())})
    assert result.status_code == 200, result.text
    data = result.json()
    assert data["doc"]["text"] == "交换机"
    sheet, hidden = data["blocks"]
    assert hidden["hidden"] is True
    assert sheet["merge_ranges"] == ["A2:C2"]
    row, hidden_row = sheet["children"]
    assert hidden_row["hidden"] is True
    assert row["source_location"]["row_number"] == 8
    cell, formula = row["children"]
    assert cell["source_location"]["cell_address"] == "C8"
    assert formula["formula"] == "=2+3" and formula["value"] is None


def test_parser_stops_before_building_oversize_text(tmp_path):
    import pytest

    from document_service.config import Limits
    from document_service.errors import ServiceError
    from document_service.models import Budget
    from document_service.office import inspect_office
    from document_service.parsers.xlsx import parse_xlsx

    book = Workbook()
    for row in range(1, 4):
        book.active.cell(row, 1, "中文" * 40)
    path = tmp_path / "long.xlsx"
    book.save(path)
    budget = Budget(Limits(json_bytes=400))
    package = inspect_office(path, budget, "xlsx")
    with pytest.raises(ServiceError) as caught:
        parse_xlsx(package, budget)
    assert caught.value.code == "RESULT_LIMIT_EXCEEDED"
    assert budget.text_bytes == 240
