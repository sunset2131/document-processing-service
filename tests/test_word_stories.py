import io
from copy import deepcopy

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches
from test_pdf_parse import source_pdf


def add_textbox(paragraph, text, *, with_fallback=False):
    body = f"<w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent>"
    vml = f"<w:pict><v:shape><v:textbox>{body}</v:textbox></v:shape></w:pict>"
    xml = vml
    if with_fallback:
        xml = (
            '<mc:AlternateContent><mc:Choice Requires="wps">'
            f"<w:drawing><wps:wsp><wps:txbx>{body}</wps:txbx></wps:wsp></w:drawing>"
            f"</mc:Choice><mc:Fallback>{vml}</mc:Fallback></mc:AlternateContent>"
        )
    run = parse_xml(
        f'<w:r {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f"{xml}</w:r>"
    )
    paragraph._p.append(run)
    return run.find(f".//{qn('w:txbxContent')}")


def saved(document):
    data = io.BytesIO()
    document.save(data)
    return data.getvalue()


def wrap_in_content_control(element):
    control = parse_xml(f"<w:sdt {nsdecls('w')}><w:sdtPr/><w:sdtContent/></w:sdt>")
    element.getparent().replace(element, control)
    control[-1].append(element)


def descendants(block):
    yield block
    for child in block.get("children", []):
        yield from descendants(child)


def test_word_supplemental_content_is_ordered_and_emitted_once(client):
    doc = Document()
    first = doc.sections[0]
    first.header.paragraphs[0].text = "共享页眉"
    first.first_page_header.is_linked_to_previous = False  # An empty, explicitly defined part.
    first.footer.paragraphs[0].text = "首页脚"
    paragraph = doc.add_paragraph("正文")
    add_textbox(paragraph, "")
    box = add_textbox(paragraph, "文本框证据", with_fallback=True)
    box_table = Document().add_table(rows=1, cols=1)
    box_table.cell(0, 0).text = "文本框表格"
    box.append(deepcopy(box_table._tbl))

    second = doc.add_section()
    # An explicitly shared reference must be deduplicated just like an inherited one.
    shared = doc.sections[0]._sectPr.find(qn("w:headerReference"))
    second._sectPr.insert(0, deepcopy(shared))
    second.footer.is_linked_to_previous = False
    footer = second.footer
    footer.paragraphs[0].text = "次页脚"
    outer = footer.add_table(1, 1, Inches(5))
    nested = outer.cell(0, 0).add_table(1, 1)
    nested.cell(0, 0).text = "嵌套表格"
    add_textbox(nested.cell(0, 0).paragraphs[0], "嵌套文本框")
    doc.add_paragraph("正文末段")
    doc.add_section()  # Inherits the previous header and footer without new evidence.

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("stories.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    parsed = response.json()
    texts = [
        "正文",
        "文本框证据",
        "文本框表格",
        "正文末段",
        "共享页眉",
        "首页脚",
        "次页脚",
        "嵌套表格",
        "嵌套文本框",
    ]
    assert parsed["doc"]["text"].splitlines() == texts
    for text in texts:
        assert text in parsed["doc"]["markdown"]
    assert parsed["doc"]["markdown"].count("文本框证据") == 1
    assert parsed["warnings"] == []

    body_box = parsed["blocks"][1]
    assert body_box["source_location"] == {
        "origin": "original",
        "block_index": 1,
        "word_textbox_path": [{"textbox_index": 2}],
    }
    table_text = next(block for block in descendants(body_box) if block.get("text") == "文本框表格")
    table_source = table_text["source_location"]
    assert table_source["word_textbox_path"] == [{"textbox_index": 2, "block_index": 2}]
    assert table_source["word_table_path"] == [{"row_number": 1, "column_number": 1, "cell_block_index": 1}]
    header, first_footer, second_footer = parsed["blocks"][-3:]
    assert [part["type"] for part in (header, first_footer, second_footer)] == [
        "word_header",
        "word_footer",
        "word_footer",
    ]
    assert header["source_location"]["word_part"] == {
        "kind": "header",
        "path": "word/header1.xml",
        "section_number": 1,
        "variant": "default",
    }
    nested_text = next(block for block in descendants(second_footer) if block.get("text") == "嵌套文本框")
    nested_source = nested_text["source_location"]
    assert nested_source["word_part"]["section_number"] == 2
    assert nested_source["block_index"] == 2
    assert nested_source["word_textbox_path"] == [
        {
            "textbox_index": 1,
            "block_index": 1,
            "anchor_table_path": [
                {"row_number": 1, "column_number": 1, "cell_block_index": 2},
                {"row_number": 1, "column_number": 1, "cell_block_index": 1},
            ],
        }
    ]


def test_word_header_only_is_readable(client):
    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "只有页眉"
    response = client.post("/v1/office/parse", files={"file": ("header.docx", saved(doc))})
    assert response.status_code == 200, response.text
    assert response.json()["doc"]["text"] == "只有页眉"


def test_word_header_content_controls_keep_paragraphs_rows_and_positions(client):
    doc = Document()
    header = doc.sections[0].header
    paragraph = header.paragraphs[0]
    paragraph.add_run("前缀")
    wrap_in_content_control(paragraph.add_run("行内控件")._r)
    paragraph.add_run("后缀")
    paragraph._p.append(
        parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"><w:r><w:t>7</w:t></w:r></w:fldSimple>')
    )
    wrap_in_content_control(header.add_paragraph("块级控件")._p)
    table = header.add_table(2, 1, Inches(5))
    table.cell(0, 0).text = "第一行"
    table.cell(1, 0).text = "第二行"
    wrapped_cell = table.cell(1, 0)._tc
    wrap_in_content_control(table.rows[0]._tr)
    wrap_in_content_control(wrapped_cell)

    response = client.post("/v1/office/parse", files={"file": ("controls.docx", saved(doc))})
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"] == "前缀行内控件后缀7\n块级控件\n第一行\n第二行"
    assert result["warnings"] == []
    _, wrapped_paragraph, table_block = result["blocks"][-1]["children"]
    assert wrapped_paragraph["source_location"]["block_index"] == 2
    assert wrapped_paragraph["source_location"]["word_xml_path"] == [2, 2, 1]
    first, second = table_block["children"]
    assert first["source_location"]["word_table_path"] == [{"row_number": 1}]
    assert second["source_location"]["word_table_path"] == [{"row_number": 2}]
    assert first["source_location"]["word_xml_path"] == [3, 3, 2, 1]
    assert second["children"][0]["source_location"]["word_xml_path"] == [3, 4, 1, 2, 1]


def append_word_xml(element, xml):
    wrapper = parse_xml(f"<w:customXml {nsdecls('w', 'r', 'wp')}>{xml}</w:customXml>")
    element.extend(list(wrapper))


def wrap_revision(element, kind, revision_id):
    revision = parse_xml(f'<w:{kind} {nsdecls("w")} w:id="{revision_id}" w:author="Test"/>')
    element.getparent().replace(element, revision)
    revision.append(element)


def revise_paragraph_mark(paragraph, kind, revision_id):
    append_word_xml(
        paragraph._p.get_or_add_pPr(),
        f'<w:rPr><w:{kind} w:id="{revision_id}" w:author="Test"/></w:rPr>',
    )


def mark_move_range(paragraph, kind, range_id):
    paragraph._p.addprevious(
        parse_xml(
            f'<w:{kind}RangeStart {nsdecls("w")} w:id="{range_id}" w:name="auditMove" w:author="Test"/>'
        )
    )
    paragraph._p.addnext(parse_xml(f'<w:{kind}RangeEnd {nsdecls("w")} w:id="{range_id}"/>'))


def add_word_object(paragraph, reference="rIdMissing"):
    paragraph._p.append(
        parse_xml(
            f'<w:r {nsdecls("w", "r")} xmlns:o="urn:schemas-microsoft-com:office:office">'
            f'<w:object><o:OLEObject r:id="{reference}"/></w:object></w:r>'
        )
    )


def mark_cell_deleted(cell, revision_id):
    append_word_xml(cell._tc.get_or_add_tcPr(), f'<w:cellDel w:id="{revision_id}" w:author="Test"/>')


def assert_word_deleted_cell_outputs(client):
    doc = Document()
    removed, current = doc.add_table(rows=1, cols=2).rows[0].cells
    removed.text = "RemovedCell"
    current.text = "CurrentOwner"
    mark_cell_deleted(removed, 1)
    append_word_xml(
        current._tc.get_or_add_tcPr(),
        '<w:tcPrChange w:id="2" w:author="Test"><w:tcPr>'
        '<w:cellDel w:id="3" w:author="Test"/></w:tcPr></w:tcPrChange>',
    )

    response = client.post(
        "/v1/office/parse?includeMarkdown=true&parseAttachments=true",
        files={"file": ("two-cells.docx", saved(doc))},
    )
    assert response.status_code == 200, response.text
    result = response.json()
    (table,) = result["blocks"]
    blocks = list(descendants(table))
    block_text = "\n".join(block.get("text", "") for block in blocks)
    outputs = [result["doc"]["text"], block_text, result["doc"]["markdown"]]
    assert [output.count("RemovedCell") for output in outputs] == [0, 0, 0]
    assert [output.count("CurrentOwner") for output in outputs] == [1, 1, 1]
    (cell,) = (block for block in blocks if block["type"] == "cell")
    assert cell["source_location"]["word_table_path"] == [{"row_number": 1, "column_number": 2}]
    assert result["warnings"] == []


def test_word_deleted_cell_keeps_only_current_evidence(client):
    assert_word_deleted_cell_outputs(client)


def test_word_deleted_spanning_cell_skips_objects_and_keeps_physical_columns(client):
    doc = Document()
    table = doc.add_table(rows=1, cols=6)
    omitted = table.cell(0, 0)
    removed = table.cell(0, 1).merge(table.cell(0, 2))
    current = table.cell(0, 3).merge(table.cell(0, 4))
    right = table.cell(0, 5)
    omitted._tc.getparent().remove(omitted._tc)
    append_word_xml(table.rows[0]._tr.get_or_add_trPr(), '<w:gridBefore w:val="1"/>')
    removed.text, current.text, right.text = "RemovedCell", "CurrentOwner", "RightCell"
    mark_cell_deleted(removed, 1)
    wrap_in_content_control(removed._tc)
    hidden = removed.paragraphs[0]
    add_textbox(hidden, "RemovedTextbox")
    append_word_xml(
        hidden._p, '<w:r><w:drawing><wp:docPr id="1" name="hidden" descr="RemovedImage"/></w:drawing></w:r>'
    )
    removed.add_table(1, 1).cell(0, 0).text = "RemovedNestedTable"
    for cell, filename in ((removed, "RemovedAttachment.pdf"), (current, "CurrentAttachment.pdf")):
        part = Part(PackURI(f"/word/embeddings/{filename}"), "application/pdf", source_pdf())
        ref = doc.part.relate_to(part, RELATIONSHIP_TYPE.PACKAGE)
        add_word_object(cell.paragraphs[0], ref)

    response = client.post(
        "/v1/office/parse?includeMarkdown=true&parseAttachments=true",
        files={"file": ("deleted-spanning-cell.docx", saved(doc))},
    )
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"].splitlines() == ["CurrentOwner", "RightCell"]
    assert "Removed" not in response.text
    assert result["warnings"] == []
    (table_block,) = result["blocks"]
    assert [block["type"] for block in descendants(table_block)] == [
        "table",
        "table_row",
        "cell",
        "paragraph",
        "attachment",
        "cell",
        "paragraph",
    ]
    (row,) = table_block["children"]
    current_cell, right_cell = row["children"]
    assert current_cell["column_span"] == 2
    assert [cell["source_location"]["word_table_path"] for cell in (current_cell, right_cell)] == [
        [{"row_number": 1, "column_number": column}] for column in (4, 6)
    ]
    (attachment,) = result["attachments"]
    assert attachment["id"] == "att_1"
    assert attachment["file_name"] == "CurrentAttachment.pdf"
    assert attachment["status"] == "parsed"
    assert attachment["source_location"]["word_table_path"] == [
        {"row_number": 1, "column_number": 4, "cell_block_index": 1}
    ]


def test_word_deleted_cells_interrupt_merges_and_keep_visible_continuation_rows(client):
    doc = Document()
    table = doc.add_table(rows=6, cols=2)
    cells = [row.cells for row in table.rows]
    for cell, text in (
        (cells[0][0], "MergeAnchor"),
        (cells[0][1], "RemovedStart"),
        (cells[1][0], "IgnoredContinuation"),
        (cells[2][0], "RemovedContinuation"),
        (cells[2][1], "AfterDeletedStart"),
        (cells[3][0], "AfterDeletedContinuation"),
        (cells[4][0], "RemovedRow"),
        (cells[5][0], "AfterOmittedRow"),
    ):
        cell.text = text
    for number, row in enumerate(cells):
        value = ' w:val="restart"' if number == 0 else ""
        append_word_xml(row[0]._tc.get_or_add_tcPr(), f"<w:vMerge{value}/>")
    append_word_xml(cells[0][1]._tc.get_or_add_tcPr(), '<w:vMerge w:val="restart"/>')
    for number in (2, 3):
        append_word_xml(cells[number][1]._tc.get_or_add_tcPr(), "<w:vMerge/>")
    for revision_id, cell in enumerate((cells[0][1], cells[1][1], cells[2][0], *cells[4]), 1):
        mark_cell_deleted(cell, revision_id)

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("deleted-cell-merges.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    result = response.json()
    texts = ["MergeAnchor", "AfterDeletedStart", "AfterDeletedContinuation", "AfterOmittedRow"]
    assert result["doc"]["text"].splitlines() == texts
    assert all(result["doc"]["markdown"].count(text) == 1 for text in texts)
    assert "Removed" not in response.text and "IgnoredContinuation" not in response.text
    assert result["warnings"] == []
    (table_block,) = result["blocks"]
    rows = table_block["children"]
    assert [row["source_location"]["word_table_path"] for row in rows] == [
        [{"row_number": number}] for number in (1, 2, 3, 4, 6)
    ]
    assert rows[1]["children"] == []
    (first_anchor,) = rows[0]["children"]
    (second_anchor,) = rows[2]["children"]
    assert first_anchor["row_span"] == second_anchor["row_span"] == 2
    assert second_anchor["source_location"]["word_table_path"] == [{"row_number": 3, "column_number": 2}]
    assert "row_span" not in rows[3]["children"][0]
    assert rows[-1]["children"][0]["source_location"]["word_table_path"] == [
        {"row_number": 6, "column_number": 1}
    ]


def test_word_table_with_all_cells_deleted_is_omitted(client):
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    for revision_id, cell in enumerate(table.rows[0].cells, 1):
        cell.text = "RemovedCell"
        mark_cell_deleted(cell, revision_id)

    path = "/v1/office/parse?includeMarkdown=true&parseAttachments=true"
    response = client.post(path, files={"file": ("all-cells-deleted.docx", saved(doc))})
    assert response.status_code == 422, response.text
    assert response.json()["code"] == "DOCUMENT_NO_USABLE_CONTENT"

    doc.add_paragraph("VisibleBody")
    response = client.post(path, files={"file": ("all-cells-deleted.docx", saved(doc))})
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"] == result["doc"]["markdown"] == "VisibleBody"
    assert result["warnings"] == result["attachments"] == []
    (paragraph,) = result["blocks"]
    assert paragraph["type"] == "paragraph"
    assert paragraph["source_location"]["block_index"] == 2


def test_word_body_revisions_keep_current_field_values_in_order(client):
    doc = Document()
    paragraph = doc.add_paragraph("审核字段 ")
    append_word_xml(
        paragraph._p,
        """
        <w:del w:id="1" w:author="Test"><w:r><w:delText>旧正文值</w:delText></w:r></w:del>
        <w:ins w:id="2" w:author="Test"><w:r><w:t>新正文值</w:t><w:tab/></w:r></w:ins>
        <w:moveFrom w:id="3" w:author="Test">
          <w:r><w:t>移出值</w:t></w:r>
        </w:moveFrom>
        <w:hyperlink w:anchor="audit">
          <w:moveTo w:id="4" w:author="Test"><w:r><w:t>移入值</w:t></w:r></w:moveTo>
          <w:r><w:t>链接</w:t></w:r>
        </w:hyperlink>
        <w:sdt><w:sdtPr/><w:sdtContent>
          <w:ins w:id="5" w:author="Test"><w:r><w:br/><w:t>控件值</w:t></w:r></w:ins>
        </w:sdtContent></w:sdt>
        <w:fldSimple w:instr="PAGE">
          <w:del w:id="6" w:author="Test"><w:r><w:delText>旧页码</w:delText></w:r></w:del>
          <w:ins w:id="7" w:author="Test"><w:r><w:t>7</w:t></w:r></w:ins>
        </w:fldSimple>
        <w:r><w:fldChar w:fldCharType="begin"/><w:instrText> DATE </w:instrText>
          <w:fldChar w:fldCharType="separate"/><w:t>域结果</w:t><w:fldChar w:fldCharType="end"/>
        </w:r>
        """,
    )
    doc.add_paragraph("正文结束")

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("body-revisions.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    result = response.json()
    current = "审核字段 新正文值\t移入值链接\n控件值7域结果"
    assert result["doc"]["text"] == f"{current}\n正文结束"
    assert result["blocks"] == [
        {"type": "paragraph", "text": text, "source_location": {"origin": "original", "block_index": index}}
        for index, text in enumerate([current, "正文结束"], 1)
    ]
    assert result["doc"]["markdown"].strip() == "审核字段 新正文值 移入值链接\n控件值7域结果\n\n正文结束"
    assert result["warnings"] == []


def test_word_textbox_and_shared_header_revisions_keep_visible_evidence_once(client):
    doc = Document()
    header = doc.sections[0].header.paragraphs[0]
    header.text = "共享页眉 "
    append_word_xml(
        header._p,
        """
        <w:del w:id="1" w:author="Test"><w:r><w:delText>旧页眉值</w:delText></w:r></w:del>
        <w:ins w:id="2" w:author="Test"><w:r><w:t>新页眉值</w:t></w:r></w:ins>
        """,
    )
    host = doc.add_paragraph("宿主 ")
    add_textbox(host, "删除文本框")
    wrap_revision(host._p[-1], "del", 3)
    add_textbox(host, "移出文本框")
    wrap_revision(host._p[-1], "moveFrom", 4)
    box = add_textbox(host, "文本框字段 ", with_fallback=True)
    alternate = host._p[-1][0]
    alternate[1].find(f".//{qn('w:t')}").text = "兼容副本"
    wrap_revision(host._p[-1], "ins", 5)
    append_word_xml(
        box[0],
        """
        <w:del w:id="6" w:author="Test"><w:r><w:delText>旧文本框值</w:delText></w:r></w:del>
        <w:ins w:id="7" w:author="Test"><w:r><w:t>新文本框值</w:t></w:r></w:ins>
        """,
    )
    add_textbox(host, "移入文本框")
    wrap_revision(host._p[-1], "moveTo", 8)
    host.add_run("结束")
    second = doc.add_section()
    shared = doc.sections[0]._sectPr.find(qn("w:headerReference"))
    second._sectPr.insert(0, deepcopy(shared))
    doc.add_section()

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("story-revisions.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    result = response.json()
    texts = ["宿主 结束", "文本框字段 新文本框值", "移入文本框", "共享页眉 新页眉值"]
    assert result["doc"]["text"].splitlines() == texts
    assert [line for line in result["doc"]["markdown"].splitlines() if line] == texts
    assert result["warnings"] == []
    assert [
        block["text"] for top in result["blocks"] for block in descendants(top) if block.get("text")
    ] == texts
    host_block, inserted_box, moved_box = result["blocks"][:3]
    assert host_block["source_location"] == {"origin": "original", "block_index": 1}
    for index, box_block in enumerate([inserted_box, moved_box], 1):
        assert box_block["type"] == "word_textbox"
        assert box_block["source_location"] == {
            "origin": "original",
            "block_index": 1,
            "word_textbox_path": [{"textbox_index": index}],
        }
        assert box_block["children"][0]["source_location"] == {
            **box_block["source_location"],
            "word_textbox_path": [{"textbox_index": index, "block_index": 1}],
        }
    headers = [block for block in result["blocks"] if block["type"] == "word_header"]
    assert len(headers) == 1
    part = {"kind": "header", "path": "word/header1.xml", "section_number": 1, "variant": "default"}
    assert headers[0]["source_location"] == {"origin": "original", "word_part": part}
    assert headers[0]["children"][0]["source_location"] == {**headers[0]["source_location"], "block_index": 1}


def test_word_deleted_rows_exclude_contents_and_keep_source_rows_and_visible_merges(client):
    doc = Document()
    table = doc.add_table(rows=5, cols=3)
    cells = [row.cells for row in table.rows]
    for cell, text in (
        (cells[0][0], "可见合并起点"),
        (cells[1][1], "删除的合并起点"),
        (cells[1][2], "删除行正文"),
        (cells[2][1], "可见承接"),
        (cells[2][2], "插入行"),
        (cells[3][0], "删除的另一合并起点"),
        (cells[4][0], "可见新起点"),
        (cells[4][2], "可见末行"),
    ):
        cell.text = text
    for number, value in enumerate(("restart", "continue", "continue", "restart", "continue")):
        append_word_xml(cells[number][0]._tc.get_or_add_tcPr(), f'<w:vMerge w:val="{value}"/>')
    for number, value in enumerate(("restart", "continue", "continue", "continue"), 1):
        append_word_xml(cells[number][1]._tc.get_or_add_tcPr(), f'<w:vMerge w:val="{value}"/>')
    for number, kind in ((1, "del"), (2, "ins"), (3, "del")):
        append_word_xml(
            table.rows[number]._tr.get_or_add_trPr(), f'<w:{kind} w:id="{number}" w:author="Test"/>'
        )
    # Removing the entire row also removes the gap from its individually deleted continuation.
    mark_cell_deleted(cells[1][0], 9)
    hidden = cells[1][2].paragraphs[0]
    add_word_object(hidden)
    add_textbox(hidden, "删除行文本框")
    append_word_xml(
        hidden._p, '<w:r><w:drawing><wp:docPr id="1" name="hidden" descr="删除行图片"/></w:drawing></w:r>'
    )
    cells[1][2].add_table(1, 1).cell(0, 0).text = "删除行内的表格"
    add_word_object(cells[4][2].paragraphs[0])
    nested = cells[2][2].add_table(2, 1)
    nested.cell(0, 0).text = "删除的嵌套行"
    nested.cell(1, 0).text = "可见嵌套行"
    append_word_xml(nested.rows[0]._tr.get_or_add_trPr(), '<w:del w:id="5" w:author="Test"/>')
    wrap_in_content_control(table.rows[1]._tr)
    removed_table = doc.add_table(rows=1, cols=1)
    removed_table.cell(0, 0).text = "全表删除"
    append_word_xml(removed_table.rows[0]._tr.get_or_add_trPr(), '<w:del w:id="6" w:author="Test"/>')

    response = client.post(
        "/v1/office/parse?includeMarkdown=true&parseAttachments=true",
        files={"file": ("deleted-rows.docx", saved(doc))},
    )
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"].splitlines() == [
        "可见合并起点",
        "可见承接",
        "插入行",
        "可见嵌套行",
        "可见新起点",
        "可见末行",
    ]
    assert all(text in result["doc"]["markdown"] for text in result["doc"]["text"].splitlines())
    assert "删除" not in result["doc"]["markdown"] and "删除" not in str(result["blocks"])
    assert result["warnings"] == []
    (table_block,) = result["blocks"]
    rows = table_block["children"]
    assert [row["source_location"]["word_table_path"] for row in rows] == [
        [{"row_number": number}] for number in (1, 3, 5)
    ]
    assert rows[0]["children"][0]["row_span"] == rows[1]["children"][0]["row_span"] == 2
    assert "row_span" not in rows[2]["children"][0]
    (nested_text,) = (block for block in descendants(table_block) if block.get("text") == "可见嵌套行")
    assert nested_text["source_location"]["word_table_path"] == [
        {"row_number": 3, "column_number": 3, "cell_block_index": 2},
        {"row_number": 2, "column_number": 1, "cell_block_index": 1},
    ]
    (attachment,) = result["attachments"]
    assert attachment["id"] == "att_1"
    assert attachment["source_location"]["word_table_path"] == [
        {"row_number": 5, "column_number": 3, "cell_block_index": 1}
    ]


def test_word_deleted_and_moved_paragraph_marks_preserve_visible_text_and_numbering(client):
    doc = Document()
    first = doc.add_paragraph("10.0.", style="List Number")
    revise_paragraph_mark(first, "del", 1)
    second = doc.add_paragraph("0.1")
    add_textbox(second, "后半段的文本框")
    doc.add_paragraph("首项", style="List Number")
    moved_from = doc.add_paragraph("移出项", style="List Number")
    add_textbox(moved_from, "移出的对象")
    for node, revision_id in zip(list(moved_from._p)[1:], (3, 4), strict=True):
        wrap_revision(node, "moveFrom", revision_id)
    revise_paragraph_mark(moved_from, "moveFrom", 5)
    mark_move_range(moved_from, "moveFrom", 2)
    moved_to = doc.add_paragraph("移入项", style="List Number")
    wrap_revision(moved_to._p[-1], "moveTo", 7)
    revise_paragraph_mark(moved_to, "moveTo", 8)
    mark_move_range(moved_to, "moveTo", 6)
    doc.add_paragraph("末项", style="List Number")

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("paragraph-revisions.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"].splitlines() == ["10.0.0.1", "后半段的文本框", "首项", "移入项", "末项"]
    assert [line for line in result["doc"]["markdown"].splitlines() if line] == [
        r"10\.0\.0\.1",
        "后半段的文本框",
        "1. 首项",
        "2. 移入项",
        "3. 末项",
    ]
    assert result["warnings"] == []
    joined, textbox, *items = result["blocks"]
    assert joined["source_location"] == {
        "origin": "original",
        "block_index": 1,
        "word_paragraph_xml_paths": [[1, 1], [1, 2]],
    }
    assert textbox["source_location"]["block_index"] == 2
    assert [item["list_ordinal"] for item in items] == [1, 2, 3]
    assert [item["source_location"]["block_index"] for item in items] == [3, 8, 10]


def test_word_paragraph_revisions_use_local_cell_header_and_textbox_boundaries(client):
    doc = Document()
    before_table = doc.add_paragraph("表外")
    revise_paragraph_mark(before_table, "del", 1)
    table = doc.add_table(rows=1, cols=2)
    first_cell, second_cell = table.rows[0].cells
    first = first_cell.paragraphs[0]
    first.text = "左"
    revise_paragraph_mark(first, "del", 2)
    tail = first_cell.add_paragraph("格")
    revise_paragraph_mark(tail, "del", 3)
    second_cell.text = "右格"
    host = doc.add_paragraph("宿主")
    box = add_textbox(host, "")
    box.remove(box[0])
    append_word_xml(
        box,
        """
        <w:moveFromRangeStart w:id="4" w:name="auditMove" w:author="Test"/>
        <w:p><w:pPr><w:rPr><w:moveFrom w:id="5" w:author="Test"/></w:rPr></w:pPr>
          <w:r><w:t>框</w:t></w:r>
        </w:p>
        <w:moveFromRangeEnd w:id="4"/>
        <w:p><w:r><w:t>内</w:t></w:r></w:p>
        <w:moveToRangeStart w:id="6" w:name="auditMove" w:author="Test"/>
        <w:p><w:pPr><w:rPr><w:moveTo w:id="7" w:author="Test"/></w:rPr></w:pPr>
          <w:moveTo w:id="8" w:author="Test"><w:r><w:t>移入片段</w:t></w:r></w:moveTo>
        </w:p>
        <w:moveToRangeEnd w:id="6"/>
        """,
    )
    header = doc.sections[0].header
    head = header.paragraphs[0]
    head.text = "页"
    revise_paragraph_mark(head, "del", 10)
    header.add_paragraph("眉")

    response = client.post(
        "/v1/office/parse?includeMarkdown=true", files={"file": ("paragraph-scopes.docx", saved(doc))}
    )
    assert response.status_code == 200, response.text
    result = response.json()
    assert result["doc"]["text"].splitlines() == ["表外", "左格", "右格", "宿主", "框内", "移入片段", "页眉"]
    assert all(text in result["doc"]["markdown"] for text in result["doc"]["text"].splitlines())
    assert result["warnings"] == []
    _, table_block, _, box_block, head_block = result["blocks"]
    left, right = table_block["children"][0]["children"]
    assert [p["text"] for p in left["children"]] == ["左格"]
    assert [p["text"] for p in right["children"]] == ["右格"]
    assert left["children"][0]["source_location"]["word_table_path"] == [
        {"row_number": 1, "column_number": 1, "cell_block_index": 1}
    ]
    assert [p["source_location"]["word_textbox_path"] for p in box_block["children"]] == [
        [{"textbox_index": 1, "block_index": 2}],
        [{"textbox_index": 1, "block_index": 6}],
    ]
    assert head_block["children"][0]["source_location"]["word_paragraph_xml_paths"] == [[1], [2]]
