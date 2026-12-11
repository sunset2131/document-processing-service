import io
from copy import deepcopy

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches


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
    wrapper = parse_xml(f"<w:customXml {nsdecls('w', 'r')}>{xml}</w:customXml>")
    element.extend(list(wrapper))


def wrap_revision(element, kind, revision_id):
    revision = parse_xml(f'<w:{kind} {nsdecls("w")} w:id="{revision_id}" w:author="Test"/>')
    element.getparent().replace(element, revision)
    revision.append(element)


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
