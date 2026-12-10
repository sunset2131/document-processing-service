import zipfile
from dataclasses import dataclass, field

from docx import Document
from docx.oxml.ns import qn
from docx.table import _Cell
from docx.text.paragraph import Paragraph

from ..errors import ServiceError
from ..models import Block, Budget, EmbeddedAttachment, ParsedDocument, location, warning
from ..office import OfficePackage, Relationship, local_name

SUPPORTED = {"p", "tbl"}


@dataclass
class WordParser:
    doc: object
    relations: dict[str, Relationship]
    budget: Budget | None
    blocks: list[Block] = field(default_factory=list)
    text: list[str] = field(default_factory=list)
    embedded: list[EmbeddedAttachment] = field(default_factory=list)
    warnings: list[dict] = field(default_factory=list)
    numbering_counts: dict[tuple[int, int], int] = field(default_factory=dict)

    def parse(self) -> ParsedDocument:
        for index, element in enumerate(self.doc.element.body, start=1):
            name = local_name(element.tag)
            position = location(block_index=index)
            if name in SUPPORTED:
                self.blocks.extend(self.read_block(element, self.doc, position))
            elif name not in {"sectPr", "bookmarkStart", "bookmarkEnd", "proofErr"}:
                self.warnings.append(
                    warning("WORD_BLOCK_SKIPPED", "A Word body block was skipped.", position)
                )
        if any(link.kind in {"header", "footer"} for link in self.relations.values()):
            self.warnings.append(
                warning("WORD_SECONDARY_CONTENT_SKIPPED", "Headers and footers are outside the body.")
            )
        return ParsedDocument(self.blocks, "\n".join(self.text), self.warnings, self.embedded)

    def read_block(self, element, parent, position: dict) -> list[Block]:
        if local_name(element.tag) == "tbl":
            return [self.read_table(element, parent, position)]
        paragraph = Paragraph(element, parent)
        text = paragraph.text
        block = {"type": "paragraph", "text": text, "source_location": position}
        self.add_paragraph_semantics(paragraph, block)
        if text.strip() and self.budget is not None:
            self.budget.add_text(text)
            self.text.append(text)
        extras = self.inline_objects(element, position)
        if any(local_name(part.tag) == "txbxContent" for part in element.iter()):
            self.warnings.append(warning("WORD_TEXTBOX_SKIPPED", "Text-box text was skipped.", position))
        return [block, *extras]

    def add_paragraph_semantics(self, paragraph: Paragraph, block: Block) -> None:
        props = paragraph._p.pPr
        style = paragraph.style
        while style is not None:
            style_props = style.element.find(qn("w:pPr"))
            if props is None:
                props = style_props
            # Built-in outline styles use stable ids or names.
            for label in (style.style_id or "", style.name or ""):
                if label.lower().startswith("heading"):
                    level = label[7:].strip()
                    if level in {"1", "2", "3", "4", "5", "6"}:
                        block["heading_level"] = int(level)
            if props is not None and props.find(qn("w:numPr")) is not None:
                break
            if style_props is not None and style_props.find(qn("w:numPr")) is not None:
                props = style_props
                break
            style = style.base_style
        if props is None:
            return
        outline = props.find(qn("w:outlineLvl"))
        if outline is not None and outline.get(qn("w:val")) in {"0", "1", "2", "3", "4", "5"}:
            block["heading_level"] = int(outline.get(qn("w:val"))) + 1
        num_props = props.find(qn("w:numPr"))
        if num_props is not None:
            self.add_numbering(num_props, block)

    def add_numbering(self, props, block: Block) -> None:
        num_id = child_int(props, "numId", 0)
        level_id = child_int(props, "ilvl", 0)
        if not num_id or not 0 <= level_id <= 8:
            return
        numbering = self.doc.part.numbering_part.element
        num = next((n for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == str(num_id)), None)
        if num is None:
            return
        abstract_id = child_int(num, "abstractNumId", -1)
        definition = next(
            (
                n
                for n in numbering.findall(qn("w:abstractNum"))
                if n.get(qn("w:abstractNumId")) == str(abstract_id)
            ),
            None,
        )
        if definition is None:
            return
        level = next(
            (n for n in definition.findall(qn("w:lvl")) if n.get(qn("w:ilvl")) == str(level_id)), None
        )
        override = next(
            (n for n in num.findall(qn("w:lvlOverride")) if n.get(qn("w:ilvl")) == str(level_id)), None
        )
        if override is not None and override.find(qn("w:lvl")) is not None:
            level = override.find(qn("w:lvl"))
        if level is None:
            return
        fmt = level.find(qn("w:numFmt"))
        kind = fmt.get(qn("w:val")) if fmt is not None else None
        if kind in (None, "none"):
            return
        block["list_level"] = level_id + 1
        block["list_kind"] = "unordered" if kind == "bullet" else "ordered"
        if kind == "decimal":
            for slot in list(self.numbering_counts):
                if slot[0] == num_id and slot[1] > level_id:
                    del self.numbering_counts[slot]
            start = child_int(level, "start", 1)
            if override is not None:
                start = child_int(override, "startOverride", start)
            counter = (num_id, level_id)
            ordinal = self.numbering_counts.get(counter, start - 1) + 1
            self.numbering_counts[counter] = ordinal
            if 0 <= ordinal <= 999_999_999:
                block["list_ordinal"] = ordinal

    def inline_objects(self, element, position: dict) -> list[Block]:
        blocks = []
        for child in element.iter():
            name = local_name(child.tag)
            if name in {"drawing", "pict"} and not any(
                local_name(parent.tag) in {"pict", "drawing", "object"} for parent in child.iterancestors()
            ):
                label = next(
                    (
                        part.get("descr") or part.get("title")
                        for part in child.iter()
                        if local_name(part.tag) == "docPr"
                    ),
                    None,
                )
                image_ref = next(
                    (
                        part.get(qn("r:embed")) or part.get(qn("r:id"))
                        for part in child.iter()
                        if local_name(part.tag) in {"blip", "imagedata"}
                    ),
                    None,
                )
                if not image_ref and not label:
                    continue
                image = {"type": "image", "source_location": position}
                if label:
                    image["alt_text"] = label
                blocks.append(image)
            if name not in {"OLEObject", "objectEmbed", "objectLink"}:
                continue
            relation = self.relations.get(child.get(qn("r:id"), ""))
            part = relation.target if relation else None
            filename = part.rsplit("/", 1)[-1] if part else None
            native = bool(relation and relation.kind == "oleObject")
            item = EmbeddedAttachment(f"att_{len(self.embedded) + 1}", part, filename, position, native)
            self.embedded.append(item)
            marker = {"type": "attachment", "attachment_id": item.id, "source_location": position}
            if filename:
                marker["file_name"] = filename
            blocks.append(marker)
        return blocks

    def read_table(self, element, parent, position: dict) -> Block:
        rows = []
        previous: dict[int, Block] = {}
        for row_number, row in enumerate(element.findall(qn("w:tr")), 1):
            props = row.find(qn("w:trPr"))
            header = props.find(qn("w:tblHeader")) if props is not None else None
            column = 1 + (child_int(props, "gridBefore", 0) if props is not None else 0)
            row_path = position.get("word_table_path", []) + [{"row_number": row_number}]
            row_block = {
                "type": "table_row",
                "children": [],
                "source_location": {**position, "word_table_path": row_path},
            }
            if header is not None and header.get(qn("w:val"), "1") not in {"false", "off", "0"}:
                row_block["is_header"] = True
            current = {}
            for cell in row.findall(qn("w:tc")):
                props = cell.find(qn("w:tcPr"))
                span = max(1, child_int(props, "gridSpan", 1)) if props is not None else 1
                merge = props.find(qn("w:vMerge")) if props is not None else None
                if (
                    merge is not None
                    and merge.get(qn("w:val"), "continue") == "continue"
                    and column in previous
                ):
                    anchor = previous[column]
                    anchor["row_span"] = anchor.get("row_span", 1) + 1
                    current[column] = anchor
                else:
                    cell_path = position.get("word_table_path", []) + [
                        {"row_number": row_number, "column_number": column}
                    ]
                    cell_block = {
                        "type": "cell",
                        "source_location": {**position, "word_table_path": cell_path},
                        "children": [],
                    }
                    if span > 1:
                        cell_block["column_span"] = span
                    owner = _Cell(cell, parent)
                    children = [node for node in cell if local_name(node.tag) != "tcPr"]
                    for index, node in enumerate(children, 1):
                        path = cell_path[:-1] + [{**cell_path[-1], "cell_block_index": index}]
                        source = {**position, "word_table_path": path}
                        kind = local_name(node.tag)
                        if kind in SUPPORTED:
                            cell_block["children"].extend(self.read_block(node, owner, source))
                        elif kind not in {"bookmarkStart", "bookmarkEnd", "proofErr"}:
                            self.warnings.append(
                                warning("WORD_BLOCK_SKIPPED", "A Word table cell block was skipped.", source)
                            )
                    row_block["children"].append(cell_block)
                    if merge is not None:
                        current[column] = cell_block
                column += span
            previous = current
            rows.append(row_block)
        return {"type": "table", "children": rows, "source_location": position}


def child_int(node, name: str, default: int) -> int:
    child = node.find(qn(f"w:{name}"))
    try:
        return int(child.get(qn("w:val"))) if child is not None else default
    except (ValueError, TypeError):
        return default


def parse_docx(
    package: OfficePackage, budget: Budget | None, *, require_content: bool = True
) -> ParsedDocument:
    try:
        doc = Document(package.path)
        with zipfile.ZipFile(package.path) as archive:
            parser = WordParser(doc, package.relationships(archive, package.main), budget)
            result = parser.parse()
    except (ValueError, KeyError, OSError, AttributeError, SyntaxError) as exc:
        raise ServiceError("DOCUMENT_CORRUPT") from exc
    if (
        require_content
        and not result.text.strip()
        and not any(block["type"] != "paragraph" for block in result.blocks)
    ):
        raise ServiceError("DOCUMENT_NO_USABLE_CONTENT")
    if not result.text.strip():
        result.warnings.append(
            warning("IMAGE_TEXT_NOT_EXTRACTED", "No text was extracted from image content.")
        )
    return result
