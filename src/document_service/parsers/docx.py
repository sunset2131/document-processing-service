import zipfile
from dataclasses import dataclass, field
from types import SimpleNamespace

from docx import Document
from docx.oxml.ns import qn
from docx.table import _Cell
from docx.text.paragraph import Paragraph

from ..errors import ServiceError
from ..models import Block, Budget, EmbeddedAttachment, ParsedDocument, location, warning
from ..office import OfficePackage, Relationship, local_name

MARKUP_COMPATIBILITY = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
PARAGRAPH = qn("w:p")
TABLE = qn("w:tbl")
CELL = qn("w:tc")
CELL_PROPERTIES = qn("w:tcPr")
TEXTBOX = qn("w:txbxContent")
CONTENT_CONTROL = qn("w:sdt")
CONTROL_CONTENT = qn("w:sdtContent")
SIMPLE_FIELD = qn("w:fldSimple")
RUN = qn("w:r")
INLINE_WRAPPERS = {qn("w:hyperlink"), SIMPLE_FIELD}
VISIBLE_REVISIONS = {qn("w:ins"), qn("w:moveTo")}
HIDDEN_REVISIONS = {qn("w:del"), qn("w:moveFrom")}
PARAGRAPH_MARK_PROPERTIES = f"{qn('w:pPr')}/{qn('w:rPr')}"
BLOCK_MARKERS = {
    qn(f"w:{name}")
    for name in (
        "sectPr",
        "bookmarkStart",
        "bookmarkEnd",
        "proofErr",
        "moveFromRangeStart",
        "moveFromRangeEnd",
        "moveToRangeStart",
        "moveToRangeEnd",
    )
}
RUN_TEXT = {qn(f"w:{name}") for name in ("br", "cr", "noBreakHyphen", "ptab", "t", "tab")}
OBJECT_CONTAINERS = {"drawing", "pict", "object"}


@dataclass
class WordParser:
    doc: object
    package: OfficePackage
    archive: zipfile.ZipFile
    budget: Budget | None
    text: list[str] = field(default_factory=list)
    embedded: list[EmbeddedAttachment] = field(default_factory=list)
    warnings: list[dict] = field(default_factory=list)
    numbering_counts: dict[tuple[int, int], int] = field(default_factory=dict)

    def parse(self) -> ParsedDocument:
        relations = self.package.relationships(self.archive, self.package.main)
        blocks = self.read_story(self.doc.element.body, self.doc, location(), relations)
        blocks.extend(self.read_header_footer(relations))
        return ParsedDocument(blocks, "\n".join(self.text), self.warnings, self.embedded)

    def read_header_footer(self, relations: dict[str, Relationship]) -> list[Block]:
        blocks = []
        seen = set()
        for number, section in enumerate(self.doc.element.sectPr_lst, 1):
            for kind, root in (("header", qn("w:hdr")), ("footer", qn("w:ftr"))):
                for ref in section.findall(qn(f"w:{kind}Reference")):
                    key = ref.get(qn("r:id"))
                    relation = relations.get(key)
                    story = self.doc.part.related_parts.get(key)
                    element = getattr(story, "element", None)
                    variant = ref.get(qn("w:type"), "default")
                    if (
                        relation is None
                        or relation.kind != kind
                        or not relation.target
                        or element is None
                        or element.tag != root
                        or variant not in {"default", "first", "even"}
                    ):
                        self.warnings.append(
                            warning("WORD_PART_UNAVAILABLE", "A Word header or footer could not be read.")
                        )
                        continue
                    if relation.target in seen:
                        continue
                    seen.add(relation.target)
                    source = location(
                        word_part={
                            "kind": kind,
                            "path": relation.target,
                            "section_number": number,
                            "variant": variant,
                        }
                    )
                    part_links = self.package.relationships(self.archive, relation.target)
                    children = self.read_story(element, SimpleNamespace(part=story), source, part_links)
                    if any(has_content(block) for block in children):
                        blocks.append(
                            {"type": f"word_{kind}", "source_location": source, "children": children}
                        )
        return blocks

    def read_story(self, element, parent, position: dict, relations: dict[str, Relationship]) -> list[Block]:
        preceding_counts = self.numbering_counts
        self.numbering_counts = {}
        block_label = "body block" if element.tag == qn("w:body") else "block"
        try:
            return self.read_blocks(element, parent, position, relations, block_label)
        finally:
            self.numbering_counts = preceding_counts

    def read_blocks(
        self, element, parent, position: dict, relations: dict[str, Relationship], block_label: str
    ) -> list[Block]:
        blocks = []
        paragraphs = []
        for child, source, index in block_children(element, position):
            if child.tag in BLOCK_MARKERS or child.tag in HIDDEN_REVISIONS:
                continue
            if child.tag == PARAGRAPH:
                paragraphs.append((child, source, index))
                mark = child.find(PARAGRAPH_MARK_PROPERTIES)
                if mark is not None and any(revision.tag in HIDDEN_REVISIONS for revision in mark):
                    continue
                blocks.extend(self.read_paragraph(paragraphs, parent, relations, end_mark=child))
                paragraphs.clear()
                continue
            if paragraphs:
                blocks.extend(self.read_paragraph(paragraphs, parent, relations))
                paragraphs.clear()
            if child.tag == TABLE:
                table = self.read_table(child, parent, source, relations)
                if table["children"]:
                    blocks.append(table)
            elif child.tag == CONTENT_CONTROL:
                blocks.extend(self.read_content_control(child, parent, source, relations))
            elif child.tag in VISIBLE_REVISIONS:
                blocks.extend(self.read_blocks(child, parent, source, relations, block_label))
            else:
                self.warnings.append(
                    warning("WORD_BLOCK_SKIPPED", f"A Word {block_label} was skipped.", source)
                )
        if paragraphs:
            blocks.extend(self.read_paragraph(paragraphs, parent, relations))
        return blocks

    def read_paragraph(
        self, paragraphs, parent, relations: dict[str, Relationship], *, end_mark=None
    ) -> list[Block]:
        fragments = []
        for element, source, index in paragraphs:
            text = "".join(inline_text(element))
            if (
                text
                or element is end_mark
                or any(
                    local_name(node.tag) in OBJECT_CONTAINERS or node.tag == TEXTBOX
                    for node, _ in inline_nodes(element)
                )
            ):
                fragments.append((element, source, index, text))
        if not fragments:
            return []
        position = fragments[0][1]
        if len(fragments) > 1:
            parent_path = xml_path(fragments[0][0].getparent())
            position = {
                **position,
                "word_paragraph_xml_paths": [[*parent_path, index] for _, _, index, _ in fragments],
            }
        text = "".join(fragment[3] for fragment in fragments)
        block = {"type": "paragraph", "text": text, "source_location": position}
        if end_mark is not None:
            self.add_paragraph_semantics(Paragraph(end_mark, parent), block)
        if text.strip() and self.budget is not None:
            self.budget.add_text(text)
            self.text.append(text)
        blocks = [block]
        for element, source, _, _ in fragments:
            blocks.extend(self.inline_objects(element, parent, source, relations))
        return blocks

    def read_content_control(
        self, element, parent, position: dict, relations: dict[str, Relationship]
    ) -> list[Block]:
        content = element.find(CONTROL_CONTENT)
        if content is None:
            self.warnings.append(
                warning("WORD_BLOCK_SKIPPED", "A Word content control has no content.", position)
            )
            return []
        return self.read_blocks(content, parent, position, relations, "content control block")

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
        try:
            numbering = self.doc.part.numbering_part.element
        except NotImplementedError:
            return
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

    def inline_objects(
        self, element, parent, position: dict, relations: dict[str, Relationship]
    ) -> list[Block]:
        blocks = []
        textbox_index = 0
        for child, inside_object in inline_nodes(element):
            name = local_name(child.tag)
            if child.tag == TEXTBOX:
                textbox_index += 1
                source = dict(xml_position(position, child))
                step = {"textbox_index": textbox_index}
                if table_path := source.pop("word_table_path", None):
                    step["anchor_table_path"] = table_path
                source["word_textbox_path"] = [*source.get("word_textbox_path", []), step]
                children = self.read_story(child, parent, source, relations)
                if any(has_content(block) for block in children):
                    blocks.append({"type": "word_textbox", "source_location": source, "children": children})
            elif name in {"drawing", "pict"} and not inside_object:
                graphics = [node for node, _ in inline_nodes(child)]
                label = next(
                    (
                        part.get("descr") or part.get("title")
                        for part in graphics
                        if local_name(part.tag) == "docPr"
                    ),
                    None,
                )
                image_ref = next(
                    (
                        part.get(qn("r:embed")) or part.get(qn("r:id"))
                        for part in graphics
                        if local_name(part.tag) in {"blip", "imagedata"}
                    ),
                    None,
                )
                if not image_ref and (not label or any(node.tag == TEXTBOX for node in graphics)):
                    continue
                image = {"type": "image", "source_location": position}
                if label:
                    image["alt_text"] = label
                blocks.append(image)
            if name not in {"OLEObject", "objectEmbed", "objectLink"}:
                continue
            relation = relations.get(child.get(qn("r:id"), ""))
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

    def read_table(self, element, parent, position: dict, relations: dict[str, Relationship]) -> Block:
        rows = []
        previous: dict[tuple[int, int], Block] = {}
        direct_rows = (
            (child, wrapped) for child, wrapped in content_children(element) if child.tag == qn("w:tr")
        )
        for row_number, (row, wrapped_row) in enumerate(direct_rows, 1):
            props = row.find(qn("w:trPr"))
            header = props.find(qn("w:tblHeader")) if props is not None else None
            row_deleted = props is not None and props.find(qn("w:del")) is not None
            column = 1 + (child_int(props, "gridBefore", 0) if props is not None else 0)
            row_path = position.get("word_table_path", []) + [{"row_number": row_number}]
            row_position = xml_position(
                {**position, "word_table_path": row_path}, row, in_control=wrapped_row
            )
            row_block = {
                "type": "table_row",
                "children": [],
                "source_location": row_position,
            }
            if header is not None and header.get(qn("w:val"), "1") not in {"false", "off", "0"}:
                row_block["is_header"] = True
            current = {}
            has_deleted_cells = False
            for cell, wrapped_cell in content_children(row):
                if cell.tag != CELL:
                    continue
                props = cell.find(CELL_PROPERTIES)
                span = max(1, child_int(props, "gridSpan", 1)) if props is not None else 1
                slot = (column, span)
                column += span
                if not row_deleted and props is not None and props.find(qn("w:cellDel")) is not None:
                    has_deleted_cells = True
                    continue
                merge = props.find(qn("w:vMerge")) if props is not None else None
                if (
                    merge is not None
                    and merge.get(qn("w:val"), "continue") == "continue"
                    and (anchor := previous.get(slot)) is not None
                ):
                    # A continuation in a deleted row carries the anchor without adding to its span.
                    current[slot] = anchor
                    if not row_deleted:
                        anchor["row_span"] = anchor.get("row_span", 1) + 1
                    continue
                if row_deleted:
                    continue
                cell_path = row_path[:-1] + [{**row_path[-1], "column_number": slot[0]}]
                cell_position = xml_position(
                    {**row_position, "word_table_path": cell_path}, cell, in_control=wrapped_cell
                )
                cell_block = {
                    "type": "cell",
                    "source_location": cell_position,
                    "children": self.read_blocks(
                        cell, _Cell(cell, parent), cell_position, relations, "table cell block"
                    ),
                }
                if span > 1:
                    cell_block["column_span"] = span
                row_block["children"].append(cell_block)
                if merge is not None:
                    current[slot] = cell_block
            previous = current
            # A row can be visible through merge continuations even with no emitted cells.
            if not row_deleted and (not has_deleted_cells or row_block["children"] or current):
                rows.append(row_block)
        return {"type": "table", "children": rows, "source_location": position}


def block_children(element, position: dict):
    cell_index = 0
    wrapped = "word_xml_path" in position or element.tag in VISIBLE_REVISIONS
    parent_path = None
    for index, child in enumerate(element, 1):
        if not isinstance(child.tag, str):
            continue
        if element.tag == CELL:
            if child.tag == CELL_PROPERTIES:
                continue
            cell_index += 1
            path = position["word_table_path"]
            source = {
                **position,
                "word_table_path": [*path[:-1], {**path[-1], "cell_block_index": cell_index}],
            }
        elif element.tag == TEXTBOX:
            path = position["word_textbox_path"]
            source = {**position, "word_textbox_path": [*path[:-1], {**path[-1], "block_index": index}]}
        elif element.tag == CONTROL_CONTENT or element.tag in VISIBLE_REVISIONS:
            source = position
        else:
            source = {**position, "block_index": index}
        if wrapped or child.tag == CONTENT_CONTROL:
            if parent_path is None:
                parent_path = xml_path(element)
            source = {**source, "word_xml_path": [*parent_path, index]}
        yield child, source, index


def content_children(element):
    """Read the direct children, including those inside a content control."""
    for child in element:
        if child.tag == CONTENT_CONTROL:
            content = child.find(CONTROL_CONTENT)
            if content is not None:
                for nested, _ in content_children(content):
                    yield nested, True
        elif isinstance(child.tag, str):
            yield child, False


def xml_position(position: dict, element, *, in_control: bool = False) -> dict:
    if not in_control and "word_xml_path" not in position:
        return position
    return {**position, "word_xml_path": xml_path(element)}


def xml_path(element) -> list[int]:
    indices = []
    for parent in element.iterancestors():
        indices.append(parent.index(element) + 1)
        element = parent
    return indices[::-1]


def visible_inline_children(element):
    for child, _ in content_children(element):
        if child.tag in HIDDEN_REVISIONS:
            continue
        if child.tag in VISIBLE_REVISIONS:
            yield from visible_inline_children(child)
            continue
        if child.tag == MARKUP_COMPATIBILITY + "AlternateContent":
            branches = [
                node
                for node in child
                if node.tag
                in {
                    MARKUP_COMPATIBILITY + "Choice",
                    MARKUP_COMPATIBILITY + "Fallback",
                }
            ]
            if branches:
                # Modern DrawingML and legacy VML often describe the same text box.
                branch = next(
                    (node for node in branches if node.find(f".//{TEXTBOX}") is not None), branches[0]
                )
                yield from visible_inline_children(branch)
        else:
            yield child


def inline_text(element):
    for child in visible_inline_children(element):
        if child.tag == RUN:
            # Use the same text elements and conversions as an ordinary Word run.
            yield from (str(part) for part in visible_inline_children(child) if part.tag in RUN_TEXT)
        elif child.tag in INLINE_WRAPPERS:
            yield from inline_text(child)


def inline_nodes(element, inside_object: bool = False):
    for child in visible_inline_children(element):
        yield child, inside_object
        if child.tag != TEXTBOX:
            yield from inline_nodes(child, inside_object or local_name(child.tag) in OBJECT_CONTAINERS)


def has_content(block: Block) -> bool:
    return (
        bool(block.get("text", "").strip())
        or block["type"] in {"image", "attachment"}
        or any(has_content(child) for child in block.get("children", []))
    )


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
            parser = WordParser(doc, package, archive, budget)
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
