# Copyright (c) Opendatalab. All rights reserved.
from io import BytesIO

from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.xmlchemy import BaseOxmlElement

from mineru.backend.office.docx_analyze import office_docx_analyze
from mineru.backend.office.model_output_to_middle_json import result_to_middle_json
from mineru.backend.office.office_middle_json_mkcontent import union_make
from mineru.utils.enum_class import BlockType, MakeMode


def _append_value(
    parent: BaseOxmlElement, tag: str, value: object
) -> BaseOxmlElement:
    element = OxmlElement(tag)
    element.set(qn("w:val"), str(value))
    parent.append(element)
    return element


def _add_numbering_definition(
    document: DocxDocument,
    num_id: int,
) -> None:
    numbering = document.part.numbering_part.element

    abstract_num = OxmlElement("w:abstractNum")
    abstract_num.set(qn("w:abstractNumId"), str(num_id))
    _append_value(abstract_num, "w:multiLevelType", "multilevel")
    level = OxmlElement("w:lvl")
    level.set(qn("w:ilvl"), "0")
    _append_value(level, "w:start", 1)
    _append_value(level, "w:numFmt", "decimal")
    _append_value(level, "w:lvlText", "%1.")
    abstract_num.append(level)
    numbering.append(abstract_num)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    _append_value(num, "w:abstractNumId", num_id)
    numbering.append(num)


def _add_numbered_heading(
    document: DocxDocument,
    text: str,
    *,
    num_id: int,
) -> None:
    paragraph = document.add_paragraph(text)
    properties = paragraph._p.get_or_add_pPr()

    num_properties = OxmlElement("w:numPr")
    _append_value(num_properties, "w:ilvl", 0)
    _append_value(num_properties, "w:numId", num_id)
    properties.append(num_properties)
    _append_value(properties, "w:outlineLvl", 1)


def _analyze_document(document: DocxDocument) -> tuple[dict, list]:
    stream = BytesIO()
    document.save(stream)
    return office_docx_analyze(stream.getvalue())


def _model_titles(model_output: list[list[dict]]) -> list[dict]:
    return [
        block
        for page in model_output
        for block in page
        if block.get("type") == BlockType.TITLE
    ]


def _middle_titles(middle_json: dict) -> list[dict]:
    return [
        block
        for page in middle_json["pdf_info"]
        for block in page["para_blocks"]
        if block.get("type") == BlockType.TITLE
    ]


def test_heading_number_uses_word_numbering_level_instead_of_outline_level() -> None:
    document = Document()
    num_id = 42
    _add_numbering_definition(document, num_id)
    _add_numbered_heading(
        document,
        "招标条件",
        num_id=num_id,
    )
    _add_numbered_heading(
        document,
        "项目概况与招标范围",
        num_id=num_id,
    )

    middle_json, model_output = _analyze_document(document)

    model_titles = _model_titles(model_output)
    assert [block["level"] for block in model_titles] == [2, 2]
    assert [block["section_number"] for block in model_titles] == ["1.", "2."]
    assert [block["section_number"] for block in _middle_titles(middle_json)] == [
        "1.",
        "2.",
    ]

    markdown = union_make(middle_json["pdf_info"], MakeMode.MM_MD, "")
    assert "## 1. 招标条件" in markdown
    assert "## 2. 项目概况与招标范围" in markdown
    assert "1.1 招标条件" not in markdown


def test_legacy_office_title_without_explicit_number_keeps_fallback() -> None:
    middle_json = result_to_middle_json(
        [[
            {
                "type": BlockType.TITLE,
                "level": 2,
                "is_numbered_style": True,
                "content": "Legacy heading",
            }
        ]],
        None,
    )

    titles = _middle_titles(middle_json)
    assert len(titles) == 1
    assert titles[0]["section_number"] == "1.1"
