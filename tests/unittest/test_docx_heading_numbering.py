# Copyright (c) Opendatalab. All rights reserved.
from io import BytesIO
from pathlib import Path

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
    levels: list[tuple[str, str]],
) -> None:
    numbering = document.part.numbering_part.element

    abstract_num = OxmlElement("w:abstractNum")
    abstract_num.set(qn("w:abstractNumId"), str(num_id))
    _append_value(abstract_num, "w:multiLevelType", "multilevel")
    for ilvl, (level_text, number_format) in enumerate(levels):
        level = OxmlElement("w:lvl")
        level.set(qn("w:ilvl"), str(ilvl))
        _append_value(level, "w:start", 1)
        _append_value(level, "w:numFmt", number_format)
        _append_value(level, "w:lvlText", level_text)
        abstract_num.append(level)
    numbering.append(abstract_num)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    _append_value(num, "w:abstractNumId", num_id)
    numbering.append(num)


def _add_numbered_paragraph(
    document: DocxDocument,
    text: str,
    *,
    num_id: int,
    numbering_level: int,
    outline_level: int | None = None,
) -> None:
    paragraph = document.add_paragraph(text)
    properties = paragraph._p.get_or_add_pPr()

    num_properties = OxmlElement("w:numPr")
    _append_value(num_properties, "w:ilvl", numbering_level)
    _append_value(num_properties, "w:numId", num_id)
    properties.append(num_properties)
    if outline_level is not None:
        _append_value(properties, "w:outlineLvl", outline_level)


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
    _add_numbering_definition(
        document,
        num_id,
        [("%1.", "decimal"), ("%1.%2", "decimal")],
    )
    _add_numbered_paragraph(
        document,
        "招标条件",
        num_id=num_id,
        numbering_level=0,
        outline_level=1,
    )
    _add_numbered_paragraph(
        document,
        "项目概况与招标范围",
        num_id=num_id,
        numbering_level=0,
        outline_level=1,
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


def test_heading_number_preserves_word_level_text_and_number_format() -> None:
    document = Document()
    num_id = 43
    _add_numbering_definition(
        document,
        num_id,
        [("%1.", "decimal"), ("%1.%2)", "lowerLetter")],
    )
    headings = [
        ("Parent one", 0, 0),
        ("Child one", 1, 1),
        ("Child two", 1, 1),
        ("Parent two", 0, 0),
        ("Child reset", 1, 1),
    ]
    for text, numbering_level, outline_level in headings:
        _add_numbered_paragraph(
            document,
            text,
            num_id=num_id,
            numbering_level=numbering_level,
            outline_level=outline_level,
        )

    middle_json, model_output = _analyze_document(document)

    expected_numbers = ["1.", "1.a)", "1.b)", "2.", "2.a)"]
    assert [block["section_number"] for block in _model_titles(model_output)] == expected_numbers
    assert [block["section_number"] for block in _middle_titles(middle_json)] == expected_numbers


def test_ordinary_ordered_list_behavior_is_unchanged() -> None:
    document = Document()
    num_id = 44
    _add_numbering_definition(document, num_id, [("%1.", "decimal")])
    for text in ("First item", "Second item"):
        _add_numbered_paragraph(
            document,
            text,
            num_id=num_id,
            numbering_level=0,
        )

    middle_json, model_output = _analyze_document(document)

    model_lists = [
        block
        for page in model_output
        for block in page
        if block.get("type") == BlockType.LIST
    ]
    assert len(model_lists) == 1
    assert model_lists[0]["attribute"] == "ordered"
    assert model_lists[0]["start"] == 1
    assert [item["content"] for item in model_lists[0]["content"]] == [
        "First item",
        "Second item",
    ]

    markdown = union_make(middle_json["pdf_info"], MakeMode.MM_MD, "")
    assert "1. First item" in markdown
    assert "2. Second item" in markdown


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


def test_tracked_office_demo_document_still_parses_mixed_content() -> None:
    repo_root = Path(__file__).resolve().parents[2]
    demo_path = repo_root / "demo" / "office_docs" / "docx_01.docx"

    middle_json, model_output = office_docx_analyze(demo_path.read_bytes())

    model_types = {
        block.get("type")
        for page in model_output
        for block in page
    }
    assert {
        BlockType.TITLE,
        BlockType.TEXT,
        BlockType.LIST,
        BlockType.TABLE,
        BlockType.IMAGE,
        BlockType.EQUATION,
        BlockType.INDEX,
    }.issubset(model_types)
    assert any(
        block.get("is_numbered_style") and block.get("section_number")
        for block in _middle_titles(middle_json)
    )
