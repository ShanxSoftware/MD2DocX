"""Ordered lists keep their start number in both directions."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from docx2md.markdown import render_markdown
from md2docx.convert import _apply_numbering, _numbering_max_ids, convert
from md2docx.markdown import ListBlock, parse_markdown
from tests.conftest import ROOT, save_placeholder

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _add_decimal_num(
    document: Document,
    *,
    level_starts: dict[int, int] | None = None,
    start_override: tuple[int, int] | None = None,
) -> int:
    numbering = document.part.numbering_part._element
    max_abs, max_num = _numbering_max_ids(numbering)
    abs_id = max_abs + 1
    num_id = max_num + 1
    starts = level_starts or {0: 1}
    levels = []
    for ilvl in range(3):
        start = starts.get(ilvl, 1)
        levels.append(
            f'<w:lvl w:ilvl="{ilvl}">'
            f'<w:start w:val="{start}"/>'
            '<w:numFmt w:val="decimal"/>'
            f'<w:lvlText w:val="%{ilvl + 1}."/>'
            '<w:lvlJc w:val="left"/>'
            "</w:lvl>"
        )
    abstract = parse_xml(
        f'<w:abstractNum xmlns:w="{_W_NS}" w:abstractNumId="{abs_id}">'
        '<w:multiLevelType w:val="multilevel"/>'
        + "".join(levels)
        + "</w:abstractNum>"
    )
    override = ""
    if start_override is not None:
        ilvl, value = start_override
        override = (
            f'<w:lvlOverride w:ilvl="{ilvl}">'
            f'<w:startOverride w:val="{value}"/>'
            "</w:lvlOverride>"
        )
    num = parse_xml(
        f'<w:num xmlns:w="{_W_NS}" w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abs_id}"/>'
        f"{override}"
        "</w:num>"
    )
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)
    else:
        numbering.append(abstract)
    numbering.append(num)
    return num_id


def _add_item(document: Document, text: str, num_id: int, ilvl: int = 0) -> None:
    paragraph = document.add_paragraph(text)
    _apply_numbering(paragraph, num_id=num_id, ilvl=ilvl)


def _ordered_blocks(source: str) -> list[ListBlock]:
    return [block for block in parse_markdown(source) if isinstance(block, ListBlock) and block.ordered]


def test_parser_splits_restarted_lists_and_keeps_lazy_ones() -> None:
    split = _ordered_blocks("1. a\n2. b\n3. c\n4. d\n\n1. e\n2. f\n3. g\n4. h\n")
    assert [(block.start, len(block.items)) for block in split] == [(1, 4), (1, 4)]
    jumped = _ordered_blocks("1. a\n2. b\n\n5. c\n6. d\n")
    assert [(block.start, len(block.items)) for block in jumped] == [(1, 2), (5, 2)]
    lazy = _ordered_blocks("1. a\n1. b\n1. c\n")
    assert [(block.start, len(block.items)) for block in lazy] == [(1, 3)]
    started = _ordered_blocks("5. five\n6. six\n7. seven\n")
    assert [(block.start, len(block.items)) for block in started] == [(5, 3)]


def test_separate_word_lists_do_not_continue() -> None:
    document = Document()
    first = _add_decimal_num(document)
    second = _add_decimal_num(document)
    for label in ("a1", "a2", "a3", "a4"):
        _add_item(document, label, first)
    for label in ("b1", "b2", "b3", "b4"):
        _add_item(document, label, second)
    text, _media = render_markdown(document)
    assert "1. a1\n2. a2\n3. a3\n4. a4\n\n1. b1\n2. b2\n3. b3\n4. b4\n" in text
    assert "5. b1" not in text


def test_start_override_is_the_markdown_ordinal() -> None:
    document = Document()
    num_id = _add_decimal_num(document, start_override=(0, 5))
    for label in ("s1", "s2", "s3"):
        _add_item(document, label, num_id)
    text, _media = render_markdown(document)
    assert "5. s1\n6. s2\n7. s3\n" in text


def test_nested_lists_restart_and_parent_continues() -> None:
    document = Document()
    parent = _add_decimal_num(document)
    _add_item(document, "P1", parent, 0)
    _add_item(document, "a", parent, 1)
    _add_item(document, "b", parent, 1)
    _add_item(document, "P2", parent, 0)
    _add_item(document, "c", parent, 1)
    _add_item(document, "d", parent, 1)
    _add_item(document, "P3", parent, 0)
    _add_item(document, "e", parent, 1)
    following = _add_decimal_num(document)
    _add_item(document, "F1", following)
    _add_item(document, "F2", following)
    text, _media = render_markdown(document)
    assert (
        "1. P1\n"
        "   1. a\n"
        "   2. b\n"
        "2. P2\n"
        "   1. c\n"
        "   2. d\n"
        "3. P3\n"
        "   1. e\n"
        "\n"
        "1. F1\n"
        "2. F2\n"
    ) in text
    assert "4. P2" not in text
    assert "11. " not in text


def test_interrupted_list_keeps_the_word_counter() -> None:
    document = Document()
    num_id = _add_decimal_num(document)
    _add_item(document, "a", num_id)
    _add_item(document, "b", num_id)
    document.add_paragraph("gap")
    _add_item(document, "c", num_id)
    _add_item(document, "d", num_id)
    text, _media = render_markdown(document)
    assert "1. a\n2. b\n\ngap\n\n3. c\n4. d\n" in text


def test_markdown_list_starts_round_trip(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    source = """- bullet one
- bullet two

1. one
2. two
3. three
4. four

1. again
2. still

5. starts at five
6. then six

1. parent
   1. child
   2. child two
2. parent continues
"""
    md = tmp_path / "lists.md"
    md.write_text(source, encoding="utf-8")
    output = tmp_path / "lists.docx"
    convert(template=template, input_md=md, output=output)
    text, _media = render_markdown(Document(str(output)))
    assert "- bullet one\n- bullet two\n" in text
    assert "1. one\n2. two\n3. three\n4. four\n" in text
    assert "1. again\n2. still\n" in text
    assert "5. starts at five\n6. then six\n" in text
    assert "5. again" not in text
    assert (
        "1. parent\n"
        "   1. child\n"
        "   2. child two\n"
        "2. parent continues\n"
    ) in text


def test_round_trip_uses_brand_template(tmp_path: Path) -> None:
    md = tmp_path / "lists.md"
    md.write_text("1. alpha\n2. beta\n\n1. gamma\n", encoding="utf-8")
    output = tmp_path / "lists.docx"
    convert(template=ROOT / "templates" / "academic.dotx", input_md=md, output=output)
    text, _media = render_markdown(Document(str(output)))
    assert "1. alpha\n2. beta\n\n1. gamma\n" in text
    assert "3. gamma" not in text
