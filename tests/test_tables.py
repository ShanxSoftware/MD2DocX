"""Issue #1: pipe tables must fit the template content width."""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Twips

from md2docx.convert import convert
from md2docx.images import content_width
from tests.conftest import ROOT, save_placeholder

_TOLERANCE_EMU = 12700

_WIDE_TABLE_MD = """# Wide table

| Alpha very long header one | Bravo very long header two | Charlie very long header three | Delta very long header four | Echo very long header five | Foxtrot very long header six |
| --- | --- | --- | --- | --- | --- |
| lorem ipsum dolor sit amet consectetur adipiscing elit sed do | lorem ipsum dolor sit amet consectetur adipiscing elit sed do | lorem ipsum dolor sit amet consectetur adipiscing elit sed do | lorem ipsum dolor sit amet consectetur adipiscing elit sed do | lorem ipsum dolor sit amet consectetur adipiscing elit sed do | lorem ipsum dolor sit amet consectetur adipiscing elit sed do |
"""


def _tbl_width_emu(table) -> int:
    tbl_w = table._tbl.tblPr.find(qn("w:tblW"))
    assert tbl_w is not None
    assert tbl_w.get(qn("w:type")) == "dxa"
    return int(Twips(int(tbl_w.get(qn("w:w")))))


def _grid_width_emu(table) -> int:
    total = 0
    for column in table.columns:
        assert column.width is not None
        total += int(column.width)
    return total


@pytest.mark.parametrize("template_name", ["psychoedu.dotx", "academic.dotx"])
def test_wide_table_fits_content_width(tmp_path: Path, template_name: str) -> None:
    template = ROOT / "templates" / template_name
    md = tmp_path / "wide.md"
    md.write_text(_WIDE_TABLE_MD, encoding="utf-8")
    output = tmp_path / "wide.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert doc.tables, "expected a converted table"
    table = doc.tables[0]
    limit = int(content_width(doc))
    preferred = _tbl_width_emu(table)
    grid = _grid_width_emu(table)
    assert preferred <= limit + _TOLERANCE_EMU
    assert grid <= limit + _TOLERANCE_EMU
    assert table.autofit is False
    assert len(doc.sections) == 1
    assert int(doc.sections[0].page_width) < int(doc.sections[0].page_height)


def test_wide_table_fits_placeholder_template(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "wide.md"
    md.write_text(_WIDE_TABLE_MD, encoding="utf-8")
    output = tmp_path / "wide.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    table = doc.tables[0]
    limit = int(content_width(doc))
    assert _tbl_width_emu(table) <= limit + _TOLERANCE_EMU
    assert len(doc.sections) == 1


def _many_column_markdown(n_cols: int, *, title: str | None, follow: str | None) -> str:
    headers = [f"V{index}" for index in range(1, n_cols + 1)]
    header = "| " + " | ".join(headers) + " |"
    rule = "| " + " | ".join("---" for _ in headers) + " |"
    row = "| " + " | ".join("0.12" for _ in headers) + " |"
    parts: list[str] = []
    if title:
        parts.append(f"# {title}")
    parts.append(f"{header}\n{rule}\n{row}")
    if follow:
        parts.append(follow)
    return "\n\n".join(parts) + "\n"


def _sectpr_after(element):
    node = element.getnext()
    while node is not None:
        if node.tag == qn("w:sectPr"):
            return node
        if node.tag == qn("w:p"):
            p_pr = node.find(qn("w:pPr"))
            if p_pr is not None:
                sect = p_pr.find(qn("w:sectPr"))
                if sect is not None:
                    return sect
        node = node.getnext()
    raise AssertionError("no section properties after element")


def _is_landscape(sectpr) -> bool:
    pg_sz = sectpr.find(qn("w:pgSz"))
    assert pg_sz is not None
    return int(pg_sz.get(qn("w:w"))) > int(pg_sz.get(qn("w:h")))


def _assert_wraps(table) -> None:
    for row in table.rows:
        for cell in row._tr.tc_lst:
            if cell.tcPr is None:
                continue
            assert cell.tcPr.find(qn("w:noWrap")) is None


def test_many_columns_use_landscape_then_restore_portrait(tmp_path: Path) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    md = tmp_path / "corr.md"
    md.write_text(
        _many_column_markdown(16, title="Correlation", follow="After the table."),
        encoding="utf-8",
    )
    output = tmp_path / "corr.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert len(doc.tables) == 1
    assert len(doc.sections) == 3
    table = doc.tables[0]
    table_sect = _sectpr_after(table._tbl)
    assert _is_landscape(table_sect)
    assert table_sect.find(qn("w:footerReference")) is not None
    table_section = Section(table_sect, doc.part)
    limit = int(content_width(doc, table_section))
    assert _tbl_width_emu(table) <= limit + _TOLERANCE_EMU
    assert _grid_width_emu(table) <= limit + _TOLERANCE_EMU
    _assert_wraps(table)
    assert table.autofit is False
    heading = next(p for p in doc.paragraphs if p.text.strip() == "Correlation")
    assert not _is_landscape(_sectpr_after(heading._p))
    after = next(p for p in doc.paragraphs if p.text.strip() == "After the table.")
    after_sect = _sectpr_after(after._p)
    assert not _is_landscape(after_sect)
    assert after_sect.find(qn("w:footerReference")) is not None


def test_twelve_columns_stay_portrait_thirteen_flip(tmp_path: Path) -> None:
    """Half an inch per column on the brand page: 12 fit, 13 do not.

    The test is `>` not `>=`. 12 × 720 twips is the content width of the
    brand templates, so that table stays portrait.
    """
    template = ROOT / "templates" / "psychoedu.dotx"
    for n_cols, expect_landscape in ((12, False), (13, True)):
        md = tmp_path / f"cols-{n_cols}.md"
        md.write_text(_many_column_markdown(n_cols, title="Counts", follow="Done."), encoding="utf-8")
        output = tmp_path / f"cols-{n_cols}.docx"
        convert(template=template, input_md=md, output=output)
        doc = Document(str(output))
        table_sect = _sectpr_after(doc.tables[0]._tbl)
        assert _is_landscape(table_sect) is expect_landscape
        limit = int(content_width(doc, Section(table_sect, doc.part)))
        assert _tbl_width_emu(doc.tables[0]) <= limit + _TOLERANCE_EMU


def test_two_wide_tables_share_one_landscape_section(tmp_path: Path) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    wide = _many_column_markdown(16, title=None, follow=None).rstrip("\n")
    md = tmp_path / "two.md"
    md.write_text("# Before\n\n" + wide + "\n\n" + wide + "\n\nAfter both.\n", encoding="utf-8")
    output = tmp_path / "two.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert len(doc.tables) == 2
    assert len(doc.sections) == 3
    for table in doc.tables:
        assert _is_landscape(_sectpr_after(table._tbl))
    after = next(p for p in doc.paragraphs if p.text.strip() == "After both.")
    assert not _is_landscape(_sectpr_after(after._p))


def test_narrow_table_after_wide_returns_to_portrait(tmp_path: Path) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    wide = _many_column_markdown(16, title=None, follow=None).rstrip("\n")
    narrow = "| Item | Note |\n| --- | --- |\n| a | b |\n"
    md = tmp_path / "mix.md"
    md.write_text("# Before\n\n" + wide + "\n\n" + narrow, encoding="utf-8")
    output = tmp_path / "mix.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert len(doc.tables) == 2
    assert len(doc.sections) == 3
    assert _is_landscape(_sectpr_after(doc.tables[0]._tbl))
    assert not _is_landscape(_sectpr_after(doc.tables[1]._tbl))


def test_already_landscape_template_is_not_flipped(tmp_path: Path) -> None:
    from docx.enum.section import WD_ORIENT

    template = save_placeholder(tmp_path / "land.dotx")
    document = Document(str(template))
    section = document.sections[0]
    width, height = int(section.page_width), int(section.page_height)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = height
    section.page_height = width
    document.save(str(template))
    md = tmp_path / "land.md"
    md.write_text(
        _many_column_markdown(16, title=None, follow=None) + "\n| Item | Note |\n| --- | --- |\n| a | b |\n",
        encoding="utf-8",
    )
    output = tmp_path / "land.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert len(doc.sections) == 1
    assert int(doc.sections[0].page_width) > int(doc.sections[0].page_height)


def test_many_columns_at_end_do_not_add_blank_portrait_page(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "corr.md"
    md.write_text(_many_column_markdown(16, title=None, follow=None), encoding="utf-8")
    output = tmp_path / "corr.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    assert len(doc.sections) == 1
    assert int(doc.sections[0].page_width) > int(doc.sections[0].page_height)
    children = list(doc.element.body.iterchildren())
    assert children[0].tag == qn("w:tbl")
    assert children[-1].tag == qn("w:sectPr")
    limit = int(content_width(doc, doc.sections[0]))
    assert _tbl_width_emu(doc.tables[0]) <= limit + _TOLERANCE_EMU
    _assert_wraps(doc.tables[0])
