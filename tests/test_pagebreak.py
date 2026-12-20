"""Issue #3: documented soft page-break convention."""

from __future__ import annotations

import zipfile
from pathlib import Path

from md2docx.convert import convert
from md2docx.markdown import PageBreak, Heading, parse_markdown
from tests.conftest import ROOT, save_placeholder


def _document_xml(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("word/document.xml").decode("utf-8")


def test_parse_html_pagebreak_comment() -> None:
    blocks = parse_markdown("# Instructor\n\n<!-- pagebreak -->\n\n# Student\n")
    types = [type(block) for block in blocks]
    assert types == [Heading, PageBreak, Heading]


def test_parse_html_newpage_comment() -> None:
    blocks = parse_markdown("# A\n\n<!-- newpage -->\n\n# B\n")
    assert any(isinstance(block, PageBreak) for block in blocks)


def test_parse_newpage_paragraph() -> None:
    blocks = parse_markdown("# A\n\n\\newpage\n\n# B\n")
    types = [type(block) for block in blocks]
    assert types == [Heading, PageBreak, Heading]


def test_html_pagebreak_in_docx(tmp_path: Path) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    md = tmp_path / "pack.md"
    md.write_text(
        "# Instructor\n\nHello pack.\n\n<!-- pagebreak -->\n\n# Student\n\nHandout.\n",
        encoding="utf-8",
    )
    output = tmp_path / "pack.docx"
    convert(template=template, input_md=md, output=output)
    xml = _document_xml(output)
    instructor = xml.find("Instructor")
    page_break = xml.find('w:type="page"')
    if page_break < 0:
        page_break = xml.find('type="page"')
    student = xml.find("Student")
    assert instructor != -1
    assert page_break != -1
    assert student != -1
    assert instructor < page_break < student


def test_backslash_newpage_in_docx(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "pack.md"
    md.write_text("# One\n\n\\newpage\n\n# Two\n", encoding="utf-8")
    output = tmp_path / "pack.docx"
    convert(template=template, input_md=md, output=output)
    xml = _document_xml(output)
    assert xml.find("One") < xml.find('w:type="page"') < xml.find("Two")


def test_other_html_is_ignored(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "html.md"
    md.write_text("# Title\n\n<div>should not appear</div>\n\nBody stays.\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    xml = _document_xml(output)
    assert "should not appear" not in xml
    assert "Body stays." in xml
    assert "Title" in xml
