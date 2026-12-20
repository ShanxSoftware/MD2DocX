"""Conversion tests."""

from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document

from md2docx import ConvertError
from md2docx.convert import convert
from md2docx.styles import build_placeholder_document
from tests.conftest import ROOT, add_body_token, save_placeholder


def _document_xml(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("word/document.xml").decode("utf-8")


def test_sample_md_writes_valid_docx(tmp_path: Path) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    output = tmp_path / "sample.docx"
    convert(
        template=template,
        input_md=ROOT / "examples" / "sample.md",
        output=output,
    )
    assert zipfile.is_zipfile(output)
    with zipfile.ZipFile(output) as archive:
        names = archive.namelist()
        assert "[Content_Types].xml" in names
        assert "word/document.xml" in names
        xml = archive.read("word/document.xml").decode("utf-8")
        assert "Sample session" in xml
        media = [name for name in names if name.startswith("word/media/")]
        assert media, "expected the sample PNG to be stored in the package"


def test_heading_four_fails(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "deep.md"
    md.write_text("# Ok\n\n#### Too deep\n", encoding="utf-8")
    try:
        convert(template=template, input_md=md, output=tmp_path / "out.docx")
        raise AssertionError("expected ConvertError")
    except ConvertError as exc:
        assert "heading level 4" in str(exc)
    assert not (tmp_path / "out.docx").exists()


def test_missing_required_style_fails(tmp_path: Path) -> None:
    document = build_placeholder_document("Test")
    style = document.styles["Heading 1"]
    style.element.getparent().remove(style.element)
    template = tmp_path / "nostyle.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("# Title\n", encoding="utf-8")
    try:
        convert(template=template, input_md=md, output=tmp_path / "out.docx")
        raise AssertionError("expected ConvertError")
    except ConvertError as exc:
        assert "Heading 1" in str(exc)


def test_body_token_keeps_cover_boilerplate(tmp_path: Path) -> None:
    document = build_placeholder_document("Psychoeducation")
    document.paragraphs[0].text = "Cover title stays"
    add_body_token(document)
    template = tmp_path / "cover.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("## Practice\n\nHello body.\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    xml = _document_xml(output)
    assert "Cover title stays" in xml
    assert "Practice" in xml
    assert "Hello body." in xml
    assert "{{BODY}}" not in xml


def test_styles_map_headings(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("# One\n\n## Two\n\n### Three\n\nBody text.\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    doc = Document(str(output))
    styles = [p.style.name for p in doc.paragraphs if p.text.strip()]
    assert "Heading 1" in styles
    assert "Heading 2" in styles
    assert "Heading 3" in styles
    assert any(p.text == "Body text." and p.style.name == "Normal" for p in doc.paragraphs)
