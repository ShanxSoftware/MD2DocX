"""Custom paragraph styles JSON (#8). Synthetic fixtures only."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt

from docx2md.convert import convert as docx_to_md
from md2docx import BUG_ISSUE_URL
from md2docx.cli import main
from md2docx.styles import build_placeholder_document, load_styles_file
from tests.conftest import ROOT, save_placeholder

STYLES = ROOT / "tests" / "fixtures" / "custom.styles.json"
MARKDOWN = ROOT / "tests" / "fixtures" / "custom-styles.md"
EXAMPLE = ROOT / "examples" / "sample.styles.json"


def _write(path: Path, payload) -> Path:
    path.write_text(json.dumps(payload), encoding="utf-8")
    return path


def _cli(template: Path, markdown: Path, output: Path, styles: Path | None) -> int:
    argv = [
        "--template",
        str(template),
        "--input",
        str(markdown),
        "--output",
        str(output),
    ]
    if styles is not None:
        argv.extend(["--styles", str(styles)])
    return main(argv)


def _note(tmp_path: Path) -> tuple[Path, Path, Path]:
    template = save_placeholder(tmp_path / "brand.dotx")
    markdown = tmp_path / "in.md"
    markdown.write_text("# Hello\n\nBody.\n", encoding="utf-8")
    return template, markdown, tmp_path / "nested" / "out.docx"


def _rgb(style) -> str:
    colour = style.font.color.rgb
    assert colour is not None
    return str(colour).upper()


def _assert_described(style, props: dict) -> None:
    assert style.font.name == props["font"]
    assert style.font.size.pt == pytest.approx(props["size_pt"])
    assert style.font.bold is props["bold"]
    assert style.font.italic is props["italic"]
    assert style.font.cs_bold is props["bold"]
    assert style.font.cs_italic is props["italic"]
    assert _rgb(style) == props["colour"].lstrip("#").upper()
    assert style.paragraph_format.space_before.pt == pytest.approx(props["space_before_pt"])
    assert style.paragraph_format.space_after.pt == pytest.approx(props["space_after_pt"])
    assert style.paragraph_format.line_spacing == pytest.approx(props["line_spacing"], abs=0.01)
    half_points = str(int(round(props["size_pt"] * 2)))
    size_cs = style.element.find(qn("w:rPr")).find(qn("w:szCs"))
    assert size_cs is not None
    assert size_cs.get(qn("w:val")) == half_points
    fonts = style.element.find(qn("w:rPr")).find(qn("w:rFonts"))
    assert fonts.get(qn("w:ascii")) == props["font"]
    assert fonts.get(qn("w:hAnsi")) == props["font"]
    assert fonts.get(qn("w:cs")) == props["font"]
    assert fonts.get(qn("w:eastAsia")) == props["font"]
    assert fonts.get(qn("w:asciiTheme")) is None


def test_help_mentions_styles(capsys) -> None:
    assert main(["--help"]) == 0
    assert "--styles" in capsys.readouterr().out


def test_example_styles_file_matches_schema() -> None:
    parsed = load_styles_file(EXAMPLE)
    assert parsed["Heading 1"].colour == "1F4E79"
    assert parsed["Heading 1"].font == "Calibri"
    assert parsed["Heading 1"].line_spacing == pytest.approx(1.15)
    assert parsed["Normal"].space_before_pt == 0


def test_styles_json_applied_before_insert(tmp_path: Path, capsys) -> None:
    document = build_placeholder_document("Psychoeducation")
    heading = document.styles["Heading 1"]
    heading.paragraph_format.keep_with_next = True
    fonts = heading.element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:asciiTheme"), "majorHAnsi")
    fonts.set(qn("w:hAnsiTheme"), "majorHAnsi")
    for name in ("Quote", "Caption"):
        style = document.styles[name]
        style.element.getparent().remove(style.element)
    template = tmp_path / "brand.dotx"
    document.save(str(template))
    before = template.read_bytes()
    output = tmp_path / "out.docx"
    code = _cli(template, MARKDOWN, output, STYLES)
    assert code == 0
    err = capsys.readouterr().err
    assert "no Quote style" not in err
    assert "no Caption style" not in err
    assert BUG_ISSUE_URL not in err
    assert template.read_bytes() == before
    assert output.is_file()

    described = json.loads(STYLES.read_text(encoding="utf-8"))["styles"]
    doc = Document(str(output))
    for name, props in described.items():
        _assert_described(doc.styles[name], props)
    assert doc.styles["Heading 1"].paragraph_format.keep_with_next is True

    by_text = {paragraph.text: paragraph for paragraph in doc.paragraphs}
    assert by_text["Session note"].style.name == "Heading 1"
    assert by_text["A normal paragraph for the body."].style.name == "Normal"
    assert by_text["Practice"].style.name == "Heading 2"
    assert by_text["Detail"].style.name == "Heading 3"
    assert by_text["A quoted line."].style.name == "Quote"
    assert by_text["Chart alt"].style.name == "Caption"
    code_paragraph = by_text['print("ok")']
    assert code_paragraph.style.name == "Code"
    assert code_paragraph.runs[0].font.name != "Courier New"


def test_created_heading_gets_outline_level(tmp_path: Path) -> None:
    document = build_placeholder_document("Psychoeducation")
    heading = document.styles["Heading 1"]
    heading.element.getparent().remove(heading.element)
    template = tmp_path / "brand.dotx"
    document.save(str(template))
    markdown = tmp_path / "in.md"
    markdown.write_text("# Session note\n\nBody.\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    assert _cli(template, markdown, output, STYLES) == 0
    style = Document(str(output)).styles["Heading 1"]
    outline = style.element.find(qn("w:pPr")).find(qn("w:outlineLvl"))
    assert outline is not None
    assert outline.get(qn("w:val")) == "0"
    assert style.font.name == "Georgia"


def test_omitted_properties_keep_template_values(tmp_path: Path) -> None:
    document = build_placeholder_document("Psychoeducation")
    heading = document.styles["Heading 1"]
    heading.font.size = Pt(22)
    heading.paragraph_format.keep_with_next = True
    heading.element.get_or_add_pPr().get_or_add_outlineLvl().val = 5
    template = tmp_path / "brand.dotx"
    document.save(str(template))
    before = template.read_bytes()
    styles = _write(
        tmp_path / "only-colour.styles.json",
        {"styles": {"Heading 1": {"colour": "#112233"}}},
    )
    markdown = tmp_path / "in.md"
    markdown.write_text("# Hello\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    assert _cli(template, markdown, output, styles) == 0
    assert template.read_bytes() == before
    style = Document(str(output)).styles["Heading 1"]
    assert _rgb(style) == "112233"
    assert style.font.size.pt == pytest.approx(22)
    assert style.paragraph_format.keep_with_next is True
    assert style.element.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")) == "5"


def test_omitted_styles_flag_leaves_template_colour(tmp_path: Path) -> None:
    template, markdown, output = _note(tmp_path)
    assert _cli(template, markdown, output, None) == 0
    assert _rgb(Document(str(output)).styles["Heading 1"]) == "1F1F1F"


def test_empty_styles_object_changes_nothing(tmp_path: Path) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(tmp_path / "empty.styles.json", {"styles": {}})
    assert _cli(template, markdown, output, styles) == 0
    assert _rgb(Document(str(output)).styles["Heading 1"]) == "1F1F1F"


def test_font_name_and_color_aliases(tmp_path: Path) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "alias.styles.json",
        {"styles": {"Normal": {"font_name": "Garamond", "color": "ABCDEF"}}},
    )
    assert _cli(template, markdown, output, styles) == 0
    style = Document(str(output)).styles["Normal"]
    assert style.font.name == "Garamond"
    assert _rgb(style) == "ABCDEF"


def test_styles_json_utf8_bom(tmp_path: Path) -> None:
    template, markdown, output = _note(tmp_path)
    styles = tmp_path / "bom.styles.json"
    styles.write_bytes(b'\xef\xbb\xbf{"styles": {"Normal": {"font": "Garamond"}}}')
    assert _cli(template, markdown, output, styles) == 0
    assert Document(str(output)).styles["Normal"].font.name == "Garamond"


def test_missing_styles_file_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    code = _cli(template, markdown, output, tmp_path / "missing.styles.json")
    assert code == 2
    err = capsys.readouterr().err
    assert "Styles file not found" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()
    assert not output.parent.exists()


def test_styles_directory_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = tmp_path / "pack.styles.json"
    styles.mkdir()
    assert _cli(template, markdown, output, styles) == 2
    assert "--styles must be a file" in capsys.readouterr().err
    assert not output.exists()


def test_styles_suffix_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = tmp_path / "pack.txt"
    styles.write_text('{"styles": {}}', encoding="utf-8")
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert "pack.styles.json" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()


def test_invalid_styles_json_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    output.parent.mkdir(parents=True)
    output.write_bytes(b"sentinel")
    styles = tmp_path / "bad.styles.json"
    styles.write_text("{", encoding="utf-8")
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert "Invalid JSON" in err
    assert BUG_ISSUE_URL not in err
    assert output.read_bytes() == b"sentinel"


def test_unknown_property_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "bad.styles.json",
        {"styles": {"Normal": {"fontSize": 12}}},
    )
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert "fontSize" in err
    assert "Normal" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()
    assert not output.parent.exists()


def test_unknown_style_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "bad.styles.json",
        {"styles": {"Title": {"font": "Calibri"}}},
    )
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert "Title" in err
    assert "Heading 1" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()


def test_unknown_top_level_property_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(tmp_path / "bad.styles.json", {"styles": {}, "extra": 1})
    assert _cli(template, markdown, output, styles) == 2
    assert "extra" in capsys.readouterr().err
    assert not output.exists()


def test_both_font_keys_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "bad.styles.json",
        {"styles": {"Normal": {"font": "Calibri", "font_name": "Calibri"}}},
    )
    assert _cli(template, markdown, output, styles) == 2
    assert "font_name" in capsys.readouterr().err
    assert not output.exists()


def test_both_colour_keys_exit_2(tmp_path: Path, capsys) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "bad.styles.json",
        {"styles": {"Normal": {"colour": "#112233", "color": "#112233"}}},
    )
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert "colour" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()


@pytest.mark.parametrize(
    ("prop", "value", "snippet"),
    [
        ("size_pt", 0, "size_pt"),
        ("size_pt", True, "size_pt"),
        ("space_before_pt", -1, "space_before_pt"),
        ("line_spacing", 0, "line_spacing"),
        ("bold", "yes", "true or false"),
        ("colour", "blue", "hex colour"),
        ("colour", "#FFF", "hex colour"),
        ("font", "", "font name"),
        ("font", "   ", "font name"),
    ],
)
def test_bad_property_value_exit_2(tmp_path: Path, capsys, prop: str, value, snippet: str) -> None:
    template, markdown, output = _note(tmp_path)
    styles = _write(
        tmp_path / "bad.styles.json",
        {"styles": {"Normal": {prop: value}}},
    )
    assert _cli(template, markdown, output, styles) == 2
    err = capsys.readouterr().err
    assert snippet in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()


def test_required_style_missing_after_apply_exit_1(tmp_path: Path, capsys) -> None:
    document = build_placeholder_document("Psychoeducation")
    heading = document.styles["Heading 1"]
    heading.element.getparent().remove(heading.element)
    template = tmp_path / "brand.dotx"
    document.save(str(template))
    before = template.read_bytes()
    styles = _write(
        tmp_path / "body-only.styles.json",
        {"styles": {"Normal": {"font": "Calibri"}}},
    )
    markdown = tmp_path / "in.md"
    markdown.write_text("# Hello\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    assert _cli(template, markdown, output, styles) == 1
    err = capsys.readouterr().err
    assert "missing after applying --styles" in err
    assert "Heading 1" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()
    assert template.read_bytes() == before


def test_character_style_clash_exit_1(tmp_path: Path, capsys) -> None:
    document = build_placeholder_document("Psychoeducation")
    quote = document.styles["Quote"]
    quote.element.getparent().remove(quote.element)
    document.styles.add_style("Quote", WD_STYLE_TYPE.CHARACTER)
    template = tmp_path / "brand.dotx"
    document.save(str(template))
    styles = _write(
        tmp_path / "quote.styles.json",
        {"styles": {"Quote": {"italic": True}}},
    )
    markdown = tmp_path / "in.md"
    markdown.write_text("> Hello\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    assert _cli(template, markdown, output, styles) == 1
    err = capsys.readouterr().err
    assert "not a paragraph style" in err
    assert BUG_ISSUE_URL not in err
    assert not output.exists()


def test_styles_resupplied_after_docx2md(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    before = template.read_bytes()
    markdown = tmp_path / "note.md"
    markdown.write_text(
        "# Session note\n\nA normal paragraph.\n\n## Practice\n\n> A quoted line.\n",
        encoding="utf-8",
    )
    output = tmp_path / "note.docx"
    assert _cli(template, markdown, output, STYLES) == 0
    assert template.read_bytes() == before
    assert Document(str(output)).styles["Heading 1"].font.name == "Georgia"

    round_dir = tmp_path / "round"
    round_md = round_dir / "note.md"
    docx_to_md(
        input_docx=output,
        output_md=round_md,
        comments_path=round_dir / "note.comments.json",
    )
    assert list(round_dir.glob("*.styles.json")) == []
    text = round_md.read_text(encoding="utf-8")
    assert "Georgia" not in text
    assert "1F4E79" not in text

    fresh = save_placeholder(tmp_path / "fresh.dotx")
    again = tmp_path / "again.docx"
    assert _cli(fresh, round_md, again, STYLES) == 0
    assert Document(str(again)).styles["Heading 1"].font.name == "Georgia"
    assert _rgb(Document(str(again)).styles["Heading 1"]) == "1F4E79"

    plain = save_placeholder(tmp_path / "plain.dotx")
    bare = tmp_path / "bare.docx"
    assert _cli(plain, round_md, bare, None) == 0
    bare_heading = Document(str(bare)).styles["Heading 1"]
    assert bare_heading.font.name != "Georgia"
    assert _rgb(bare_heading) == "1F1F1F"
