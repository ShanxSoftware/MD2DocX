"""Markdown and Word round-trips.

The two fixtures are different documents. Equality is the text of the Markdown
file, and for Word the visible body: runs, links, list ordinals, pictures,
rules, code, and page orientation. Zip bytes and numbering ids are not stable.
"""

from __future__ import annotations

from hashlib import sha256
from pathlib import Path

import pytest
from docx import Document
from docx.drawing import Drawing
from docx.oxml.ns import qn
from docx.table import Table as DocxTable
from docx.text.hyperlink import Hyperlink

from docx2md.convert import convert as docx_to_md
from docx2md.markdown import (
    _CODE_FONTS,
    _MarkdownWriter,
    _code_info,
    _drawing_alt,
    _drawing_name,
    _is_horizontal_rule,
    _is_page_break_only,
    _safe_image_relpath,
    _style_name,
    render_markdown,
)
from md2docx import ConvertError
from md2docx.convert import _apply_numbering, convert
from md2docx.markdown import parse_markdown
from tests.build_edge_docx import _single_level_bullet_num, build_edge_docx
from tests.conftest import ROOT, save_placeholder

_FIXTURES = ROOT / "tests" / "fixtures"
_EDGE_MD = _FIXTURES / "edge-cases.md"
_EDGE_DOCX = _FIXTURES / "edge-cases.docx"
_PNG = _FIXTURES / "media" / "edge.png"


def _nl(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _markdown_from_docx(docx_path: Path) -> str:
    text, _media = render_markdown(Document(str(docx_path)))
    return _nl(text)


def _convert_md(template: Path, md_path: Path, output: Path) -> Path:
    return convert(template=template, input_md=md_path, output=output)


def test_edge_markdown_file_round_trips(tmp_path: Path) -> None:
    source = _nl(_EDGE_MD.read_text(encoding="utf-8"))
    assert "  - Nested bullet\n" in source
    assert "**bold cell**" in source
    assert "Pipe \\| cell" in source
    assert "\n---\n" in source
    assert "<!-- pagebreak -->" in source
    assert "![Edge diagram](media/edge.png)" in source
    assert "5. Starts at five\n" in source
    assert "```python\n" in source
    assert "[a link](https://example.com/edge)" in source
    assert "A line with a hard break  \ncontinues here." in source
    assert "| C16 |" in source
    assert "First aim" not in source
    for name in ("brand.dotx", "psychoedu.dotx"):
        template = (
            save_placeholder(tmp_path / name)
            if name == "brand.dotx"
            else ROOT / "templates" / name
        )
        output = tmp_path / f"{Path(name).stem}.docx"
        _convert_md(template, _EDGE_MD, output)
        assert _markdown_from_docx(output) == source
        document = Document(str(output))
        widths = [int(section.page_width) for section in document.sections]
        heights = [int(section.page_height) for section in document.sections]
        assert widths[0] < heights[0]
        assert any(width > height for width, height in zip(widths, heights))
        assert widths[-1] < heights[-1]


def test_edge_docx_file_round_trips(tmp_path: Path) -> None:
    fresh = tmp_path / "rebuilt.docx"
    build_edge_docx(fresh)
    assert _outline(Document(str(fresh))) == _outline(Document(str(_EDGE_DOCX)))
    source = _markdown_from_docx(_EDGE_DOCX)
    assert "7. First aim\n8. Second aim\n9. Third aim\n" in source
    assert "10. Fourth aim\n11. Fifth aim\n" in source
    assert "- Pack\n  - Cards\n- Close the pack\n" in source
    assert "1. One\n   1. Child\n2. Two\n" in source
    assert "**Keep**" in source
    assert "A\\|B" in source
    assert "\\---" in source
    assert "1\\. Not a list" in source
    assert "\\# Not a heading" in source
    assert "\\> Not a quote" in source
    assert "`token`" in source
    assert "```python\n" in source
    assert "```text\none line\n```" in source
    assert "<!-- pagebreak -->" in source
    assert "Kept  \ntogether." in source
    assert "![Review diagram](media/diagram.png)" in source
    assert "\nReview diagram\n" not in f"\n{source}"
    assert "Edge headings" not in source
    assert "| V16 |" in source
    template = save_placeholder(tmp_path / "brand.dotx")
    exported = tmp_path / "review.md"
    docx_to_md(
        input_docx=_EDGE_DOCX,
        output_md=exported,
        comments_path=tmp_path / "review.comments.json",
    )
    picture = tmp_path / "media" / "diagram.png"
    assert picture.is_file()
    assert picture.read_bytes() == _PNG.read_bytes()
    returned = tmp_path / "review.docx"
    _convert_md(template, exported, returned)
    assert _outline(Document(str(_EDGE_DOCX))) == _outline(Document(str(returned)))
    assert _markdown_from_docx(returned) == source


def test_stock_single_level_nested_bullet_is_not_numbered() -> None:
    document = Document()
    num_id = _single_level_bullet_num(document)
    _apply(document, "Pack", num_id, 0)
    _apply(document, "Cards", num_id, 1)
    text, _media = render_markdown(document)
    assert "- Pack\n  - Cards\n" in text
    assert "1. Cards" not in text


def test_list_styles_keep_their_level() -> None:
    document = Document()
    document.add_paragraph("Outer", style="List Bullet")
    document.add_paragraph("Inner", style="List Bullet 2")
    document.add_paragraph("Numbered", style="List Number")
    document.add_paragraph("Numbered child", style="List Number 2")
    text, _media = render_markdown(document)
    assert "- Outer\n  - Inner\n" in text
    assert "1. Numbered\n   1. Numbered child\n" in text


def test_nine_bullet_levels_round_trip_and_the_tenth_fails(tmp_path: Path) -> None:
    lines = ["  " * level + "- item" for level in range(9)]
    source = "\n".join(lines) + "\n"
    md = tmp_path / "deep.md"
    md.write_text(source, encoding="utf-8")
    output = tmp_path / "deep.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    assert _markdown_from_docx(output) == source
    too_deep = "\n".join("  " * level + "- item" for level in range(10)) + "\n"
    md.write_text(too_deep, encoding="utf-8")
    with pytest.raises(ConvertError, match="nine levels"):
        convert(template=save_placeholder(tmp_path / "brand2.dotx"), input_md=md, output=output)


def test_accepted_spellings_become_one_markdown_form(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    cases = {
        "# A\n\n<!-- newpage -->\n\n# B\n": "# A\n\n<!-- pagebreak -->\n\n# B\n",
        "# A\n\n\\newpage\n\n# B\n": "# A\n\n<!-- pagebreak -->\n\n# B\n",
        "* one\n  * two\n": "- one\n  - two\n",
        "1. a\n1. b\n1. c\n": "1. a\n2. b\n3. c\n",
        "> one\n>\n> two\n": "> one\n\n> two\n",
        "See the notes (yes). 100% sure.\n": "See the notes (yes). 100% sure.\n",
        "[guide](https://example.com/guide(2026))\n": "[guide](https://example.com/guide(2026))\n",
        "`token`\n\n```text\none line\n```\n": "`token`\n\n```text\none line\n```\n",
    }
    for index, (source, expected) in enumerate(cases.items()):
        md = tmp_path / f"case-{index}.md"
        md.write_text(source, encoding="utf-8")
        output = tmp_path / f"case-{index}.docx"
        convert(template=template, input_md=md, output=output)
        assert _markdown_from_docx(output) == expected


def test_word_text_that_looks_like_markdown_stays_text(tmp_path: Path) -> None:
    document = Document()
    document.add_paragraph("a * b")
    document.add_paragraph("---")
    document.add_paragraph("1. Not a list")
    source = tmp_path / "looks.docx"
    document.save(str(source))
    text, _media = render_markdown(document)
    assert "a * b" in text
    assert r"\*" not in text
    assert r"\---" in text
    assert r"1\. Not a list" in text
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "looks.md"
    docx_to_md(input_docx=source, output_md=md, comments_path=tmp_path / "looks.comments.json")
    output = tmp_path / "back.docx"
    convert(template=template, input_md=md, output=output)
    paragraphs = [paragraph.text for paragraph in Document(str(output)).paragraphs if paragraph.text]
    assert paragraphs == ["a * b", "---", "1. Not a list"]


def test_parent_directory_image_is_not_written_outside(tmp_path: Path) -> None:
    secret = tmp_path / "secret.png"
    secret.write_bytes(_PNG.read_bytes())
    pack = tmp_path / "pack"
    pack.mkdir()
    md = pack / "note.md"
    md.write_text("![Secret](../secret.png)\n", encoding="utf-8")
    docx_path = pack / "note.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=docx_path)
    export = tmp_path / "export"
    exported = export / "note.md"
    docx_to_md(
        input_docx=docx_path,
        output_md=exported,
        comments_path=export / "note.comments.json",
    )
    text = exported.read_text(encoding="utf-8")
    assert ".." not in text
    written = list(export.rglob("*.png"))
    assert written
    assert all(export == path or export in path.parents for path in written)
    assert secret.read_bytes() == _PNG.read_bytes()
    assert not (tmp_path / "media").exists()


def test_emphasis_links_and_breaks_round_trip(tmp_path: Path) -> None:
    """Cases the edge-case file does not contain. A fixture match is not enough."""
    template = save_placeholder(tmp_path / "brand.dotx")
    cases = [
        "**bold *and italic* inside**\n",
        "*italic **both** more*\n",
        "**bold***italic*\n",
        "*italic***bold**\n",
        "pre*word*post and pre_word_post\n",
        "See 2*3 and a * b.\n",
        "**see [guide](https://example.com/x) now**\n",
        "*see [guide](https://example.com/x) now*\n",
        "see [**guide**](https://example.com/x) now\n",
        "***see [guide](https://example.com/x) now***\n",
        "**hello  \nworld**\n",
        "**before `code` after**\n",
        "1. alpha  \n   beta\n2. gamma\n",
        "1. **bold** [guide](https://example.com/g)\n",
        "1. Parent\n   - bullet child\n2. Next\n",
        "- Parent\n  1. ordered child\n  2. second\n- Next\n",
        "> quote *em*  \n> next\n",
        (
            "| Name | Note |\n"
            "| --- | --- |\n"
            "| `id` | See [docs](https://example.com) |\n"
            "| a \\| b | *c* |\n"
        ),
        "_kept as emphasis_\n",
    ]
    expected = cases[:-1] + ["*kept as emphasis*\n"]
    for index, (source, want) in enumerate(zip(cases, expected)):
        md = tmp_path / f"phrase-{index}.md"
        md.write_text(source, encoding="utf-8")
        output = tmp_path / f"phrase-{index}.docx"
        convert(template=template, input_md=md, output=output)
        assert _markdown_from_docx(output) == want


def test_image_inside_emphasis_round_trips(tmp_path: Path) -> None:
    folder = tmp_path / "pic"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "edge.png").write_bytes(_PNG.read_bytes())
    source = "**before ![Alt](media/edge.png) after**\n"
    md = folder / "pic.md"
    md.write_text(source, encoding="utf-8")
    output = folder / "pic.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    assert _markdown_from_docx(output) == source


def test_dot_slash_image_path_canonicalises(tmp_path: Path) -> None:
    folder = tmp_path / "dot"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "edge.png").write_bytes(_PNG.read_bytes())
    md = folder / "dot.md"
    md.write_text("![Alt](./media/edge.png)\n", encoding="utf-8")
    output = folder / "dot.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    assert _markdown_from_docx(output) == "![Alt](media/edge.png)\n"


def test_different_caption_is_kept(tmp_path: Path) -> None:
    folder = tmp_path / "cap"
    folder.mkdir()
    (folder / "media").mkdir()
    (folder / "media" / "edge.png").write_bytes(_PNG.read_bytes())
    md = folder / "cap.md"
    md.write_text("![Alt](media/edge.png)\n", encoding="utf-8")
    docx_path = folder / "cap.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=docx_path)
    text, _media = render_markdown(Document(str(docx_path)))
    assert text == "![Alt](media/edge.png)\n"
    document = Document(str(docx_path))
    document.add_paragraph("Different caption", style="Caption")
    changed = folder / "changed.docx"
    document.save(str(changed))
    changed_text, _media = render_markdown(Document(str(changed)))
    assert "Different caption" in changed_text


def test_significance_asterisks_round_trip(tmp_path: Path) -> None:
    """`*` / `**` / `***` on a result stay asterisks.

    A coefficient (`.42*`), a legend (`* p < .05`), and real emphasis in the
    same note must not become a bullet, italic, bold, or a horizontal rule.
    A line of only `***` is still a rule. A real `*` bullet is still a bullet.
    """
    assert type(parse_markdown("* p < .05. ** p < .01.\n")[0]).__name__ == "Paragraph"
    assert type(parse_markdown("* a real bullet\n")[0]).__name__ == "ListBlock"
    assert type(parse_markdown("***\n")[0]).__name__ == "ThematicBreak"
    assert type(parse_markdown("*The group effect was .42*\n")[0]).__name__ == "Paragraph"

    template = save_placeholder(tmp_path / "brand.dotx")
    report = "\n".join(
        [
            "Group β = .42*, time β = .11, interaction β = .31**.",
            "",
            "F(2, 86) = 4.51, p < .001***.",
            "",
            "The *group* effect was .42* and the **time** effect was .11.",
            "",
            "* p < .05. ** p < .01. *** p < .001.",
            "",
            "*p < .05. **p < .01. ***p < .001.",
            "",
            "| Predictor | β |",
            "| --- | --- |",
            "| Group | .42* |",
            "| Time | .11 |",
            "| Group x Time | .31** |",
            "",
            "***",
            "",
            "* a real bullet",
            "",
            "See 2*3 and pre_word_post.",
        ]
    ) + "\n"
    report_back = "\n".join(
        [
            "Group β = .42*, time β = .11, interaction β = .31**.",
            "",
            r"F(2, 86) = 4.51, p \< .001\*\*\*.",
            "",
            r"The *group* effect was .42\* and the **time** effect was .11.",
            "",
            r"\* p \< .05. ** p \< .01. *** p \< .001.",
            "",
            r"\*p \< .05. \*\*p \< .01. \*\*\*p \< .001.",
            "",
            "| Predictor | β |",
            "| --- | --- |",
            "| Group | .42* |",
            "| Time | .11 |",
            "| Group x Time | .31** |",
            "",
            "---",
            "",
            "- a real bullet",
            "",
            "See 2*3 and pre_word_post.",
        ]
    ) + "\n"
    cases = {
        "report": (report, report_back),
        "legend-lines": (
            "* p < .05.\n\n** p < .01.\n\n*** p < .001.\n",
            "\\* p \\< .05.\n\n** p \\< .01.\n\n*** p \\< .001.\n",
        ),
        "legend-wrapped": (
            "* p < .05.\n** p < .01.\n*** p < .001.\n",
            "\\* p \\< .05. ** p \\< .01. *** p \\< .001.\n",
        ),
        "two-tailed": (
            "* p < .05, two-tailed.\n",
            "\\* p \\< .05, two-tailed.\n",
        ),
        "parenthetical": (
            "* p < .05 (two-tailed).\n",
            "\\* p \\< .05 (two-tailed).\n",
        ),
        "bonferroni": (
            "* p < .05, Bonferroni-adjusted.\n",
            "\\* p \\< .05, Bonferroni-adjusted.\n",
        ),
        "leq": (
            "* p ≤ .05. ** p ≤ .01.\n",
            "\\* p ≤ .05. ** p ≤ .01.\n",
        ),
        "equals": ("* p = .032.\n", "\\* p = .032.\n"),
        "greater": ("* p > .05.\n", "\\* p > .05.\n"),
        "after-number": (
            "The test was significant, p < .05*.\n",
            "The test was significant, p \\< .05\\*.\n",
        ),
        "sentence-stays-a-bullet": (
            "* p < .05 was the cutoff we used\n",
            "- p \\< .05 was the cutoff we used\n",
        ),
        "mixed-list": (
            "* apples\n* p < .05.\n",
            "- apples\n- p \\< .05.\n",
        ),
        "dash-stays-a-list": ("- p < .05.\n", "- p \\< .05.\n"),
        "nested-under-a-list": (
            "1. Model\n   * p < .05. ** p < .01.\n",
            "1. Model\n   - p \\< .05. ** p \\< .01.\n",
        ),
        "quote": (
            "> * p < .05. ** p < .01.\n",
            "> \\* p \\< .05. ** p \\< .01.\n",
        ),
        "note-in-a-cell": (
            "| Note |\n| --- |\n| * p < .05 |\n| .42* |\n",
            "| Note |\n| --- |\n| * p \\< .05 |\n| .42* |\n",
        ),
        "emphasis-closes": ("*The group effect was .42*\n", "*The group effect was .42*\n"),
        "bold-italic": ("***both***\n", "***both***\n"),
        "code-span": (
            "Use `* p < .05` and `.42*` in prose.\n",
            "Use `* p < .05` and `.42*` in prose.\n",
        ),
        "fence": ("```\n* p < .05. ** p < .01.\n```\n", "```\n* p < .05. ** p < .01.\n```\n"),
        "not-significant-marker": ("* ns\n", "- ns\n"),
        "heading": ("# The effect was .42*\n", "# The effect was .42*\n"),
    }
    report_docx = None
    for name, (source, want) in cases.items():
        md = tmp_path / f"{name}.md"
        md.write_text(source, encoding="utf-8")
        output = tmp_path / f"{name}.docx"
        convert(template=template, input_md=md, output=output)
        assert _markdown_from_docx(output) == want
        again = tmp_path / f"{name}-again.md"
        again.write_text(want, encoding="utf-8")
        again_docx = tmp_path / f"{name}-again.docx"
        convert(template=template, input_md=again, output=again_docx)
        assert _markdown_from_docx(again_docx) == want
        if name == "report":
            report_docx = output

    document = Document(str(report_docx))
    writer = _MarkdownWriter(document)
    seen_legend = False
    seen_emphasis = False
    for paragraph in document.paragraphs:
        text = paragraph.text
        if text.startswith("* p <") or text.startswith("*p <"):
            seen_legend = True
            assert writer._list_info(paragraph) is None
            assert all(not run.bold and not run.italic for run in paragraph.runs)
            assert "*" in text
        if "group" in text:
            seen_emphasis = True
            flags = [
                (run.text, bool(run.bold), bool(run.italic))
                for run in paragraph.runs
                if run.text
            ]
            assert ("group", False, True) in flags
            assert ("time", True, False) in flags
            assert any(
                ".42*" in run_text and not bold and not italic
                for run_text, bold, italic in flags
            )
        if "2*3" in text:
            assert all(not run.bold and not run.italic for run in paragraph.runs)
    assert seen_legend and seen_emphasis
    assert any(_is_horizontal_rule(paragraph) for paragraph in document.paragraphs)
    assert any(
        writer._list_info(paragraph) is not None and paragraph.text == "a real bullet"
        for paragraph in document.paragraphs
    )
    starred = [
        run.text
        for table in document.tables
        for row in table.rows
        for cell in row.cells
        for paragraph in cell.paragraphs
        for run in paragraph.runs
        if "*" in run.text
    ]
    assert any(".42*" in text for text in starred)
    assert any(".31**" in text for text in starred)
    assert starred
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if "*" in run.text:
                            assert not run.bold and not run.italic


def test_word_significance_stars_stay_plain(tmp_path: Path) -> None:
    document = Document()
    document.add_paragraph("β = .42*, interaction β = .31**.")
    document.add_paragraph("* p < .05. ** p < .01. *** p < .001.")
    mixed = document.add_paragraph()
    mixed.add_run("The ")
    italic = mixed.add_run("group")
    italic.italic = True
    mixed.add_run(" effect was .42*.")
    timed = document.add_paragraph()
    timed.add_run("The ")
    strong = timed.add_run("time")
    strong.bold = True
    timed.add_run(" effect was .11**.")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Predictor"
    table.cell(0, 1).text = "β"
    table.cell(1, 0).text = "Group"
    table.cell(1, 1).text = ".42*"
    source = tmp_path / "sig.docx"
    document.save(str(source))
    text, _media = render_markdown(Document(str(source)))
    assert "β = .42*, interaction β = .31**." in text
    assert r"\* p \< .05. ** p \< .01. *** p \< .001." in text
    assert r"The *group* effect was .42\*." in text
    assert r"The **time** effect was .11\*\*." in text
    assert "- p" not in text
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "sig.md"
    docx_to_md(input_docx=source, output_md=md, comments_path=tmp_path / "sig.comments.json")
    output = tmp_path / "back.docx"
    convert(template=template, input_md=md, output=output)
    assert _markdown_from_docx(output) == _nl(text)
    returned = Document(str(output))
    writer = _MarkdownWriter(returned)
    legend = [
        paragraph
        for paragraph in returned.paragraphs
        if paragraph.text.startswith("* p <")
    ]
    assert len(legend) == 1
    assert writer._list_info(legend[0]) is None
    assert all(not run.bold and not run.italic for run in legend[0].runs)
    emphasis = [paragraph for paragraph in returned.paragraphs if "group" in paragraph.text]
    assert len(emphasis) == 1
    flags = [
        (run.text, bool(run.bold), bool(run.italic))
        for run in emphasis[0].runs
        if run.text
    ]
    assert ("group", False, True) in flags
    assert any(".42*" in run_text and not bold and not italic for run_text, bold, italic in flags)


def _apply(document, text: str, num_id: int, ilvl: int) -> None:
    paragraph = document.add_paragraph(text)
    _apply_numbering(paragraph, num_id=num_id, ilvl=ilvl)


def _outline(document) -> list:
    writer = _MarkdownWriter(document)
    events: list = []
    for block in document.iter_inner_content():
        if isinstance(block, DocxTable):
            events.append(("table", _table_outline(block), _orient_after(document, block._tbl)))
            continue
        if not _keep_paragraph(block):
            continue
        if _is_page_break_only(block):
            events.append(("break",))
            continue
        if _is_horizontal_rule(block):
            events.append(("hr",))
            continue
        info = _code_info(block)
        if info is not None or writer._legacy_code_block(block):
            body = block.text.replace("\r\n", "\n").rstrip("\n")
            events.append(("code", info or "", body))
            continue
        listed = writer._list_info(block)
        if listed is not None:
            ordered, ilvl, num_id, start = listed
            ordinal = writer._take_ordinal(num_id, ilvl, start) if ordered else None
            events.append(("item", ordered, ilvl, ordinal, _runs_outline(block)))
            continue
        style = _style_name(block)
        events.append((style, _runs_outline(block)))
    events.append(
        (
            "sections",
            tuple(
                (
                    "landscape" if int(section.page_width) > int(section.page_height) else "portrait",
                    "\n".join(paragraph.text for paragraph in section.footer.paragraphs),
                )
                for section in document.sections
            ),
        )
    )
    return events


def _keep_paragraph(paragraph) -> bool:
    if paragraph.text.strip() or _is_page_break_only(paragraph) or _is_horizontal_rule(paragraph):
        return True
    if _runs_outline(paragraph):
        return True
    return False


def _table_outline(table) -> list:
    rows = []
    for row in table.rows:
        cells = []
        seen: set[int] = set()
        for cell in row.cells:
            ident = id(cell._tc)
            if ident in seen:
                continue
            seen.add(ident)
            paragraphs = [_runs_outline(paragraph) for paragraph in cell.paragraphs]
            cells.append([item for item in paragraphs if item])
        rows.append(cells)
    return rows


def _runs_outline(paragraph) -> list:
    items: list = []
    for piece in paragraph.iter_inner_content():
        if isinstance(piece, Hyperlink):
            items.append(("link", piece.url, _flat_runs(piece.runs)))
            continue
        items.extend(_flat_runs([piece]))
    return items


def _flat_runs(runs) -> list:
    items: list = []
    for run in runs:
        code = (run.font.name or "").lower() in _CODE_FONTS
        buf: list[str] = []

        def flush() -> None:
            text = "".join(buf)
            buf.clear()
            if not text:
                return
            item = ("t", text, bool(run.bold), bool(run.italic), code)
            if items and items[-1][0] == "t" and items[-1][2:] == item[2:]:
                previous = items[-1]
                items[-1] = ("t", previous[1] + text, *previous[2:])
            else:
                items.append(item)

        for inner in run.iter_inner_content():
            if isinstance(inner, str):
                parts = inner.split("\n")
                for index, part in enumerate(parts):
                    if part:
                        buf.append(part)
                    if index < len(parts) - 1:
                        flush()
                        items.append(("br",))
            elif isinstance(inner, Drawing) and inner.has_picture:
                flush()
                items.append(
                    (
                        "img",
                        sha256(inner.image.blob).hexdigest(),
                        _drawing_alt(inner),
                        _safe_image_relpath(_drawing_name(inner)) or "",
                    )
                )
        flush()
    return items


def _orient_after(document, element) -> str:
    nxt = element.getnext()
    sect = None
    while nxt is not None:
        if nxt.tag == qn("w:p"):
            p_pr = nxt.find(qn("w:pPr"))
            if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
                sect = p_pr.find(qn("w:sectPr"))
                break
        nxt = nxt.getnext()
    if sect is None:
        sect = document.element.body.find(qn("w:sectPr"))
    page = sect.find(qn("w:pgSz"))
    orient = page.get(qn("w:orient"))
    if orient:
        return orient
    return "landscape" if int(page.get(qn("w:w"))) > int(page.get(qn("w:h"))) else "portrait"
