"""Build the Word edge-case fixture.

This document is not produced from tests/fixtures/edge-cases.md. It uses Word
forms the Markdown file does not spell out: a numbering start override, a
stock single-level bullet with a nested item, a one-line fence, and a rule
whose border weight is not the one md2docx writes.
"""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path

from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

from md2docx.convert import (
    _CODE_INFO_ATTR,
    _append_abstract,
    _append_ordered_num,
    _apply_numbering,
    _constrain_table,
    _make_landscape,
    _numbering_max_ids,
    _paragraph_ending_section,
    _set_section_type,
)
from md2docx.fields import wxpath
from md2docx.images import content_width, set_alt_text, set_image_source
from md2docx.styles import apply_monospace, build_placeholder_document

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_PNG = Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "media" / "edge.png"


def build_edge_docx(path: Path) -> Path:
    document = build_placeholder_document("Psychoeducation")
    _drop_empty_opener(document)
    _quote(document, "Start from the review note, not the title.")
    _heading(document, "Heading 2", [("Field ", False, False), ("notes", False, True)])
    _link_paragraph(document)
    num_id = _num_with_start_override(document, 7)
    for text in ("First aim", "Second aim", "Third aim"):
        _numbered(document, text, num_id, 0)
    document.add_paragraph("Interruption in the same list.")
    for text in ("Fourth aim", "Fifth aim"):
        _numbered(document, text, num_id, 0)
    bullet = _single_level_bullet_num(document)
    _numbered(document, "Pack", bullet, 0)
    _numbered(document, "Cards", bullet, 1)
    _numbered(document, "Close the pack", bullet, 0)
    ordered = _append_ordered_num(document.part.numbering_part._element, 0, 1)
    _numbered(document, "One", ordered, 0)
    _numbered(document, "Child", ordered, 1)
    _numbered(document, "Two", ordered, 0)
    _narrow_table(document)
    document.add_paragraph("---")
    document.add_paragraph("1. Not a list")
    document.add_paragraph("# Not a heading")
    document.add_paragraph("> Not a quote")
    token = document.add_paragraph()
    apply_monospace(token.add_run("token"))
    _horizontal_rule(document)
    _heading(document, "Heading 1", [("Session ", False, False), ("Review", True, False)])
    _code(document, "python", "total = 1\nprint(total)")
    _code(document, "text", "one line")
    broken = document.add_paragraph()
    broken.add_run().add_break(WD_BREAK.PAGE)
    kept = document.add_paragraph()
    kept.add_run("Kept")
    kept.add_run().add_break(WD_BREAK.LINE)
    kept.add_run("together.")
    _picture(document)
    _landscape_table(document)
    document.add_paragraph("Back to portrait.")
    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(path))
    return path


def _drop_empty_opener(document) -> None:
    body = document.element.body
    first = body.find(qn("w:p"))
    if first is None or "".join(first.itertext()).strip():
        return
    p_pr = first.find(qn("w:pPr"))
    if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
        return
    body.remove(first)


def _quote(document, text: str) -> None:
    document.add_paragraph(text, style="Quote")


def _heading(document, style: str, runs: list[tuple[str, bool, bool]]) -> None:
    paragraph = document.add_paragraph(style=style)
    _runs(paragraph, runs)


def _runs(paragraph, runs: list[tuple[str, bool, bool]]) -> None:
    for text, bold, italic in runs:
        run = paragraph.add_run(text)
        if bold:
            run.bold = True
        if italic:
            run.italic = True


def _link_paragraph(document) -> None:
    paragraph = document.add_paragraph("See the ")
    link = OxmlElement("w:hyperlink")
    link.set(
        qn("r:id"),
        paragraph.part.relate_to(
            "https://example.com/guide(2026)",
            RT.HYPERLINK,
            is_external=True,
        ),
    )
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = "field guide"
    run.append(text)
    link.append(run)
    paragraph._p.append(link)
    paragraph.add_run(" before numbering.")


def _numbered(document, text: str, num_id: int, ilvl: int) -> None:
    paragraph = document.add_paragraph(text)
    _apply_numbering(paragraph, num_id=num_id, ilvl=ilvl)


def _num_with_start_override(document, start: int) -> int:
    numbering = document.part.numbering_part._element
    max_abs, max_num = _numbering_max_ids(numbering)
    abs_id = max_abs + 1
    num_id = max_num + 1
    _append_abstract(numbering, abs_id, kind="decimal")
    numbering.append(
        parse_xml(
            f'<w:num xmlns:w="{_W_NS}" w:numId="{num_id}">'
            f'<w:abstractNumId w:val="{abs_id}"/>'
            f'<w:lvlOverride w:ilvl="0">'
            f'<w:startOverride w:val="{start}"/>'
            f"</w:lvlOverride>"
            f"</w:num>"
        )
    )
    return num_id


def _single_level_bullet_num(document) -> int:
    """The template bullet that defines only ilvl 0, not the one md2docx adds."""
    numbering = document.part.numbering_part._element
    for abstract in wxpath(numbering, "./w:abstractNum"):
        multi = wxpath(abstract, "./w:multiLevelType/@w:val")
        if not multi or multi[0] != "singleLevel":
            continue
        level = None
        for lvl in wxpath(abstract, "./w:lvl"):
            if lvl.get(qn("w:ilvl")) == "0":
                level = lvl
                break
        if level is None:
            continue
        fmts = wxpath(level, "./w:numFmt/@w:val")
        if not fmts or fmts[0] != "bullet":
            continue
        if len(wxpath(abstract, "./w:lvl")) != 1:
            continue
        abs_id = abstract.get(qn("w:abstractNumId"))
        for num in wxpath(numbering, "./w:num"):
            ref = wxpath(num, "./w:abstractNumId/@w:val")
            if ref and ref[0] == abs_id:
                return int(num.get(qn("w:numId")))
    raise RuntimeError("Placeholder template has no single-level bullet numbering.")


def _narrow_table(document) -> None:
    table = document.add_table(rows=2, cols=3)
    headers = ("Item", "Note", "Mark")
    body = (
        [("A|B", False, False)],
        [("Keep", True, False)],
        [("later", False, True)],
    )
    for index, text in enumerate(headers):
        _set_cell(table.cell(0, index), [(text, False, False)])
    for index, runs in enumerate(body):
        _set_cell(table.cell(1, index), runs)
    _constrain_table(table, content_width(document), [1, 1, 1])


def _set_cell(cell, runs: list[tuple[str, bool, bool]]) -> None:
    paragraph = cell.paragraphs[0]
    for child in list(paragraph._p):
        if child.tag == qn("w:r"):
            paragraph._p.remove(child)
    _runs(paragraph, runs)


def _horizontal_rule(document) -> None:
    paragraph = document.add_paragraph()
    border = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "auto")
    border.append(bottom)
    paragraph._p.get_or_add_pPr().append(border)


def _code(document, info: str, body: str) -> None:
    paragraph = document.add_paragraph()
    paragraph._p.set(_CODE_INFO_ATTR, info)
    lines = body.split("\n")
    for index, line in enumerate(lines):
        run = paragraph.add_run(line)
        apply_monospace(run)
        if index < len(lines) - 1:
            run.add_break()


def _picture(document) -> None:
    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    run.add_picture(str(_PNG), width=content_width(document))
    set_alt_text(run, "Review diagram")
    set_image_source(run, "media/diagram.png")
    document.add_paragraph("Review diagram", style="Caption")


def _landscape_table(document) -> None:
    body = document.element.body
    original = body.find(qn("w:sectPr"))
    saved = deepcopy(original)
    previous = deepcopy(original)
    _set_section_type(previous, "nextPage")
    landscape = deepcopy(original)
    _set_section_type(landscape, "nextPage")
    _make_landscape(landscape)
    original.addprevious(_paragraph_ending_section(previous))
    body.replace(original, landscape)
    headers = [f"V{index}" for index in range(1, 17)]
    table = document.add_table(rows=2, cols=16)
    for index, text in enumerate(headers):
        _set_cell(table.cell(0, index), [(text, False, False)])
        _set_cell(table.cell(1, index), [("0", False, False)])
    _constrain_table(table, content_width(document, document.sections[-1]), [1] * 16)
    closer = deepcopy(body.find(qn("w:sectPr")))
    _set_section_type(closer, "nextPage")
    body.find(qn("w:sectPr")).addprevious(_paragraph_ending_section(closer))
    body.replace(body.find(qn("w:sectPr")), saved)
