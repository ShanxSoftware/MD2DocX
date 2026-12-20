"""Issue #9: figures, SVG raster, and optional Mermaid."""

from __future__ import annotations

import subprocess
from io import StringIO
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn
from docx.section import Section

from docx2md.convert import convert as docx_to_md
from md2docx import ConvertError
from md2docx.cli import main
from md2docx.convert import convert
from md2docx.figures import FIGURE_ATTR
from md2docx.images import content_width, stored_image_src
from md2docx.markdown import CodeBlock, Figure, Image, Paragraph, parse_markdown
from md2docx.mermaid import render_mermaid_png
from tests.conftest import ROOT, save_placeholder
from tests.test_tables import _is_landscape, _sectpr_after

_PNG = (ROOT / "tests" / "fixtures" / "media" / "edge.png").read_bytes()
_SVG = """<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="80" height="40" viewBox="0 0 80 40">
  <rect width="80" height="40" fill="#336699"/>
  <circle cx="20" cy="20" r="8" fill="#ffffff"/>
  <path d="M40 30 L55 10 L70 30 Z" fill="#ffcc00"/>
</svg>
"""


def _pack(tmp_path: Path, source: str, *, name: str = "note.md") -> tuple[Path, Path]:
    folder = tmp_path / "pack"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "chart.png").write_bytes(_PNG)
    md = folder / name
    md.write_text(source, encoding="utf-8")
    return md, save_placeholder(tmp_path / "brand.dotx")


def _markdown_back(docx_path: Path, export: Path) -> str:
    exported = export / "note.md"
    docx_to_md(
        input_docx=docx_path,
        output_md=exported,
        comments_path=export / "note.comments.json",
    )
    return exported.read_text(encoding="utf-8")


def _captions(docx_path: Path) -> list[str]:
    document = Document(str(docx_path))
    return [paragraph.text for paragraph in document.paragraphs if paragraph.text.strip()]


def _picture_widths(docx_path: Path) -> list[int]:
    document = Document(str(docx_path))
    widths: list[int] = []
    for extent in document.element.xpath(".//wp:extent"):
        widths.append(int(extent.get("cx")))
    return widths


def test_caption_paragraph_becomes_a_figure() -> None:
    blocks = parse_markdown("![A line chart](media/chart.png)\n\nFigure: Weekly scores\n")
    assert len(blocks) == 1
    figure = blocks[0]
    assert isinstance(figure, Figure)
    assert figure.number is None
    assert figure.title == "Weekly scores"
    assert figure.alt == "A line chart"
    assert figure.mermaid is None


def test_bold_figure_marker_and_explicit_number() -> None:
    blocks = parse_markdown(
        "![A line chart](media/chart.png)\n\n**Figure.** Weekly scores\n\n"
        "![Other](media/other.png)\n\nFigure 4: Later scores\n"
    )
    assert isinstance(blocks[0], Figure)
    assert blocks[0].number is None
    assert blocks[0].title == "Weekly scores"
    assert isinstance(blocks[1], Figure)
    assert blocks[1].number == 4
    assert blocks[1].title == "Later scores"


def test_alt_text_figure_requires_a_number() -> None:
    figure = parse_markdown("![Figure 2. Weekly scores](media/chart.png)\n")[0]
    assert isinstance(figure, Figure)
    assert figure.number == 2
    assert figure.title == "Weekly scores"
    plain = parse_markdown("![Just a chart](media/chart.png)\n")[0]
    assert isinstance(plain, Image)
    inline = parse_markdown("See ![Figure 1. Weekly scores](media/chart.png) here.\n")[0]
    assert isinstance(inline, Paragraph)


def test_caption_with_a_link_stays_a_paragraph() -> None:
    blocks = parse_markdown(
        "![A line chart](media/chart.png)\n\nFigure: see [notes](https://example.com)\n"
    )
    assert isinstance(blocks[0], Image)
    assert isinstance(blocks[1], Paragraph)


def test_mermaid_fence_stays_code_until_convert() -> None:
    blocks = parse_markdown("```mermaid\ngraph TD\n  A-->B\n```\n")
    assert isinstance(blocks[0], CodeBlock)
    assert blocks[0].info == "mermaid"


def test_plain_image_round_trip_is_unchanged(tmp_path: Path) -> None:
    source = "![Alt](media/chart.png)\n"
    md, template = _pack(tmp_path, source)
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    assert _markdown_back(output, tmp_path / "export") == source
    assert _captions(output) == ["Alt"]


def test_png_figure_caption_is_numbered_and_round_trips(tmp_path: Path) -> None:
    source = "![A line chart](media/chart.png)\n\nFigure: Weekly scores\n"
    md, template = _pack(tmp_path, source)
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    document = Document(str(output))
    captions = [p for p in document.paragraphs if p.style is not None and p.style.name == "Caption"]
    assert len(captions) == 1
    assert captions[0].text == "Figure 1. Weekly scores"
    assert captions[0].runs[0].bold is True
    assert captions[0].runs[0].text == "Figure 1"
    assert captions[0].runs[1].italic is True
    assert captions[0]._p.get(FIGURE_ATTR) == "1"
    alts = document.element.xpath(".//wp:docPr/@descr")
    assert "A line chart" in alts
    limit = int(content_width(document))
    assert _picture_widths(output) == [limit]
    assert int(document.sections[0].page_width) < int(document.sections[0].page_height)

    exported = _markdown_back(output, tmp_path / "export")
    assert exported == "![A line chart](media/chart.png)\n\nFigure 1: Weekly scores\n"
    media = list((tmp_path / "export").rglob("*.png"))
    assert len(media) == 1
    assert media[0].read_bytes() == _PNG

    again = tmp_path / "again.docx"
    convert(template=template, input_md=tmp_path / "export" / "note.md", output=again)
    assert _markdown_back(again, tmp_path / "export2") == exported
    assert _captions(again) == ["Figure 1. Weekly scores"]


def test_explicit_number_is_kept_and_gaps_stay_free(tmp_path: Path) -> None:
    source = (
        "![First](media/chart.png)\n\nFigure: First scores\n\n"
        "![Third](media/chart.png)\n\nFigure 3: Third scores\n"
    )
    md, template = _pack(tmp_path, source)
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    assert _captions(output) == ["Figure 1. First scores", "Figure 3. Third scores"]
    exported = _markdown_back(output, tmp_path / "export")
    assert "Figure 1: First scores" in exported
    assert "Figure 3: Third scores" in exported
    assert _markdown_back(
        _convert_again(tmp_path, template, exported),
        tmp_path / "export2",
    ) == exported


def test_alt_form_round_trips_without_a_second_paragraph(tmp_path: Path) -> None:
    source = "![Figure 2. Weekly scores](media/chart.png)\n"
    md, template = _pack(tmp_path, source)
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    assert _captions(output) == ["Figure 2. Weekly scores"]
    assert _markdown_back(output, tmp_path / "export") == source


def test_duplicate_figure_number_writes_nothing(tmp_path: Path) -> None:
    source = (
        "![A](media/chart.png)\n\nFigure 2: One\n\n"
        "![B](media/chart.png)\n\nFigure 2: Two\n"
    )
    md, template = _pack(tmp_path, source)
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError) as caught:
        convert(template=template, input_md=md, output=output)
    assert "2" in str(caught.value)
    assert "more than once" in str(caught.value)
    assert not output.exists()


def test_figure_number_zero_is_rejected(tmp_path: Path) -> None:
    md, template = _pack(tmp_path, "![Figure 0. Nope](media/chart.png)\n")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError) as caught:
        convert(template=template, input_md=md, output=output)
    assert "start at 1" in str(caught.value)
    assert not output.exists()


def test_missing_caption_style_warns_once_and_uses_normal(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.convert.caption_style_name", lambda _document: None)
    source = (
        "![A](media/chart.png)\n\nFigure: One\n\n"
        "![B](media/chart.png)\n\nFigure: Two\n"
    )
    md, template = _pack(tmp_path, source)
    warnings = StringIO()
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output, warn_stream=warnings)
    assert warnings.getvalue().count("no Caption style") == 1
    assert "Normal" in warnings.getvalue()
    document = Document(str(output))
    captions = [p for p in document.paragraphs if p._p.get(FIGURE_ATTR)]
    assert [p.text for p in captions] == ["Figure 1. One", "Figure 2. Two"]
    assert all(p.style is not None and p.style.name == "Normal" for p in captions)


def test_missing_figure_image_exits_1(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("![Gone](media/nope.png)\n\nFigure: Scores\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        ["--template", str(template), "--input", str(md), "--output", str(output)]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "nope.png" in err
    assert "not found" in err.lower()
    assert not output.exists()


def test_remote_figure_is_not_fetched(tmp_path: Path) -> None:
    md, template = _pack(tmp_path, "![Remote](https://example.com/a.png)\n\nFigure: Scores\n")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError) as caught:
        convert(template=template, input_md=md, output=output)
    assert "https://example.com/a.png" in str(caught.value)
    assert not output.exists()


def test_figure_after_a_wide_table_returns_to_portrait(tmp_path: Path) -> None:
    folder = tmp_path / "pack"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "chart.png").write_bytes(_PNG)
    headers = [f"C{index}" for index in range(1, 17)]
    table = "\n".join(
        [
            "| " + " | ".join(headers) + " |",
            "| " + " | ".join("---" for _ in headers) + " |",
            "| " + " | ".join("a" for _ in headers) + " |",
        ]
    )
    md = folder / "wide.md"
    md.write_text(
        table + "\n\n![Chart](media/chart.png)\n\nFigure: After the wide table\n",
        encoding="utf-8",
    )
    output = tmp_path / "wide.docx"
    convert(template=ROOT / "templates" / "psychoedu.dotx", input_md=md, output=output)
    document = Document(str(output))
    assert _is_landscape(_sectpr_after(document.tables[0]._tbl))
    caption = next(p for p in document.paragraphs if "After the wide table" in p.text)
    assert not _is_landscape(_sectpr_after(caption._p))
    portrait = Section(_sectpr_after(caption._p), document.part)
    assert _picture_widths(output)[-1] == int(content_width(document, portrait))


def test_svg_is_rasterised_and_round_trips_as_png(tmp_path: Path) -> None:
    folder = tmp_path / "pack"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "chart.svg").write_text(_SVG, encoding="utf-8")
    md = folder / "note.md"
    md.write_text("![Flow](media/chart.svg)\n\nFigure: Study flow\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    assert _captions(output) == ["Figure 1. Study flow"]
    import zipfile

    with zipfile.ZipFile(output) as package:
        media = [name for name in package.namelist() if name.startswith("word/media/")]
        assert media
        blob = package.read(media[0])
    assert blob.startswith(b"\x89PNG")
    assert blob != _SVG.encode("utf-8")
    exported = _markdown_back(output, tmp_path / "export")
    assert exported == "![Flow](media/chart.png)\n\nFigure 1: Study flow\n"
    written = tmp_path / "export" / "media" / "chart.png"
    assert written.read_bytes() == blob
    again = tmp_path / "again.docx"
    convert(
        template=save_placeholder(tmp_path / "brand2.dotx"),
        input_md=tmp_path / "export" / "note.md",
        output=again,
    )
    assert _captions(again) == ["Figure 1. Study flow"]


def test_plain_svg_keeps_image_behaviour(tmp_path: Path) -> None:
    folder = tmp_path / "pack"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "diagram.svg").write_text(_SVG, encoding="utf-8")
    md = folder / "note.md"
    md.write_text("![Diagram](media/diagram.svg)\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    assert _markdown_back(output, tmp_path / "export") == "![Diagram](media/diagram.png)\n"


def test_missing_svg_writes_nothing(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("![Gone](media/missing.svg)\n\nFigure: Scores\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        ["--template", str(template), "--input", str(md), "--output", str(output)]
    )
    assert code == 1
    assert "missing.svg" in capsys.readouterr().err
    assert not output.exists()


def test_missing_svg_rasteriser_names_the_tool(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.svg._BACKENDS", ())
    folder = tmp_path / "pack"
    (folder / "media").mkdir(parents=True)
    (folder / "media" / "chart.svg").write_text(_SVG, encoding="utf-8")
    md = folder / "note.md"
    md.write_text("![Flow](media/chart.svg)\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError) as caught:
        convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    message = str(caught.value)
    assert "rasteriser not found" in message
    assert "cairosvg" in message
    assert "rsvg-convert" in message
    assert "MD2DOCX_RSVG" in message
    assert "chart.svg" in message
    assert not output.exists()


def test_stored_svg_path_uses_png_suffix() -> None:
    assert stored_image_src("media/chart.svg") == "media/chart.png"
    assert stored_image_src("./media/Chart.SVG") == "media/Chart.png"
    assert stored_image_src("media/chart.png") == "media/chart.png"
    assert stored_image_src(r"..\secret.svg") is None


def test_mermaid_without_a_renderer_exits_1(tmp_path: Path, monkeypatch, capsys) -> None:
    monkeypatch.delenv("MD2DOCX_MERMAID", raising=False)
    monkeypatch.setattr("md2docx.mermaid.shutil.which", lambda _name: None)
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("```mermaid\ngraph TD\n  A-->B\n```\n\nFigure: Study flow\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        ["--template", str(template), "--input", str(md), "--output", str(output)]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "mmdc" in err
    assert "MD2DOCX_MERMAID" in err
    assert "--mermaid" in err
    assert not output.exists()
    assert not (tmp_path / "media").exists()


def test_mermaid_renders_to_media_and_round_trips(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("MD2DOCX_MERMAID", raising=False)
    monkeypatch.setattr("md2docx.mermaid.shutil.which", lambda _name: "mmdc")

    def fake(_command: str, source: str) -> bytes:
        assert "A-->B" in source
        return _PNG

    monkeypatch.setattr("md2docx.mermaid.render_mermaid_png", fake)
    folder = tmp_path / "pack"
    folder.mkdir()
    md = folder / "note.md"
    md.write_text("```mermaid\ngraph TD\n  A-->B\n```\n\nFigure: Study flow\n", encoding="utf-8")
    output = folder / "note.docx"
    convert(template=save_placeholder(tmp_path / "brand.dotx"), input_md=md, output=output)
    rendered = folder / "media" / "mermaid-1.png"
    assert rendered.read_bytes() == _PNG
    assert _captions(output) == ["Figure 1. Study flow"]
    exported = _markdown_back(output, tmp_path / "export")
    assert exported == "![Figure 1. Study flow](media/mermaid-1.png)\n"
    again = tmp_path / "again.docx"
    convert(
        template=save_placeholder(tmp_path / "brand2.dotx"),
        input_md=tmp_path / "export" / "note.md",
        output=again,
    )
    assert _captions(again) == ["Figure 1. Study flow"]


def test_mermaid_as_code_and_mermaid_code_fence(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.mermaid.shutil.which", lambda _name: None)

    def fail(*_args, **_kwargs):
        raise AssertionError("renderer should not run")

    monkeypatch.setattr("md2docx.mermaid.render_mermaid_png", fail)
    template = save_placeholder(tmp_path / "brand.dotx")
    flagged = tmp_path / "flag.md"
    flagged.write_text("```mermaid\ngraph TD\n  A-->B\n```\n", encoding="utf-8")
    flagged_out = tmp_path / "flag.docx"
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(flagged),
            "--output",
            str(flagged_out),
            "--mermaid-as-code",
        ]
    )
    assert code == 0
    document = Document(str(flagged_out))
    assert any("A-->B" in paragraph.text for paragraph in document.paragraphs)
    info = document.paragraphs[0]._p.get(
        "{https://github.com/ShanxSoftware/MD2DocX}code-info"
    )
    assert info == "mermaid"

    durable = tmp_path / "durable.md"
    durable.write_text("```mermaid-code\ngraph TD\n  A-->B\n```\n", encoding="utf-8")
    durable_out = tmp_path / "durable.docx"
    monkeypatch.setattr("md2docx.mermaid.shutil.which", lambda _name: "mmdc")
    convert(template=template, input_md=durable, output=durable_out)
    info = Document(str(durable_out)).paragraphs[0]._p.get(
        "{https://github.com/ShanxSoftware/MD2DocX}code-info"
    )
    assert info == "mermaid-code"


def test_plantuml_stays_code(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.mermaid.shutil.which", lambda _name: "mmdc")

    def fail(*_args, **_kwargs):
        raise AssertionError("plantuml must not be rendered")

    monkeypatch.setattr("md2docx.mermaid.render_mermaid_png", fail)
    md, template = _pack(tmp_path, "```plantuml\n@startuml\nA -> B\n@enduml\n```\n")
    output = tmp_path / "out.docx"
    convert(template=template, input_md=md, output=output)
    paragraph = Document(str(output)).paragraphs[0]
    assert "A -> B" in paragraph.text
    assert paragraph._p.get("{https://github.com/ShanxSoftware/MD2DocX}code-info") == "plantuml"


def test_mmdc_source_is_not_a_shell_argument(tmp_path: Path, monkeypatch) -> None:
    tool = tmp_path / "mmdc.cmd"
    tool.write_text("", encoding="utf-8")
    seen: dict = {}

    def fake_run(argv, **kwargs):
        seen["argv"] = list(argv)
        seen["shell"] = kwargs.get("shell", False)
        dest = Path(argv[argv.index("-o") + 1])
        dest.write_bytes(_PNG)
        return subprocess.CompletedProcess(argv, 0, b"", b"")

    monkeypatch.setattr("md2docx.mermaid.subprocess.run", fake_run)
    assert render_mermaid_png(str(tool), "graph TD\n  A-->B\n").startswith(b"\x89PNG")
    assert seen["shell"] is False
    assert "A-->B" not in " ".join(seen["argv"])
    assert "-i" in seen["argv"] and "-o" in seen["argv"]


def test_help_mentions_mermaid(capsys) -> None:
    assert main(["--help"]) == 0
    out = capsys.readouterr().out
    assert "--mermaid" in out
    assert "--mermaid-as-code" in out


def _convert_again(tmp_path: Path, template: Path, markdown: str) -> Path:
    export = tmp_path / "export"
    output = tmp_path / "second.docx"
    convert(template=template, input_md=export / "note.md", output=output)
    assert (export / "note.md").read_text(encoding="utf-8") == markdown
    return output
