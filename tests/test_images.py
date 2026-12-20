"""Image path tests. Missing files and remote URLs must fail."""

from __future__ import annotations

from pathlib import Path

from md2docx import ConvertError
from md2docx.cli import main
from md2docx.convert import convert
from tests.conftest import save_placeholder


def test_missing_image_path_exits_1(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("![gone](media/nope.png)\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(output),
        ]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "not found" in err.lower()
    assert "nope.png" in err
    assert not output.exists()


def test_remote_image_url_exits_1(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("![remote](https://example.com/a.png)\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(output),
        ]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "http" in err.lower()
    assert not output.exists()


def test_convert_rejects_remote_src(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("![remote](https://example.com/a.png)\n", encoding="utf-8")
    try:
        convert(template=template, input_md=md, output=tmp_path / "out.docx")
        raise AssertionError("expected ConvertError")
    except ConvertError as exc:
        assert "https://example.com/a.png" in str(exc)
