"""CLI contract tests."""

from __future__ import annotations

from pathlib import Path

from md2docx import BUG_ISSUE_URL, __version__
from md2docx.cli import main
from tests.conftest import ROOT, save_placeholder


def test_help_exits_zero() -> None:
    assert main(["--help"]) == 0


def test_version_exits_zero(capsys) -> None:
    assert main(["--version"]) == 0
    out = capsys.readouterr().out
    assert __version__ in out
    assert "md2docx" in out


def test_missing_args_exit_2(capsys) -> None:
    assert main([]) == 2
    err = capsys.readouterr().err
    assert "Missing required argument" in err
    assert BUG_ISSUE_URL not in err


def test_missing_input_exit_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(tmp_path / "missing.md"),
            "--output",
            str(tmp_path / "out.docx"),
        ]
    )
    assert code == 2
    err = capsys.readouterr().err
    assert "not found" in err.lower()
    assert BUG_ISSUE_URL not in err


def test_missing_template_exit_2(tmp_path: Path, capsys) -> None:
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
    code = main(
        [
            "--template",
            str(tmp_path / "missing.dotx"),
            "--input",
            str(md),
            "--output",
            str(tmp_path / "out.docx"),
        ]
    )
    assert code == 2
    assert "not found" in capsys.readouterr().err.lower()


def test_refuse_overwrite_template(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.docx")
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(template),
        ]
    )
    assert code == 2
    assert "overwrite" in capsys.readouterr().err.lower()


def test_unexpected_error_prints_issue_url(tmp_path: Path, monkeypatch, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")

    def boom(**_kwargs):
        raise RuntimeError("kaboom")

    monkeypatch.setattr("md2docx.cli.convert", boom)
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(tmp_path / "out.docx"),
        ]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "kaboom" in err
    assert BUG_ISSUE_URL in err
    assert "unexpected error" in err.lower()


def test_sample_convert_via_cli(tmp_path: Path, capsys) -> None:
    template = ROOT / "templates" / "psychoedu.dotx"
    md = ROOT / "examples" / "sample.md"
    output = tmp_path / "nested" / "sample.docx"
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
    assert code == 0
    assert output.is_file()
    assert str(output) in capsys.readouterr().out
