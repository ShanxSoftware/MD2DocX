"""docx2md CLI and comments JSON."""

from __future__ import annotations

import json
from pathlib import Path

from docx2md import BUG_ISSUE_URL, __version__
from docx2md.cli import main
from md2docx.convert import convert
from tests.conftest import ROOT, write_commented_docx


def test_help_exits_zero() -> None:
    assert main(["--help"]) == 0


def test_version_exits_zero(capsys) -> None:
    assert main(["--version"]) == 0
    out = capsys.readouterr().out
    assert __version__ in out
    assert "docx2md" in out


def test_missing_args_exit_2(capsys) -> None:
    assert main([]) == 2
    err = capsys.readouterr().err
    assert "Missing required argument" in err
    assert BUG_ISSUE_URL not in err


def test_missing_output_exit_2(tmp_path: Path, capsys) -> None:
    source = write_commented_docx(tmp_path / "notes.docx")
    code = main(["--input", str(source)])
    assert code == 2
    err = capsys.readouterr().err
    assert "Missing required argument --output" in err
    assert BUG_ISSUE_URL not in err


def test_missing_input_exit_2(tmp_path: Path, capsys) -> None:
    code = main(
        [
            "--input",
            str(tmp_path / "missing.docx"),
            "--output",
            str(tmp_path / "out.md"),
        ]
    )
    assert code == 2
    err = capsys.readouterr().err
    assert "not found" in err.lower()
    assert BUG_ISSUE_URL not in err


def test_comments_json_and_markdown(tmp_path: Path, capsys) -> None:
    source = write_commented_docx(tmp_path / "reviewed.docx")
    output = tmp_path / "nested" / "reviewed.md"
    comments = tmp_path / "nested" / "reviewed.comments.json"
    code = main(
        [
            "--input",
            str(source),
            "--output",
            str(output),
            "--comments",
            str(comments),
        ]
    )
    assert code == 0
    captured = capsys.readouterr()
    assert str(output) in captured.out
    assert str(comments) in captured.out
    markdown = output.read_text(encoding="utf-8")
    assert "Arrival activity needs a calmer start." in markdown
    assert "Practice the breathing sequence twice." in markdown
    payload = json.loads(comments.read_text(encoding="utf-8"))
    assert payload["source"].endswith("reviewed.docx")
    assert len(payload["comments"]) == 2
    by_anchor = {item["anchor_text"]: item for item in payload["comments"]}
    first = by_anchor["Arrival activity needs a calmer start."]
    second = by_anchor["Practice the breathing sequence twice."]
    assert first["author"] == "Example Reviewer"
    assert first["text"] == "Soften the arrival script."
    assert first["anchor_text"]
    assert first["date"] == "2026-09-20T12:00:00"
    assert first["resolved"] is False
    assert second["author"] == "Example Reviewer"
    assert second["text"] == "Add a second pause after the exhale."
    assert second["anchor_text"]
    assert "id" in first and "id" in second


def test_default_comments_path(tmp_path: Path) -> None:
    source = write_commented_docx(tmp_path / "notes.docx")
    output = tmp_path / "notes.md"
    assert main(["--input", str(source), "--output", str(output)]) == 0
    comments = tmp_path / "notes.comments.json"
    assert comments.is_file()
    payload = json.loads(comments.read_text(encoding="utf-8"))
    assert len(payload["comments"]) == 2


def test_unexpected_error_prints_issue_url(tmp_path: Path, monkeypatch, capsys) -> None:
    source = write_commented_docx(tmp_path / "notes.docx")

    def boom(**_kwargs):
        raise RuntimeError("kaboom")

    monkeypatch.setattr("docx2md.cli.convert", boom)
    code = main(
        [
            "--input",
            str(source),
            "--output",
            str(tmp_path / "out.md"),
        ]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "kaboom" in err
    assert BUG_ISSUE_URL in err
    assert "unexpected error" in err.lower()


def test_round_trip_sample_contains_body_and_image(tmp_path: Path) -> None:
    docx_path = tmp_path / "sample.docx"
    convert(
        template=ROOT / "templates" / "psychoedu.dotx",
        input_md=ROOT / "examples" / "sample.md",
        output=docx_path,
    )
    output = tmp_path / "out.md"
    assert main(["--input", str(docx_path), "--output", str(output)]) == 0
    markdown = output.read_text(encoding="utf-8")
    assert "Sample session" in markdown
    assert "Arrival" in markdown
    picture = tmp_path / "media" / "placeholder.png"
    assert picture.is_file(), "expected the original picture path next to the Markdown"
    assert picture.stat().st_size > 0
    assert "media/placeholder.png" in markdown
    assert not list((tmp_path / "media").glob("image*"))
