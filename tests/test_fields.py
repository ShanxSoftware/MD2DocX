"""JSON field fill: content controls and {{TOKEN}} fallback."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

from md2docx.cli import main
from md2docx.styles import build_placeholder_document
from tests.conftest import add_body_token, add_sdt_block, save_placeholder


def _xml(path: Path) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("word/document.xml").decode("utf-8")


def test_sdt_title_filled_from_json(tmp_path: Path) -> None:
    document = build_placeholder_document("Academic")
    add_sdt_block(document, tag="title", alias="Title", placeholder="Click here")
    add_body_token(document)
    template = tmp_path / "cover.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("## Body heading\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"title": "Session 3 — Avoidance", "extra": "ignored"}), encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(output),
            "--data",
            str(data),
        ]
    )
    assert code == 0
    xml = _xml(output)
    assert "Session 3 — Avoidance" in xml
    assert "Body heading" in xml
    assert "Click here" not in xml


def test_missing_json_key_exits_1(tmp_path: Path, capsys) -> None:
    document = build_placeholder_document("Academic")
    add_sdt_block(document, tag="title", alias="Title")
    add_body_token(document)
    template = tmp_path / "cover.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"author": "Example Author"}), encoding="utf-8")
    output = tmp_path / "out.docx"
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(output),
            "--data",
            str(data),
        ]
    )
    assert code == 1
    err = capsys.readouterr().err
    assert "title" in err
    assert not output.exists()


def test_omitted_data_with_fields_exits_1(tmp_path: Path, capsys) -> None:
    document = build_placeholder_document("Academic")
    add_sdt_block(document, tag="title", alias="Title")
    add_body_token(document)
    template = tmp_path / "cover.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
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
    assert "--data" in err
    assert "title" in err


def test_token_fallback_fill(tmp_path: Path) -> None:
    document = build_placeholder_document("Academic")
    document.paragraphs[0].text = "{{TITLE}}"
    add_body_token(document)
    template = tmp_path / "tokens.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("Hello.\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"TITLE": "Token Title"}), encoding="utf-8")
    output = tmp_path / "out.docx"
    assert (
        main(
            [
                "--template",
                str(template),
                "--input",
                str(md),
                "--output",
                str(output),
                "--data",
                str(data),
            ]
        )
        == 0
    )
    xml = _xml(output)
    assert "Token Title" in xml
    assert "{{TITLE}}" not in xml
    assert "Hello." in xml


def test_invalid_json_exit_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text("{not json", encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(tmp_path / "out.docx"),
            "--data",
            str(data),
        ]
    )
    assert code == 2
    assert "Invalid JSON" in capsys.readouterr().err


def test_nested_json_exit_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    md = tmp_path / "in.md"
    md.write_text("# Hi\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"title": {"nested": True}}), encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(md),
            "--output",
            str(tmp_path / "out.docx"),
            "--data",
            str(data),
        ]
    )
    assert code == 2
    assert "nested" in capsys.readouterr().err.lower()


def test_header_token_is_filled(tmp_path: Path) -> None:
    document = build_placeholder_document("Ministerial")
    header = document.sections[0].header
    header.paragraphs[0].text = "{{AUTHOR}}"
    add_body_token(document)
    template = tmp_path / "hdr.dotx"
    document.save(str(template))
    md = tmp_path / "in.md"
    md.write_text("Body.\n", encoding="utf-8")
    data = tmp_path / "data.json"
    data.write_text(json.dumps({"AUTHOR": "Example Author"}), encoding="utf-8")
    output = tmp_path / "out.docx"
    assert (
        main(
            [
                "--template",
                str(template),
                "--input",
                str(md),
                "--output",
                str(output),
                "--data",
                str(data),
            ]
        )
        == 0
    )
    with zipfile.ZipFile(output) as archive:
        header_parts = [name for name in archive.namelist() if "header" in name]
        assert header_parts
        blob = b"".join(archive.read(name) for name in header_parts).decode("utf-8")
    assert "Example Author" in blob
    assert "{{AUTHOR}}" not in blob
