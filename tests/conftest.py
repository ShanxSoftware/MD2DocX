"""Shared helpers for building throwaway templates and Markdown files."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

from md2docx.styles import build_placeholder_document

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def repo_root() -> Path:
    return ROOT


def save_placeholder(path: Path, footer: str = "Psychoeducation") -> Path:
    document = build_placeholder_document(footer)
    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(path))
    return path


def add_sdt_block(document: Document, tag: str, alias: str, placeholder: str = "placeholder") -> None:
    """Inject a plain-text content control. python-docx has no SDT API."""
    xml = (
        f'<w:sdt xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:sdtPr>"
        f'<w:alias w:val="{alias}"/>'
        f'<w:tag w:val="{tag}"/>'
        f"<w:text/>"
        f"</w:sdtPr>"
        f"<w:sdtContent>"
        f"<w:p><w:r><w:t>{placeholder}</w:t></w:r></w:p>"
        f"</w:sdtContent>"
        f"</w:sdt>"
    )
    sdt = parse_xml(xml)
    body = document.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is not None:
        sect.addprevious(sdt)
    else:
        body.append(sdt)


def add_body_token(document: Document) -> None:
    document.add_paragraph("{{BODY}}")


def write_commented_docx(path: Path) -> Path:
    """Small .docx with two comments on different paragraphs (python-docx 1.2)."""
    document = Document()
    first = document.add_paragraph("Arrival activity needs a calmer start.")
    second = document.add_paragraph("Practice the breathing sequence twice.")
    first_comment = document.add_comment(
        first.runs,
        text="Soften the arrival script.",
        author="Example Reviewer",
        initials="ER",
    )
    first_comment._comment_elm.date = datetime(2026, 9, 20, 12, 0, 0, tzinfo=timezone.utc)
    second_comment = document.add_comment(
        second.runs,
        text="Add a second pause after the exhale.",
        author="Example Reviewer",
        initials="ER",
    )
    second_comment._comment_elm.date = datetime(2026, 9, 20, 12, 30, 0, tzinfo=timezone.utc)
    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(path))
    return path
