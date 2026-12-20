"""Open a .docx, write Markdown and comments JSON. Save only at the end."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document

from docx2md import ConvertError
from docx2md.comments import extract_comments
from docx2md.markdown import render_markdown


def convert(
    *,
    input_docx: Path,
    output_md: Path,
    comments_path: Path,
) -> tuple[Path, Path]:
    try:
        document = Document(str(input_docx))
    except Exception as exc:
        raise ConvertError(f"Cannot open {input_docx}: {exc}") from exc

    markdown, media = render_markdown(document)
    payload = extract_comments(document, source=input_docx)

    output_md.parent.mkdir(parents=True, exist_ok=True)
    comments_path.parent.mkdir(parents=True, exist_ok=True)
    _write_media(output_md, media)
    output_md.write_text(markdown, encoding="utf-8")
    comments_path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return output_md, comments_path


def _write_media(output_md: Path, media: list[tuple[str, bytes]]) -> None:
    """Write picture bytes next to the Markdown. Refuse paths that leave that folder."""
    root = output_md.parent.resolve()
    for name, blob in media:
        relative = Path(name)
        if relative.is_absolute() or ".." in relative.parts:
            raise ConvertError(f"Refusing to write image outside the output folder: {name}")
        dest = (output_md.parent / relative).resolve()
        if dest != root and root not in dest.parents:
            raise ConvertError(f"Refusing to write image outside the output folder: {name}")
        dest.parent.mkdir(parents=True, exist_ok=True)
        if dest.exists() and dest.read_bytes() != blob:
            raise ConvertError(f"Image path already has different bytes: {name}")
        dest.write_bytes(blob)
