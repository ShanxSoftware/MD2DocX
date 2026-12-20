"""Resolve relative image paths and insert pictures. No network fetches."""

from __future__ import annotations

from pathlib import Path

from docx.oxml.ns import qn
from docx.shared import Emu, Length

from md2docx import ConvertError

RASTER_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}
VECTOR_SUFFIXES = {".svg"}
ALLOWED_SUFFIXES = RASTER_SUFFIXES | VECTOR_SUFFIXES


def is_remote_src(src: str) -> bool:
    lowered = src.strip().lower()
    return lowered.startswith(("http://", "https://", "ftp://", "//"))


def resolve_image(src: str, markdown_path: Path) -> Path:
    """Resolve `src` against the Markdown file. Remote URLs are a hard error."""
    src = src.strip()
    if not src:
        raise ConvertError("Image is missing a path.")
    if is_remote_src(src):
        raise ConvertError(
            f"Remote image URLs are not fetched: {src}"
        )
    path = Path(src)
    if path.is_absolute():
        resolved = path
    else:
        resolved = (markdown_path.parent / path).resolve()
    if resolved.suffix.lower() not in ALLOWED_SUFFIXES:
        allowed = ", ".join(sorted(ALLOWED_SUFFIXES))
        raise ConvertError(
            f"Unsupported image type {resolved.suffix!r} ({resolved}). "
            f"Allowed: {allowed}. PNG is recommended."
        )
    if not resolved.is_file():
        raise ConvertError(f"Image not found: {resolved}")
    return resolved


def content_width(document, section=None) -> Length:
    """Page width minus left and right margins.

    Defaults to the first section. After a mid-document section break,
    pass the section that contains the picture or table.
    """
    if section is None:
        section = document.sections[0]
    return Emu(int(section.page_width) - int(section.left_margin) - int(section.right_margin))


def stored_image_src(src: str) -> str | None:
    """Relative path safe to store on the picture and write back later.

    Absolute paths and ``..`` are refused so docx2md cannot be sent outside
    the folder it was given. ``./`` is dropped, which makes ``./media/a.png``
    and ``media/a.png`` the same path.
    """
    text = src.strip().replace("\\", "/")
    if not text or is_remote_src(text) or len(text) > 255:
        return None
    if text.startswith("/") or (len(text) > 1 and text[1] == ":"):
        return None
    parts = [part for part in text.split("/") if part not in {"", "."}]
    if not parts or any(part == ".." for part in parts):
        return None
    suffix = Path(parts[-1]).suffix.lower()
    if suffix in VECTOR_SUFFIXES:
        parts[-1] = f"{Path(parts[-1]).stem}.png"
    elif suffix not in RASTER_SUFFIXES:
        return None
    return "/".join(parts)


def set_image_source(run, src: str) -> None:
    """Store the Markdown path on wp:docPr/@name when it is safe to write back."""
    stored = stored_image_src(src)
    if not stored:
        return
    drawing = run._element.find(qn("w:drawing"))
    if drawing is None:
        return
    for doc_pr in drawing.iter(qn("wp:docPr")):
        doc_pr.set("name", stored)


def set_alt_text(run, alt: str) -> None:
    if not alt:
        return
    drawing = run._element.find(qn("w:drawing"))
    if drawing is None:
        return
    for doc_pr in drawing.iter(qn("wp:docPr")):
        doc_pr.set("descr", alt)
        if not doc_pr.get("title"):
            doc_pr.set("title", alt)
    pic_ns = "{http://schemas.openxmlformats.org/drawingml/2006/picture}cNvPr"
    for nv in drawing.iter(pic_ns):
        nv.set("descr", alt)
        if not nv.get("name"):
            nv.set("name", alt)


