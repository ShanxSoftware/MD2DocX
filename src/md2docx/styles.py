"""Map Markdown constructs to Word style names. Fail if required styles are missing.

Custom styles JSON (``--styles``) creates or updates a closed set of paragraph
styles on the opened document. The template file on disk is never written.
"""

from __future__ import annotations

import json
import math
import re
from dataclasses import dataclass
from pathlib import Path

from docx.document import Document as DocumentObject
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, RGBColor, Twips

from md2docx import CliError, ConvertError

REQUIRED_STYLES = ("Heading 1", "Heading 2", "Heading 3", "Normal")

HEADING_STYLES = {1: "Heading 1", 2: "Heading 2", 3: "Heading 3"}
OPTIONAL_QUOTE = "Quote"
OPTIONAL_CAPTION = "Caption"
OPTIONAL_CODE = "Code"
OPTIONAL_TABLE = "Table Grid"

PLACEHOLDER_FOOTERS = {
    "psychoedu": "Psychoeducation",
    "academic": "Academic",
    "ministerial": "Ministerial",
}


def style_exists(document: DocumentObject, name: str) -> bool:
    return any(style.name == name for style in document.styles)


def require_styles(document: DocumentObject, *, after_styles: bool = False) -> None:
    missing = [name for name in REQUIRED_STYLES if not style_exists(document, name)]
    if not missing:
        return
    names = ", ".join(missing)
    if after_styles:
        raise ConvertError(
            f"Required Word style(s) missing after applying --styles: {names}. "
            "Define them in the styles file, or keep them in the template. "
            "Heading 1, Heading 2, Heading 3, and Normal are required."
        )
    raise ConvertError(
        f"Template is missing required Word style(s): {names}. "
        "Do not convert until Heading 1, Heading 2, Heading 3, and Normal exist."
    )


def heading_style(level: int) -> str:
    try:
        return HEADING_STYLES[level]
    except KeyError as exc:
        raise ConvertError(
            f"Headings deeper than ### are not supported (found heading level {level})."
        ) from exc


def quote_style_name(document: DocumentObject) -> tuple[str, bool]:
    """Return (style name, missing). Missing Quote falls back to Normal."""
    if style_exists(document, OPTIONAL_QUOTE):
        return OPTIONAL_QUOTE, False
    return "Normal", True


def caption_style_name(document: DocumentObject) -> str | None:
    if style_exists(document, OPTIONAL_CAPTION):
        return OPTIONAL_CAPTION
    return None


def code_style_name(document: DocumentObject) -> str | None:
    if style_exists(document, OPTIONAL_CODE):
        return OPTIONAL_CODE
    return None


def table_style_name(document: DocumentObject) -> str | None:
    if style_exists(document, OPTIONAL_TABLE):
        return OPTIONAL_TABLE
    return None


def ensure_paragraph_style(
    document: DocumentObject,
    name: str,
    *,
    italic: bool = False,
    size_pt: float | None = None,
    space_before: int | None = None,
    space_after: int | None = None,
) -> None:
    if style_exists(document, name):
        return
    style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = document.styles["Normal"]
    if italic:
        style.font.italic = True
    if size_pt is not None:
        style.font.size = Pt(size_pt)
    if space_before is not None:
        style.paragraph_format.space_before = Twips(space_before)
    if space_after is not None:
        style.paragraph_format.space_after = Twips(space_after)


def build_placeholder_document(footer_text: str):
    """Minimal valid template: required styles plus Quote and Caption, branded footer."""
    from docx import Document

    document = Document()
    ensure_paragraph_style(document, "Quote", italic=True, space_before=120, space_after=120)
    ensure_paragraph_style(document, "Caption", italic=True, size_pt=10, space_before=60, space_after=120)
    require_styles(document)

    heading1 = document.styles["Heading 1"]
    heading1.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    if not document.paragraphs:
        document.add_paragraph()
    footer = document.sections[0].footer
    footer.is_linked_to_previous = False
    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    paragraph.text = footer_text
    return document


def _set_run_font(run, name: str) -> None:
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:cs"), name)


def apply_monospace(run) -> None:
    _set_run_font(run, "Courier New")


_STYLE_ORDER = (
    "Normal",
    "Heading 1",
    "Heading 2",
    "Heading 3",
    OPTIONAL_QUOTE,
    OPTIONAL_CAPTION,
    OPTIONAL_CODE,
)
_STYLE_NAMES = set(_STYLE_ORDER)
_HEADING_OUTLINE = {"Heading 1": 0, "Heading 2": 1, "Heading 3": 2}
_PROPERTIES = {
    "font",
    "font_name",
    "size_pt",
    "bold",
    "italic",
    "colour",
    "color",
    "space_before_pt",
    "space_after_pt",
    "line_spacing",
}
_PROPERTY_HELP = (
    "font (or font_name), size_pt, bold, italic, colour (or color), "
    "space_before_pt, space_after_pt, line_spacing"
)
_MAX_SIZE_PT = 1638.0
_MAX_SPACE_PT = 1584.0
_MAX_LINE_MULTIPLE = 132.0
_HEX_COLOUR = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_THEME_FONT_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme")


@dataclass(frozen=True)
class _ParagraphStyleSpec:
    font: str | None = None
    size_pt: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    colour: str | None = None
    space_before_pt: float | None = None
    space_after_pt: float | None = None
    line_spacing: float | None = None


def load_styles_file(path: Path) -> dict[str, _ParagraphStyleSpec]:
    """Read a paragraph-style JSON file. Schema errors are CLI errors (exit 2).

    ``line_spacing`` is a multiple of single spacing (1 single, 2 double),
    stored as Word automatic line spacing. It is a line multiple, so 14 means
    fourteen lines; point size belongs in ``size_pt``.
    """
    try:
        raw_text = path.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise CliError(f"Cannot read styles file {path}: {exc}") from exc
    try:
        payload = json.loads(raw_text)
    except json.JSONDecodeError as exc:
        raise CliError(f"Invalid JSON in {path}: {exc.msg}") from exc
    if not isinstance(payload, dict):
        raise CliError(
            f'Styles file {path} must be a JSON object with a "styles" object.'
        )
    extra = [key for key in payload if key != "styles"]
    if extra:
        raise CliError(
            f"Unknown property {extra[0]!r} in styles file {path}. "
            'The only top-level property is "styles".'
        )
    styles = payload.get("styles")
    if not isinstance(styles, dict):
        raise CliError(
            f'Styles file {path} must contain a "styles" object of paragraph style names.'
        )
    parsed: dict[str, _ParagraphStyleSpec] = {}
    for name, body in styles.items():
        if name not in _STYLE_NAMES:
            allowed = ", ".join(_STYLE_ORDER)
            raise CliError(
                f"Unknown style {name!r} in {path}. "
                f"Allowed paragraph styles: {allowed}."
            )
        parsed[name] = _parse_style(name, body, path)
    return parsed


def apply_paragraph_styles(
    document: DocumentObject,
    styles: dict[str, _ParagraphStyleSpec],
) -> None:
    """Create or update named paragraph styles. Other style settings stay put."""
    for name in _STYLE_ORDER:
        spec = styles.get(name)
        if spec is None:
            continue
        _apply_paragraph_style(document, name, spec)


def _parse_style(name: str, body, path: Path) -> _ParagraphStyleSpec:
    if not isinstance(body, dict):
        raise CliError(f"Style {name!r} in {path} must be an object of properties.")
    unknown = [key for key in body if key not in _PROPERTIES]
    if unknown:
        raise CliError(
            f"Unknown property {unknown[0]!r} on style {name!r} in {path}. "
            f"Allowed properties: {_PROPERTY_HELP}."
        )
    if "font" in body and "font_name" in body:
        raise CliError(
            f'Style {name!r} in {path} uses both "font" and "font_name". Use "font".'
        )
    if "colour" in body and "color" in body:
        raise CliError(
            f'Style {name!r} in {path} uses both "colour" and "color". Use "colour".'
        )
    font_key = "font" if "font" in body else "font_name" if "font_name" in body else None
    colour_key = "colour" if "colour" in body else "color" if "color" in body else None
    return _ParagraphStyleSpec(
        font=_as_font(body[font_key], name, path) if font_key else None,
        size_pt=_as_size(body["size_pt"], name, path) if "size_pt" in body else None,
        bold=_as_bool(body["bold"], "bold", name, path) if "bold" in body else None,
        italic=_as_bool(body["italic"], "italic", name, path) if "italic" in body else None,
        colour=_as_colour(body[colour_key], colour_key, name, path) if colour_key else None,
        space_before_pt=(
            _as_space(body["space_before_pt"], "space_before_pt", name, path)
            if "space_before_pt" in body
            else None
        ),
        space_after_pt=(
            _as_space(body["space_after_pt"], "space_after_pt", name, path)
            if "space_after_pt" in body
            else None
        ),
        line_spacing=(
            _as_line_spacing(body["line_spacing"], name, path)
            if "line_spacing" in body
            else None
        ),
    )


def _as_font(value, name: str, path: Path) -> str:
    if not isinstance(value, str) or not value.strip():
        raise CliError(
            f'Property "font" on style {name!r} in {path} must be a font name.'
        )
    font = value.strip()
    if len(font) > 255 or any(ord(char) < 32 for char in font):
        raise CliError(
            f'Property "font" on style {name!r} in {path} must be a font name.'
        )
    return font


def _as_bool(value, prop: str, name: str, path: Path) -> bool:
    if not isinstance(value, bool):
        raise CliError(
            f"Property {prop!r} on style {name!r} in {path} must be true or false."
        )
    return value


def _as_number(value, prop: str, name: str, path: Path) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise CliError(f"Property {prop!r} on style {name!r} in {path} must be a number.")
    number = float(value)
    if not math.isfinite(number):
        raise CliError(f"Property {prop!r} on style {name!r} in {path} must be a number.")
    return number


def _as_size(value, name: str, path: Path) -> float:
    number = _as_number(value, "size_pt", name, path)
    if number <= 0 or number > _MAX_SIZE_PT:
        raise CliError(
            f'Property "size_pt" on style {name!r} in {path} must be a number of '
            f"points greater than 0 and at most {_MAX_SIZE_PT:g}."
        )
    return number


def _as_space(value, prop: str, name: str, path: Path) -> float:
    number = _as_number(value, prop, name, path)
    if number < 0 or number > _MAX_SPACE_PT:
        raise CliError(
            f"Property {prop!r} on style {name!r} in {path} must be a number of "
            f"points from 0 to {_MAX_SPACE_PT:g}."
        )
    return number


def _as_line_spacing(value, name: str, path: Path) -> float:
    number = _as_number(value, "line_spacing", name, path)
    if number <= 0 or number > _MAX_LINE_MULTIPLE:
        raise CliError(
            f'Property "line_spacing" on style {name!r} in {path} must be a '
            f"number greater than 0 and at most {_MAX_LINE_MULTIPLE:g}. "
            "It is a multiple of single spacing (1 is single, 1.15 is the usual "
            "body spacing, 2 is double). Point size belongs in size_pt."
        )
    return number


def _as_colour(value, prop: str, name: str, path: Path) -> str:
    if not isinstance(value, str):
        match = None
    else:
        match = _HEX_COLOUR.fullmatch(value.strip())
    if match is None:
        raise CliError(
            f"Property {prop!r} on style {name!r} in {path} must be a hex colour "
            "such as #1F4E79."
        )
    return match.group(1).upper()


def _apply_paragraph_style(
    document: DocumentObject,
    name: str,
    spec: _ParagraphStyleSpec,
) -> None:
    style = _paragraph_style(document, name)
    if spec.font is not None:
        _set_style_font_name(style, spec.font)
    if spec.size_pt is not None:
        _set_style_size(style, spec.size_pt)
    if spec.bold is not None:
        style.font.bold = spec.bold
        style.font.cs_bold = spec.bold
    if spec.italic is not None:
        style.font.italic = spec.italic
        style.font.cs_italic = spec.italic
    if spec.colour is not None:
        style.font.color.rgb = RGBColor.from_string(spec.colour)
    paragraph_format = style.paragraph_format
    if spec.space_before_pt is not None:
        paragraph_format.space_before = Pt(spec.space_before_pt)
    if spec.space_after_pt is not None:
        paragraph_format.space_after = Pt(spec.space_after_pt)
    if spec.line_spacing is not None:
        paragraph_format.line_spacing = spec.line_spacing


def _paragraph_style(document: DocumentObject, name: str):
    if style_exists(document, name):
        style = document.styles[name]
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            raise ConvertError(
                f"Style {name!r} exists in the template but is not a paragraph style. "
                "Custom styles JSON only creates or updates paragraph styles."
            )
        return style
    try:
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    except ValueError as exc:
        raise ConvertError(f"Cannot create paragraph style {name!r}: {exc}") from exc
    if name != "Normal" and style_exists(document, "Normal"):
        style.base_style = document.styles["Normal"]
    outline = _HEADING_OUTLINE.get(name)
    if outline is not None:
        style.element.get_or_add_pPr().get_or_add_outlineLvl().val = outline
    return style


def _set_style_font_name(style, name: str) -> None:
    style.font.name = name
    r_pr = style.element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    for attr in _THEME_FONT_ATTRS:
        r_fonts.attrib.pop(qn(attr), None)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), name)


def _set_style_size(style, size_pt: float) -> None:
    style.font.size = Pt(size_pt)
    r_pr = style.element.get_or_add_rPr()
    size = r_pr.find(qn("w:sz"))
    if size is None:
        return
    half_points = size.get(qn("w:val"))
    if not half_points:
        return
    size_cs = r_pr.find(qn("w:szCs"))
    if size_cs is None:
        size_cs = OxmlElement("w:szCs")
        size.addnext(size_cs)
    size_cs.set(qn("w:val"), half_points)
