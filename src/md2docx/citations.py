"""Pandoc citekeys, Zotero Word fields, and the bibliography marker.

Cover-page tokens stay in ``fields.py``. This module only builds the
Zotero citation and bibliography fields.

Word field codes match the Zotero Word connector (native integration):

`` ADDIN ZOTERO_ITEM CSL_CITATION {json} ``
`` ADDIN ZOTERO_BIBL {json} CSL_BIBLIOGRAPHY ``

Document preferences are stored once, as the custom property ``ZOTERO_PREF``
(data-version 3 XML). The installed connector reads that single name.

The text between the field separator and the field end is a preview.
Better BibTeX's ``item.bibliography`` supplies the reference list when it
can. In-text locators are filled in here when the connector does not return
a cluster preview. Word Refresh replaces both from the embedded item data.
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlparse
from xml.sax.saxutils import escape

from lxml import etree

from md2docx import CliError, ConvertError
from md2docx.markdown import (
    BibliographyMarker,
    Block,
    BlockQuote,
    CodeBlock,
    Emphasis,
    Figure,
    Heading,
    Image,
    Inline,
    InlineCode,
    Link,
    ListBlock,
    Paragraph,
    Strong,
    Table,
    Text,
    plain_text,
)
from md2docx.zotero import Resolution, ResolvedItem

_SCHEMA = "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"
_STYLE_PREFIX = "http://www.zotero.org/styles/"
_FRONT_KEYS = frozenset(
    {"zotero", "bibliography_style", "zotero_library", "bibliography_locale"}
)
_TRUE = frozenset({"true", "yes", "on", "1"})
_FALSE = frozenset({"false", "no", "off", "0"})
_REFERENCES = frozenset({"references", "bibliography"})
_KEY_BODY = re.compile(r"@([A-Za-z0-9_][A-Za-z0-9_.:/\-]*)")
_LOCATOR = re.compile(
    r"^(?P<label>pages?|pp?\.?|chapters?|chaps?\.?|ch\.?|sections?|sec\.?|"
    r"paragraphs?|paras?\.?|volumes?|vols?\.?|figures?|figs?\.?|lines?|"
    r"notes?|n\.?|books?|bk\.?|columns?|cols?\.?|verses?|vv?\.?|parts?|"
    r"issues?|nos?\.?)\s+(?P<locator>\S+)(?P<rest>.*)$",
    re.IGNORECASE,
)
_LABELS = {
    "p": "page",
    "pp": "page",
    "page": "page",
    "pages": "page",
    "ch": "chapter",
    "chap": "chapter",
    "chaps": "chapter",
    "chapter": "chapter",
    "chapters": "chapter",
    "sec": "section",
    "section": "section",
    "sections": "section",
    "para": "paragraph",
    "paras": "paragraph",
    "paragraph": "paragraph",
    "paragraphs": "paragraph",
    "vol": "volume",
    "vols": "volume",
    "volume": "volume",
    "volumes": "volume",
    "fig": "figure",
    "figs": "figure",
    "figure": "figure",
    "figures": "figure",
    "line": "line",
    "lines": "line",
    "n": "note",
    "note": "note",
    "notes": "note",
    "bk": "book",
    "book": "book",
    "books": "book",
    "col": "column",
    "cols": "column",
    "column": "column",
    "columns": "column",
    "v": "verse",
    "vv": "verse",
    "verse": "verse",
    "verses": "verse",
    "part": "part",
    "parts": "part",
    "issue": "issue",
    "issues": "issue",
    "no": "issue",
    "nos": "issue",
}
_LABEL_WORDS = {
    "page": ("p.", "pp."),
    "chapter": ("chap.", "chap."),
    "section": ("sec.", "sec."),
    "paragraph": ("para.", "para."),
    "volume": ("vol.", "vol."),
    "figure": ("fig.", "fig."),
    "line": ("line", "lines"),
    "note": ("n.", "n."),
    "book": ("bk.", "bk."),
    "column": ("col.", "col."),
    "verse": ("v.", "vv."),
    "part": ("pt.", "pt."),
    "issue": ("no.", "no."),
}

_CUSTOM_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
_VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
_FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
_PROP_NAME = "ZOTERO_PREF"


@dataclass(frozen=True)
class CiteItem:
    key: str
    prefix: str = ""
    suffix: str = ""
    locator: str | None = None
    label: str | None = None
    suppress_author: bool = False


@dataclass(frozen=True)
class Citation:
    """One pandoc cluster. ``author_in_text`` is a bare ``@key`` (not ``[@key]``)."""

    items: tuple[CiteItem, ...]
    author_in_text: bool = False


@dataclass(frozen=True)
class ZoteroOptions:
    enabled: bool
    style_id: str
    library: str | None
    locale: str
    locale_set: bool
    bibliography: bool
    origin: str
    citations_path: Path | None = None


@dataclass
class CitationSession:
    """Field codes for one document. Citation ids are ``md000001`` and up."""

    resolution: Resolution
    style_id: str
    locale: str
    key_order: list[str]
    has_bibliography: bool
    anchor_id: int | None = None
    anchor_end: bool = False
    _n: int = 0

    def citation_instr(self, citation: Citation) -> str:
        display = self.citation_display(citation)
        payload = {
            "citationID": self._next_id(),
            "properties": {
                "formattedCitation": display,
                "plainCitation": display,
                "noteIndex": 0,
            },
            "citationItems": [self._citation_item(cite) for cite in citation.items],
            "schema": _SCHEMA,
        }
        raw = json.dumps(payload, separators=(",", ":"), ensure_ascii=True)
        return f" ADDIN ZOTERO_ITEM CSL_CITATION {raw} "

    def citation_display(self, citation: Citation) -> str:
        return _preview(citation, self.resolution.items)

    def bibliography_instr(self) -> str:
        payload = {"uncited": [], "omitted": [], "custom": []}
        raw = json.dumps(payload, separators=(",", ":"), ensure_ascii=True)
        return f" ADDIN ZOTERO_BIBL {raw} CSL_BIBLIOGRAPHY "

    def bibliography_display(self) -> str:
        if self.resolution.bibliography_text:
            return self.resolution.bibliography_text
        lines: list[str] = []
        for key in self.key_order:
            item = self.resolution.items.get(key)
            if item is None:
                continue
            lines.append(item.bibliography or plain_reference(item))
        return "\n".join(lines)

    def document_xml(self) -> str:
        flag = "1" if self.has_bibliography else "0"
        return (
            '<data data-version="3" zotero-version="10.0">'
            '<session id="md2docx01"/>'
            f'<style id="{escape(self.style_id)}" locale="{escape(self.locale)}" '
            f'hasBibliography="{flag}" bibliographyStyleHasBeenSet="0"/>'
            "<prefs>"
            '<pref name="fieldType" value="Field"/>'
            '<pref name="automaticJournalAbbreviations" value="true"/>'
            "</prefs>"
            "</data>"
        )

    def _next_id(self) -> str:
        self._n += 1
        return f"md{self._n:06d}"

    def _citation_item(self, cite: CiteItem) -> dict:
        resolved = self.resolution.items.get(cite.key)
        if resolved is None:
            raise ConvertError(f"Unresolved citation key: {cite.key}.")
        entry: dict = {
            "id": resolved.item_id,
            "uris": list(resolved.uris),
            "itemData": resolved.item_data,
        }
        if cite.locator:
            entry["locator"] = cite.locator
        if cite.label:
            entry["label"] = cite.label
        if cite.suppress_author:
            entry["suppress-author"] = True
        if cite.prefix:
            entry["prefix"] = cite.prefix
        if cite.suffix:
            entry["suffix"] = cite.suffix
        return entry


def split_front_matter(source: str) -> tuple[dict[str, str], str]:
    """Strip a leading YAML block only when it has a known Zotero key.

    A leading thematic break (``---`` with no Zotero keys) is left as it is.
    """
    if not source.startswith("---"):
        return {}, source
    lines = source.splitlines(keepends=True)
    if not lines or lines[0].strip() != "---":
        return {}, source
    end = None
    for index in range(1, len(lines)):
        if lines[index].strip() == "---":
            end = index
            break
    if end is None:
        return {}, source
    mapping: dict[str, str] = {}
    for line in lines[1:end]:
        if not line.strip():
            continue
        if ":" not in line:
            return {}, source
        key, value = line.split(":", 1)
        key = key.strip()
        if not key or not re.fullmatch(r"[A-Za-z0-9_]+", key):
            return {}, source
        mapping[key] = value.strip().strip('"').strip("'")
    if not mapping or not (set(mapping) & _FRONT_KEYS):
        return {}, source
    unknown = sorted(set(mapping) - _FRONT_KEYS)
    if unknown:
        raise CliError(f"Unknown front-matter key: {unknown[0]}.")
    rest = "".join(lines[end + 1 :])
    if rest.startswith("\n"):
        rest = rest[1:]
    return mapping, rest


def resolve_options(
    front: dict[str, str],
    *,
    zotero: bool,
    bibliography_style: str | None,
    zotero_library: str | None,
    bibliography_locale: str | None,
    bibliography: bool,
    zotero_url: str | None,
    citations_path: Path | None = None,
) -> ZoteroOptions:
    enabled = bool(zotero) or _front_flag(front.get("zotero"))
    if citations_path is not None and enabled:
        raise CliError(
            "Do not combine --citations with --zotero or front matter zotero: true. "
            "The citation file does not contact Zotero."
        )
    if citations_path is not None and (zotero_library is not None or zotero_url is not None):
        raise CliError(
            "--zotero-library and --zotero-url apply to a live --zotero convert, "
            "not to --citations."
        )
    file_mode = citations_path is not None
    extras: list[str] = []
    if bibliography_style is not None:
        extras.append("--bibliography-style")
    if zotero_library is not None:
        extras.append("--zotero-library")
    if bibliography_locale is not None:
        extras.append("--bibliography-locale")
    if bibliography:
        extras.append("--bibliography")
    if zotero_url is not None:
        extras.append("--zotero-url")
    if extras and not enabled and not file_mode:
        raise CliError(
            "Citation options require --zotero, --citations, or front matter zotero: true ("
            + ", ".join(extras)
            + ")."
        )
    style_token = bibliography_style if bibliography_style is not None else front.get(
        "bibliography_style"
    )
    if style_token is not None and not str(style_token).strip():
        raise CliError("--bibliography-style must not be empty.")
    library = zotero_library if zotero_library is not None else front.get("zotero_library")
    if library is not None and not str(library).strip():
        raise CliError("--zotero-library must not be empty.")
    locale_token = (
        bibliography_locale
        if bibliography_locale is not None
        else front.get("bibliography_locale")
    )
    if locale_token is not None and not str(locale_token).strip():
        raise CliError("--bibliography-locale must not be empty.")
    if file_mode:
        return ZoteroOptions(
            enabled=True,
            style_id=normalise_style(style_token or "apa"),
            library=None,
            locale=(locale_token or "en-US").strip(),
            locale_set=locale_token is not None,
            bibliography=bool(bibliography),
            origin="",
            citations_path=citations_path,
        )
    if not enabled:
        return ZoteroOptions(
            enabled=False,
            style_id=normalise_style(style_token or "apa"),
            library=None,
            locale="en-US",
            locale_set=False,
            bibliography=False,
            origin="",
        )
    if library is None:
        library = os.environ.get("MD2DOCX_ZOTERO_LIBRARY") or None
    if library is not None:
        library = library.strip() or None
    origin = zotero_url or os.environ.get("MD2DOCX_ZOTERO_URL") or "http://127.0.0.1:23119"
    return ZoteroOptions(
        enabled=True,
        style_id=normalise_style(style_token or "apa"),
        library=library,
        locale=(locale_token or "en-US").strip(),
        locale_set=locale_token is not None,
        bibliography=bool(bibliography),
        origin=local_origin(origin),
    )


def normalise_style(token: str) -> str:
    """``apa``, ``apa.csl``, or a full style URI → ``http://www.zotero.org/styles/apa``."""
    text = token.strip()
    if text.startswith(("http://", "https://")):
        if " " in text:
            raise CliError(f"Bibliography style is not a style id: {token}.")
        return text
    name = text.replace("\\", "/").split("/")[-1]
    if name.lower().endswith(".csl"):
        name = name[:-4]
    name = name.strip().lower()
    if not name or not re.fullmatch(r"[a-z0-9][a-z0-9._\-]*", name):
        raise CliError(f"Bibliography style is not a style id: {token}.")
    return _STYLE_PREFIX + name


def local_origin(url: str) -> str:
    """Accept only a loopback Zotero origin, with no user, query, or path."""
    text = url.strip()
    parsed = urlparse(text)
    host = (parsed.hostname or "").lower()
    if parsed.scheme not in {"http", "https"} or host not in {"127.0.0.1", "localhost", "::1"}:
        raise CliError(
            "--zotero-url must be a local Zotero address "
            "(http://127.0.0.1:23119, localhost, or ::1)."
        )
    if parsed.username or parsed.password:
        raise CliError("--zotero-url must not include a username or password.")
    if parsed.query or parsed.fragment or parsed.path not in {"", "/"}:
        raise CliError(
            "--zotero-url must be the Zotero origin only, for example http://127.0.0.1:23119."
        )
    return text.rstrip("/")


def collect_citations(blocks: list[Block]) -> list[Citation]:
    """Every cite cluster in prose, in document order. Code is skipped."""
    found: list[Citation] = []

    def walk_inlines(inlines: tuple[Inline, ...] | list[Inline]) -> None:
        for node in inlines:
            if isinstance(node, Text):
                for piece in split_citation_text(node.text):
                    if isinstance(piece, Citation):
                        found.append(piece)
            elif isinstance(node, (Strong, Emphasis)):
                walk_inlines(node.children)
            elif isinstance(node, Link):
                walk_inlines(node.children)

    def walk(items: list[Block] | tuple[Block, ...]) -> None:
        for block in items:
            if isinstance(block, (Paragraph, Heading)):
                walk_inlines(block.inlines)
            elif isinstance(block, Figure):
                for piece in split_citation_text(block.title):
                    if isinstance(piece, Citation):
                        found.append(piece)
            elif isinstance(block, Image) and block.alt:
                for piece in split_citation_text(block.alt):
                    if isinstance(piece, Citation):
                        found.append(piece)
            elif isinstance(block, ListBlock):
                for item in block.items:
                    walk(item.blocks)
            elif isinstance(block, BlockQuote):
                walk(block.blocks)
            elif isinstance(block, Table):
                rows = (block.header, *block.rows) if block.header else block.rows
                for row in rows:
                    for cell in row:
                        walk_inlines(cell)
            elif isinstance(block, CodeBlock):
                continue

    walk(blocks)
    return found


def citation_keys(citations: list[Citation]) -> list[str]:
    keys: list[str] = []
    for citation in citations:
        for item in citation.items:
            if item.key not in keys:
                keys.append(item.key)
    return keys


def split_citation_text(text: str) -> list[str | Citation]:
    """Split prose into literal pieces and citation clusters.

    An unclosed ``[@`` is an error. A bare ``@citekey`` (not an email) is an
    author-in-text citation. Code callers should not use this.
    """
    pieces: list[str | Citation] = []
    buffer: list[str] = []

    def flush() -> None:
        if buffer:
            pieces.append("".join(buffer))
            buffer.clear()

    index = 0
    length = len(text)
    while index < length:
        char = text[index]
        if char == "[":
            close = text.find("]", index + 1)
            if close == -1:
                if "@" in text[index:]:
                    raise ConvertError(
                        "Unclosed citation. Write pandoc cites as [@citekey]."
                    )
                buffer.append(text[index:])
                break
            inner = text[index + 1 : close]
            if "@" in inner:
                flush()
                pieces.append(parse_bracket(inner))
                index = close + 1
                continue
            buffer.append(text[index : close + 1])
            index = close + 1
            continue
        if char == "@" and _bare_at(text, index):
            match = _KEY_BODY.match(text, index)
            if match is None:
                raise ConvertError(
                    "Citation is missing a citekey. Write pandoc cites as [@citekey]."
                )
            key, end = _trim_key(match.group(1), match.end())
            flush()
            pieces.append(
                Citation(
                    items=(CiteItem(key=key),),
                    author_in_text=True,
                )
            )
            index = end
            continue
        if (
            char == "-"
            and index + 1 < length
            and text[index + 1] == "@"
            and _bare_at(text, index)
        ):
            match = _KEY_BODY.match(text, index + 1)
            if match is None:
                raise ConvertError(
                    "Citation is missing a citekey. Write pandoc cites as [-@citekey]."
                )
            key, end = _trim_key(match.group(1), match.end())
            flush()
            pieces.append(
                Citation(
                    items=(CiteItem(key=key, suppress_author=True),),
                    author_in_text=True,
                )
            )
            index = end
            continue
        buffer.append(char)
        index += 1
    flush()
    return pieces


def parse_bracket(inner: str) -> Citation:
    """Parse the inside of ``[@...]`` (the brackets are already removed)."""
    if inner.count("@") == 0:
        raise ConvertError(f"Citation is missing a citekey: [{inner}].")
    segments = [segment.strip() for segment in inner.split(";")]
    items: list[CiteItem] = []
    for segment in segments:
        if not segment:
            raise ConvertError(f"Empty citation in [{inner}].")
        if segment.count("@") > 1:
            raise ConvertError(
                "Separate cites with a semicolon: [@a; @b]. "
                f"Found [{inner}]."
            )
        items.append(_parse_segment(segment, inner))
    return Citation(items=tuple(items), author_in_text=False)


def plan_bibliography(blocks: list[Block], *, enabled: bool, force: bool) -> tuple[int | None, bool]:
    """Return ``(anchor block id, at_end)``.

    One of ``<!-- bibliography -->`` or a References / Bibliography heading.
    A second marker is an error. ``force`` appends a field when nothing marks one.
    """
    if not enabled:
        return None, False
    markers: list[tuple[str, Block]] = []

    def walk(items: list[Block] | tuple[Block, ...]) -> None:
        for block in items:
            if isinstance(block, BibliographyMarker):
                markers.append(("comment", block))
            elif isinstance(block, Heading) and _is_references(block):
                markers.append(("heading", block))
            elif isinstance(block, ListBlock):
                for item in block.items:
                    walk(item.blocks)
            elif isinstance(block, BlockQuote):
                walk(block.blocks)

    walk(blocks)
    if len(markers) > 1:
        raise ConvertError(
            "Only one bibliography marker is allowed. Use either <!-- bibliography --> "
            "or a References heading, not both."
        )
    if len(markers) == 1:
        return id(markers[0][1]), False
    if force:
        return None, True
    return None, False


def write_zotero_pref(document, value: str) -> None:
    """Store document data in one custom property named ``ZOTERO_PREF``.

    The native Word connector reads that name. Numbered ``ZOTERO_PREF_1``
    chunks belong to the Office JS add-in and are not written here: a reader
    that concatenated both would see the XML twice.
    """
    from docx.opc.constants import CONTENT_TYPE as CT
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    package = document.part.package
    try:
        part = package.part_related_by(RT.CUSTOM_PROPERTIES)
    except KeyError:
        part = None
    if part is None:
        blob = _new_custom_xml(value)
        created = Part(
            PackURI("/docProps/custom.xml"),
            CT.OFC_CUSTOM_PROPERTIES,
            blob,
            package,
        )
        package.relate_to(created, RT.CUSTOM_PROPERTIES)
        return
    part._blob = _upsert_custom_xml(part.blob, value)


def plain_reference(item: ResolvedItem) -> str:
    """Display line used only when Zotero did not format the bibliography.

    Word Refresh replaces it from the embedded item. This is not a CSL style.
    """
    data = item.item_data
    who = _names(data.get("author") or data.get("editor") or [])
    year = _year(data)
    title = str(data.get("title") or item.key)
    bits = [part for part in (who, f"({year})." if year else None, f"{title}.") if part]
    line = " ".join(bits)
    container = data.get("container-title")
    if container:
        line = f"{line} {container}."
    return line


def _front_flag(value: str | None) -> bool:
    if value is None:
        return False
    token = value.strip().lower()
    if token in _TRUE:
        return True
    if token in _FALSE:
        return False
    raise CliError(
        "Front matter zotero must be true or false "
        "(true, yes, on, 1, or false, no, off, 0)."
    )


def _bare_at(text: str, index: int) -> bool:
    if index == 0:
        return True
    previous = text[index - 1]
    if previous == "\\":
        return False
    return not (previous.isalnum() or previous == "_")


def _trim_key(raw: str, end: int) -> tuple[str, int]:
    key = raw
    while key.endswith("."):
        key = key[:-1]
        end -= 1
    if not key:
        raise ConvertError("Citation is missing a citekey. Write pandoc cites as [@citekey].")
    return key, end


def _parse_segment(segment: str, inner: str) -> CiteItem:
    match = _KEY_BODY.search(segment)
    if match is None:
        raise ConvertError(f"Citation is missing a citekey: [{inner}].")
    prefix = segment[: match.start()].strip()
    suppress = prefix.endswith("-")
    if suppress:
        prefix = prefix[:-1].strip()
    if prefix:
        prefix = prefix + " "
    if match.start() > 0 and segment[match.start() - 1] == "-":
        suppress = True
    key, _end = _trim_key(match.group(1), match.end())
    trailing = match.group(1)[len(key) :]
    rest = (trailing + segment[match.end() :]).strip()
    if rest.startswith(","):
        rest = rest[1:].strip()
    locator = None
    label = None
    suffix = ""
    located = _LOCATOR.match(rest)
    if located:
        label = _csl_label(located.group("label"))
        locator = located.group("locator").strip(".,;")
        if not locator:
            raise ConvertError(f"Citation {key} is missing a locator value.")
        suffix = located.group("rest").strip()
    elif rest:
        suffix = rest
    if suffix and not suffix[0].isspace() and not suffix.startswith(","):
        suffix = " " + suffix
    return CiteItem(
        key=key,
        prefix=prefix,
        suffix=suffix,
        locator=locator,
        label=label,
        suppress_author=suppress,
    )


def _csl_label(raw: str) -> str:
    word = raw.lower().rstrip(".")
    return _LABELS.get(word, "page")


def _is_references(block: Heading) -> bool:
    text = re.sub(r"\s+", " ", plain_text(block.inlines)).strip().casefold()
    return text in _REFERENCES


def _preview(citation: Citation, items: dict[str, ResolvedItem]) -> str:
    rendered: list[str] = []
    for cite in citation.items:
        resolved = items.get(cite.key)
        if resolved is None:
            raise ConvertError(f"Unresolved citation key: {cite.key}.")
        rendered.append(_preview_one(cite, citation, resolved))
    if len(rendered) == 1:
        return rendered[0]
    if all(part.startswith("(") and part.endswith(")") for part in rendered):
        return "(" + "; ".join(part[1:-1] for part in rendered) + ")"
    return "; ".join(rendered)


def _preview_one(cite: CiteItem, citation: Citation, resolved: ResolvedItem) -> str:
    if (
        resolved.citation
        and not cite.prefix
        and not cite.suffix
        and not cite.suppress_author
        and not citation.author_in_text
        and not cite.locator
    ):
        return resolved.citation.strip()
    family, year = _family_year(resolved.item_data)
    loc = _locator_phrase(cite)
    if citation.author_in_text and not cite.suppress_author:
        core = f"{family} ({year}{loc})"
    elif cite.suppress_author:
        core = f"({year}{loc})"
    else:
        core = f"({family}, {year}{loc})"
    if cite.prefix and core.startswith("(") and core.endswith(")"):
        core = f"({cite.prefix}{core[1:-1]})"
    elif cite.prefix:
        core = f"{cite.prefix}{core}"
    if cite.suffix:
        if core.endswith(")"):
            core = core[:-1] + cite.suffix + ")"
        else:
            core = core + cite.suffix
    if cite.locator and resolved.citation and cite.locator not in core:
        pass
    return core


def _locator_phrase(cite: CiteItem) -> str:
    if not cite.locator:
        return ""
    single, plural = _LABEL_WORDS.get(cite.label or "page", ("p.", "pp."))
    word = plural if re.search(r"[-–,]", cite.locator) else single
    return f", {word} {cite.locator}"


def _family_year(data: dict) -> tuple[str, str]:
    people = data.get("author") or data.get("editor") or []
    if not people:
        family = "Anonymous"
    elif len(people) == 1:
        family = _family_name(people[0])
    elif len(people) == 2:
        family = f"{_family_name(people[0])} & {_family_name(people[1])}"
    else:
        family = f"{_family_name(people[0])} et al."
    return family, _year(data)


def _family_name(person: dict) -> str:
    if person.get("literal"):
        return str(person["literal"])
    if person.get("family"):
        return str(person["family"])
    return str(person.get("given") or "Anonymous")


def _year(data: dict) -> str:
    issued = data.get("issued") or {}
    parts = issued.get("date-parts") if isinstance(issued, dict) else None
    if parts and parts[0]:
        return str(parts[0][0])
    return "n.d."


def _names(people: list) -> str:
    rendered: list[str] = []
    for person in people:
        if not isinstance(person, dict):
            continue
        if person.get("literal"):
            rendered.append(str(person["literal"]))
            continue
        family = str(person.get("family") or "")
        given = str(person.get("given") or "")
        initial = (given[:1] + ".") if given else ""
        rendered.append(", ".join(part for part in (family, initial) if part))
    return ", ".join(part for part in rendered if part)


def _new_custom_xml(value: str) -> bytes:
    root = etree.Element(
        f"{{{_CUSTOM_NS}}}Properties",
        nsmap={None: _CUSTOM_NS, "vt": _VT_NS},
    )
    _append_property(root, 2, value)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _upsert_custom_xml(blob: bytes, value: str) -> bytes:
    root = etree.fromstring(blob)
    properties = [child for child in root if _local(child.tag) == "property"]
    target = next((prop for prop in properties if prop.get("name") == _PROP_NAME), None)
    if target is None:
        pids = [int(prop.get("pid") or "0") for prop in properties]
        pid = max([1, *pids]) + 1
        _append_property(root, pid, value)
    else:
        for child in list(target):
            target.remove(child)
        text = etree.SubElement(target, f"{{{_VT_NS}}}lpwstr")
        text.text = value
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _append_property(root, pid: int, value: str) -> None:
    prop = etree.SubElement(root, f"{{{_CUSTOM_NS}}}property")
    prop.set("fmtid", _FMTID)
    prop.set("pid", str(pid))
    prop.set("name", _PROP_NAME)
    text = etree.SubElement(prop, f"{{{_VT_NS}}}lpwstr")
    text.text = value


def _local(tag: str) -> str:
    if tag.startswith("{"):
        return tag.rsplit("}", 1)[-1]
    return tag
