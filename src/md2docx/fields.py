"""Fill template fields from JSON: content controls first, then {{TOKEN}} text."""

from __future__ import annotations

import json
import re
from pathlib import Path

from docx.document import Document as DocumentObject
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph as DocxParagraph

from md2docx import CliError, ConvertError

BODY_KEY = "BODY"
TOKEN_RE = re.compile(r"\{\{([A-Za-z][A-Za-z0-9_-]*)\}\}")
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WNSMAP = {"w": W_NS}


def wxpath(element, expr: str):
    """XPath with the Word namespace.

    python-docx oxml nodes inject nsmap themselves and reject a namespaces=
    argument. Child nodes returned from xpath() are raw lxml and need it.
    """
    try:
        return element.xpath(expr, namespaces=WNSMAP)
    except TypeError:
        return element.xpath(expr)


def load_data(path: Path) -> dict[str, str]:
    """Read a flat JSON object. Nested values are a CLI error (exit 2)."""
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise CliError(f"Invalid JSON in {path}: {exc.msg}") from exc
    except OSError as exc:
        raise CliError(f"Cannot read JSON {path}: {exc}") from exc
    if not isinstance(raw, dict):
        raise CliError(f"JSON in {path} must be an object of field names to values.")
    data: dict[str, str] = {}
    for key, value in raw.items():
        if isinstance(value, (dict, list)):
            raise CliError(
                f"JSON field {key!r} is nested; --data values must be strings "
                "(or numbers/booleans, which are converted to text)."
            )
        if value is None:
            data[str(key)] = ""
        else:
            data[str(key)] = str(value)
    return data


def iter_story_parts(document: DocumentObject):
    """Yield the main document plus header and footer parts (cover fields live there)."""
    seen: set[int] = set()
    parts = [document.part]
    for rel in document.part.rels.values():
        if getattr(rel, "is_external", False):
            continue
        reltype = rel.reltype
        if reltype.endswith("/header") or reltype.endswith("/footer"):
            parts.append(rel.target_part)
    for part in parts:
        ident = id(part)
        if ident in seen:
            continue
        seen.add(ident)
        yield part


def sdt_key(sdt) -> str | None:
    """JSON key: content-control Tag, or Title/alias if Tag is empty."""
    tags = wxpath(sdt, "./w:sdtPr/w:tag/@w:val")
    if tags and tags[0].strip():
        return tags[0].strip()
    aliases = wxpath(sdt, "./w:sdtPr/w:alias/@w:val")
    if aliases and aliases[0].strip():
        return aliases[0].strip()
    return None


def collect_sdt_keys(document: DocumentObject) -> list[str]:
    keys: list[str] = []
    seen: set[str] = set()
    for part in iter_story_parts(document):
        for sdt in wxpath(part.element, ".//w:sdt"):
            key = sdt_key(sdt)
            if not key or key == BODY_KEY:
                continue
            if key not in seen:
                seen.add(key)
                keys.append(key)
    return keys


def collect_token_keys(document: DocumentObject) -> list[str]:
    keys: list[str] = []
    seen: set[str] = set()
    for part in iter_story_parts(document):
        for text in _joined_paragraph_texts(part):
            for match in TOKEN_RE.finditer(text):
                key = match.group(1)
                if key == BODY_KEY:
                    continue
                if key not in seen:
                    seen.add(key)
                    keys.append(key)
    return keys


def _joined_paragraph_texts(part) -> list[str]:
    texts: list[str] = []
    for p_elm in wxpath(part.element, ".//w:p"):
        texts.append("".join(wxpath(p_elm, ".//w:t/text()")))
    return texts


def fill_fields(document: DocumentObject, data: dict[str, str] | None) -> None:
    """Fill named fields. BODY is an insertion marker, not a JSON key."""
    seen: set[str] = set()
    needed: list[str] = []
    for key in collect_sdt_keys(document) + collect_token_keys(document):
        if key not in seen:
            seen.add(key)
            needed.append(key)
    if needed:
        if data is None:
            raise ConvertError(
                "Template has fields that need --data JSON: " + ", ".join(needed) + "."
            )
        missing = [key for key in needed if key not in data]
        if missing:
            raise ConvertError("JSON is missing field(s): " + ", ".join(missing) + ".")
    payload = data or {}
    for part in iter_story_parts(document):
        for sdt in wxpath(part.element, ".//w:sdt"):
            key = sdt_key(sdt)
            if not key or key == BODY_KEY:
                continue
            _fill_sdt(document, sdt, payload[key])
        for p_elm in wxpath(part.element, ".//w:p"):
            paragraph = DocxParagraph(p_elm, document)
            _replace_tokens(paragraph, payload)
    leftovers = collect_token_keys(document)
    if leftovers:
        raise ConvertError(
            "Unfilled template field(s) remain: "
            + ", ".join(leftovers)
            + "."
        )


def _fill_sdt(document: DocumentObject, sdt, value: str) -> None:
    binding = wxpath(sdt, "./w:sdtPr/w:dataBinding")
    if binding:
        xpath = binding[0].get(qn("w:xpath")) or ""
        if not _apply_core_binding(document, xpath, value):
            key = sdt_key(sdt) or "(untagged)"
            raise ConvertError(
                f"Content control {key!r} is mapped to Custom XML. "
                "Unmap it in Word (Developer → Properties) and use a Tag that "
                "matches the JSON key, or use a {{KEY}} token instead."
            )
    for flag in wxpath(sdt, "./w:sdtPr/w:showingPlcHdr"):
        flag.getparent().remove(flag)
    _set_sdt_text(sdt, value)


def _apply_core_binding(document: DocumentObject, xpath: str, value: str) -> bool:
    lowered = xpath.lower()
    mapping = [
        (("dc:title", "/dc:title", "coreproperties[1]/dc:title"), "title"),
        (("dc:creator", "/dc:creator"), "author"),
        (("dc:subject", "/dc:subject"), "subject"),
        (("dc:description", "/dc:description"), "comments"),
        (("cp:keywords", "/cp:keywords"), "keywords"),
        (("cp:lastmodifiedby", "lastmodifiedby"), "last_modified_by"),
        (("cp:category", "/cp:category"), "category"),
    ]
    for hints, attr in mapping:
        if any(hint in lowered for hint in hints):
            try:
                setattr(document.core_properties, attr, value)
            except (ValueError, AttributeError):
                return False
            return True
    return False


def _set_sdt_text(sdt, value: str) -> None:
    content = sdt.find(qn("w:sdtContent"))
    if content is None:
        content = OxmlElement("w:sdtContent")
        sdt.append(content)
    nodes = _sdt_text_nodes(sdt, content)
    if nodes:
        nodes[0].text = value
        if nodes[0].get(qn("xml:space")) is None and (value.startswith(" ") or value.endswith(" ")):
            nodes[0].set(qn("xml:space"), "preserve")
        for node in nodes[1:]:
            node.text = ""
        return
    parent_tag = sdt.getparent().tag if sdt.getparent() is not None else ""
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.set(qn("xml:space"), "preserve")
    text.text = value
    run.append(text)
    if parent_tag == qn("w:p"):
        content.append(run)
    else:
        paragraph = OxmlElement("w:p")
        paragraph.append(run)
        content.append(paragraph)


def _sdt_text_nodes(sdt, content) -> list:
    nodes = []
    for text_node in wxpath(content, ".//w:t"):
        nested = False
        parent = text_node.getparent()
        while parent is not None and parent is not content:
            if parent.tag == qn("w:sdt"):
                nested = True
                break
            parent = parent.getparent()
        if not nested:
            nodes.append(text_node)
    return nodes


def _replace_tokens(paragraph: DocxParagraph, data: dict[str, str]) -> None:
    original = paragraph.text
    if "{{" not in original:
        return

    def repl(match: re.Match[str]) -> str:
        key = match.group(1)
        if key == BODY_KEY:
            return match.group(0)
        return data[key]

    updated = TOKEN_RE.sub(repl, original)
    if updated == original:
        return
    _rewrite_paragraph_text(paragraph, updated)


def _rewrite_paragraph_text(paragraph: DocxParagraph, text: str) -> None:
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(text)
        return
    runs[0].text = text
    for run in runs[1:]:
        run.text = ""


def find_body_stop(document: DocumentObject) -> tuple[object, bool]:
    """Locate where Markdown is inserted: BODY control, {{BODY}}, empty body, or append.

    Returns (stop_element, remove_after_insert). New blocks go immediately
    before stop_element.
    """
    body = document.element.body
    for sdt in wxpath(body, "./w:sdt"):
        if sdt_key(sdt) == BODY_KEY:
            parent = sdt.getparent()
            if parent is not None and parent.tag == qn("w:p"):
                raise ConvertError(
                    "BODY content control must be a block (its own paragraph), "
                    "not inline text. Insert a rich-text control on its own line, "
                    "or a paragraph whose text is exactly {{BODY}}."
                )
            return sdt, True
    for p_elm in wxpath(body, ".//w:p"):
        text = "".join(wxpath(p_elm, ".//w:t/text()")).strip()
        if text == "{{BODY}}":
            return p_elm, True
    sectpr = body.find(qn("w:sectPr"))
    if sectpr is None:
        raise ConvertError("Template is missing a section. Cannot insert Markdown.")
    children = [child for child in body.iterchildren() if child.tag != qn("w:sectPr")]
    if not children:
        return sectpr, False
    if (
        len(children) == 1
        and children[0].tag == qn("w:p")
        and not "".join(wxpath(children[0], ".//w:t/text()")).strip()
    ):
        return children[0], True
    return sectpr, False
