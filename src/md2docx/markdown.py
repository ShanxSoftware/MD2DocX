"""Parse Markdown into a small block list using markdown-it-py."""

from __future__ import annotations

import re
from dataclasses import dataclass

from markdown_it import MarkdownIt

from md2docx import ConvertError

_PAGEBREAK_HTML_RE = re.compile(
    r"<!--\s*(pagebreak|newpage)\s*-->",
    re.IGNORECASE,
)
_BIBLIOGRAPHY_HTML_RE = re.compile(
    r"<!--\s*bibliography\s*-->",
    re.IGNORECASE,
)
_PAGEBREAK_TEXT = frozenset({r"\newpage", r"\\newpage"})
_P_VALUE = r"p\s*(?:<=|>=|<|>|=|≤|≥|≠)\s*(?:\d*\.\d+|\d+)"
_NOTE_TAIL = (
    r"(?:two[\s-]tailed|one[\s-]tailed|bonferroni(?:[\s-]adjusted)?|uncorrected)"
)
_SIGNIFICANCE_NOTE = re.compile(
    rf"{_P_VALUE}(?:\s*[,;.]?\s*(?:\*{{1,3}}\s*)?{_P_VALUE})*"
    rf"(?:\s*[,;]\s*{_NOTE_TAIL}|\s*\(\s*{_NOTE_TAIL}\s*\))?"
    rf"\s*\.?\s*\Z",
    re.IGNORECASE,
)
_FIGURE_CAPTION_RE = re.compile(r"^Figure(?: (\d+))? ?[.:] ?(.*)\Z")
_FIGURE_ALT_RE = re.compile(r"^Figure (\d+)\. ?(.*)\Z")


@dataclass(frozen=True)
class Text:
    text: str


@dataclass(frozen=True)
class Strong:
    children: tuple["Inline", ...]


@dataclass(frozen=True)
class Emphasis:
    children: tuple["Inline", ...]


@dataclass(frozen=True)
class InlineCode:
    text: str


@dataclass(frozen=True)
class ImageSpan:
    src: str
    alt: str


@dataclass(frozen=True)
class Link:
    children: tuple["Inline", ...]
    href: str


Inline = Text | Strong | Emphasis | InlineCode | ImageSpan | Link


@dataclass(frozen=True)
class Heading:
    level: int
    inlines: tuple[Inline, ...]


@dataclass(frozen=True)
class Paragraph:
    inlines: tuple[Inline, ...]


@dataclass(frozen=True)
class ListItem:
    blocks: tuple["Block", ...]


@dataclass(frozen=True)
class ListBlock:
    ordered: bool
    items: tuple[ListItem, ...]
    start: int = 1


@dataclass(frozen=True)
class BlockQuote:
    blocks: tuple["Block", ...]


@dataclass(frozen=True)
class Table:
    header: tuple[tuple[Inline, ...], ...]
    rows: tuple[tuple[tuple[Inline, ...], ...], ...]


@dataclass(frozen=True)
class CodeBlock:
    text: str
    info: str = ""


@dataclass(frozen=True)
class Image:
    src: str
    alt: str


@dataclass(frozen=True)
class Figure:
    """Standalone picture with an APA figure caption.

    ``number`` is the explicit Markdown number, or None when the converter
    should assign the next free integer. ``mermaid`` is the fence body when
    the picture is rendered from a ``mermaid`` code block; ``src`` is filled
    in at convert time. A plain ``Image`` is the case with no caption.
    """

    src: str
    alt: str
    title: str
    number: int | None = None
    mermaid: str | None = None


@dataclass(frozen=True)
class ThematicBreak:
    pass


@dataclass(frozen=True)
class PageBreak:
    """Soft page break from `<!-- pagebreak -->` / `<!-- newpage -->` / `\\newpage`."""

    pass


@dataclass(frozen=True)
class BibliographyMarker:
    """``<!-- bibliography -->``. Ignored unless ``--zotero`` is on."""

    pass


Block = (
    Heading
    | Paragraph
    | ListBlock
    | BlockQuote
    | Table
    | CodeBlock
    | Image
    | Figure
    | ThematicBreak
    | PageBreak
    | BibliographyMarker
)


class _Stream:
    def __init__(self, tokens: list) -> None:
        self.tokens = tokens
        self.i = 0

    def peek(self):
        if self.i >= len(self.tokens):
            return None
        return self.tokens[self.i]

    def next(self):
        token = self.peek()
        if token is None:
            raise ConvertError("Unexpected end of Markdown token stream.")
        self.i += 1
        return token

    def skip_close(self, close_type: str) -> None:
        token = self.next()
        if token.type != close_type:
            raise ConvertError(
                f"Expected {close_type}, found {token.type}."
            )


def parse_markdown(source: str) -> list[Block]:
    """Parse CommonMark plus pipe tables.

    Raw HTML is ignored except the page-break comment and ``<!-- bibliography -->``.
    """
    md = MarkdownIt("commonmark", {"html": True}).enable("table")
    tokens = md.parse(source)
    return promote_figures(_parse_blocks(_Stream(tokens), stop_types=()))


def plain_text(inlines: tuple[Inline, ...] | list[Inline]) -> str:
    """Visible text of inline nodes, used for page-break detection and table weights."""
    parts: list[str] = []
    for node in inlines:
        if isinstance(node, Text):
            parts.append(node.text)
        elif isinstance(node, InlineCode):
            parts.append(node.text)
        elif isinstance(node, (Strong, Emphasis)):
            parts.append(plain_text(node.children))
        elif isinstance(node, ImageSpan):
            parts.append(node.alt)
        elif isinstance(node, Link):
            parts.append(plain_text(node.children))
    return "".join(parts)


def is_pagebreak_html(content: str) -> bool:
    return bool(_PAGEBREAK_HTML_RE.fullmatch(content.strip()))


def is_bibliography_html(content: str) -> bool:
    return bool(_BIBLIOGRAPHY_HTML_RE.fullmatch(content.strip()))


def is_pagebreak_text(text: str) -> bool:
    stripped = text.strip()
    return stripped in _PAGEBREAK_TEXT or is_pagebreak_html(stripped)


def _parse_blocks(
    stream: _Stream, stop_types: tuple[str, ...], *, inside_list: bool = False
) -> list[Block]:
    blocks: list[Block] = []
    while True:
        token = stream.peek()
        if token is None:
            if stop_types:
                raise ConvertError("Unclosed Markdown construct.")
            return blocks
        if token.type in stop_types:
            return blocks
        if token.type.endswith("_close"):
            return blocks

        if token.type == "heading_open":
            blocks.append(_parse_heading(stream))
        elif token.type == "paragraph_open":
            blocks.append(_parse_paragraph(stream))
        elif token.type == "bullet_list_open":
            blocks.extend(_parse_list(stream, ordered=False, inside_list=inside_list))
        elif token.type == "ordered_list_open":
            blocks.extend(_parse_list(stream, ordered=True, inside_list=inside_list))
        elif token.type == "blockquote_open":
            blocks.append(_parse_blockquote(stream))
        elif token.type == "table_open":
            blocks.append(_parse_table(stream))
        elif token.type == "fence" or token.type == "code_block":
            token = stream.next()
            text = token.content
            if text.endswith("\n"):
                text = text[:-1]
            info = (token.info or "").strip() if token.type == "fence" else ""
            blocks.append(CodeBlock(text=text, info=info))
        elif token.type == "hr":
            stream.next()
            blocks.append(ThematicBreak())
        elif token.type in {"html_block", "html_inline"}:
            token = stream.next()
            content = token.content or ""
            if is_pagebreak_html(content):
                blocks.append(PageBreak())
            elif is_bibliography_html(content):
                blocks.append(BibliographyMarker())
        else:
            stream.next()


def _parse_heading(stream: _Stream) -> Heading:
    open_tok = stream.next()
    level = int(open_tok.tag[1])
    if level > 3:
        raise ConvertError(
            f"Headings deeper than ### are not supported (found heading level {level})."
        )
    inline = stream.next()
    if inline.type != "inline":
        raise ConvertError("Heading is missing inline content.")
    inlines = _parse_inlines(inline)
    stream.skip_close("heading_close")
    return Heading(level=level, inlines=tuple(inlines))


def _parse_paragraph(stream: _Stream) -> Paragraph | Image | PageBreak | BibliographyMarker:
    stream.next()
    inline = stream.next()
    if inline.type != "inline":
        raise ConvertError("Paragraph is missing inline content.")
    inlines = tuple(_parse_inlines(inline))
    stream.skip_close("paragraph_close")
    if is_pagebreak_text(plain_text(inlines)) or _inline_is_pagebreak(inline):
        return PageBreak()
    if _inline_is_bibliography(inline):
        return BibliographyMarker()
    image = _sole_image(inlines)
    if image is not None:
        return image
    return Paragraph(inlines=inlines)


def _inline_is_pagebreak(inline_token) -> bool:
    children = inline_token.children or []
    html = [child for child in children if child.type in {"html_inline", "html_block"}]
    other = [
        child
        for child in children
        if child.type not in {"html_inline", "html_block"}
        and not (child.type == "text" and not (child.content or "").strip())
    ]
    return bool(html) and not other and all(is_pagebreak_html(child.content or "") for child in html)


def _inline_is_bibliography(inline_token) -> bool:
    children = inline_token.children or []
    html = [child for child in children if child.type in {"html_inline", "html_block"}]
    other = [
        child
        for child in children
        if child.type not in {"html_inline", "html_block"}
        and not (child.type == "text" and not (child.content or "").strip())
    ]
    return bool(html) and not other and all(
        is_bibliography_html(child.content or "") for child in html
    )


def _sole_image(inlines: tuple[Inline, ...]) -> Image | None:
    """Promote `![alt](src)` on its own paragraph to a block-level Image."""
    meaningful = [
        node
        for node in inlines
        if not (isinstance(node, Text) and node.text.strip() == "")
    ]
    if len(meaningful) == 1 and isinstance(meaningful[0], ImageSpan):
        span = meaningful[0]
        return Image(src=span.src, alt=span.alt)
    return None


def promote_figures(blocks: list[Block], *, mermaid: bool = False) -> list[Block]:
    """Pair standalone images (and, when asked, mermaid fences) with captions.

    A following caption paragraph wins over alt text shaped ``Figure N.``.
    ``mermaid`` is off during parsing so a fence stays code until convert
    decides to render it. ``mermaid-code`` is never a figure.
    """
    return _promote_sequence(blocks, mermaid=mermaid)


def figure_caption(block: Block) -> tuple[int | None, str] | None:
    """Return ``(number, title)`` when ``block`` is a figure caption line.

    ``number`` is None for ``Figure:`` / ``**Figure.**`` (assign later).
    """
    if not isinstance(block, Paragraph) or not _caption_inlines(block.inlines):
        return None
    text = re.sub(r"\s+", " ", plain_text(block.inlines)).strip()
    match = _FIGURE_CAPTION_RE.match(text)
    if match is None:
        return None
    raw = match.group(1)
    number = int(raw) if raw else None
    return number, match.group(2).strip()


def _promote_sequence(blocks: list[Block], *, mermaid: bool) -> list[Block]:
    out: list[Block] = []
    index = 0
    while index < len(blocks):
        block = blocks[index]
        if isinstance(block, Image):
            paired = _pair_image(block, blocks, index)
            out.append(paired[0])
            index += paired[1]
            continue
        if mermaid and isinstance(block, CodeBlock) and block.info == "mermaid":
            paired = _pair_mermaid(block, blocks, index)
            out.append(paired[0])
            index += paired[1]
            continue
        if isinstance(block, ListBlock):
            items = tuple(
                ListItem(blocks=tuple(_promote_sequence(list(item.blocks), mermaid=mermaid)))
                for item in block.items
            )
            out.append(ListBlock(ordered=block.ordered, items=items, start=block.start))
        elif isinstance(block, BlockQuote):
            out.append(
                BlockQuote(blocks=tuple(_promote_sequence(list(block.blocks), mermaid=mermaid)))
            )
        else:
            out.append(block)
        index += 1
    return out


def _pair_image(block: Image, blocks: list[Block], index: int) -> tuple[Block, int]:
    if index + 1 < len(blocks):
        caption = figure_caption(blocks[index + 1])
        if caption is not None:
            number, title = caption
            return (
                Figure(src=block.src, alt=block.alt, title=title, number=number),
                2,
            )
    alt_figure = _figure_from_alt(block)
    if alt_figure is not None:
        return alt_figure, 1
    return block, 1


def _pair_mermaid(block: CodeBlock, blocks: list[Block], index: int) -> tuple[Block, int]:
    number: int | None = None
    title = ""
    consumed = 1
    if index + 1 < len(blocks):
        caption = figure_caption(blocks[index + 1])
        if caption is not None:
            number, title = caption
            consumed = 2
    return (
        Figure(src="", alt="", title=title, number=number, mermaid=block.text),
        consumed,
    )


def _figure_from_alt(block: Image) -> Figure | None:
    match = _FIGURE_ALT_RE.match(re.sub(r"\s+", " ", block.alt).strip())
    if match is None:
        return None
    return Figure(
        src=block.src,
        alt=block.alt.strip(),
        title=match.group(2).strip(),
        number=int(match.group(1)),
    )


def _caption_inlines(inlines: tuple[Inline, ...]) -> bool:
    """Caption lines are text with emphasis only. A link stays a paragraph."""
    for node in inlines:
        if isinstance(node, Text):
            continue
        if isinstance(node, (Strong, Emphasis)) and _caption_inlines(node.children):
            continue
        return False
    return True


def _marker_number(token) -> int | None:
    info = (getattr(token, "info", None) or "").strip()
    if info.isdigit():
        return int(info)
    return None


def _group_ordered_items(
    marked: list[tuple[int | None, ListItem]],
) -> list[tuple[int, tuple[ListItem, ...]]]:
    """Split when a marker does not continue the count.

    CommonMark glues adjacent ordered lists and ignores every marker after
    the first, so `1.`–`4.` followed by `1.`–`4.` would become one list.
    A run of `1.` markers is still one list (the usual shorthand). Any other
    number that is not the next integer starts a new list, which is how a
    list beginning at 5 survives.
    """
    groups: list[tuple[int, list[ListItem], list[int]]] = []
    for marker, item in marked:
        number = 1 if marker is None else marker
        if not groups:
            groups.append((number, [item], [number]))
            continue
        start, items, markers = groups[-1]
        expected = start + len(items)
        lazy_ones = all(value == 1 for value in markers)
        if number == expected or (lazy_ones and number == 1):
            items.append(item)
            markers.append(number)
            continue
        groups.append((number, [item], [number]))
    return [(start, tuple(items)) for start, items, _markers in groups]


def _significance_notes(items: tuple[ListItem, ...]) -> list[Paragraph] | None:
    """A `*` list that is only a p-value note, with the asterisk put back.

    CommonMark drops the asterisk on `* p < .05`. That asterisk is the
    significance mark. `- p < .05` is still a list, and a line of only `***`
    is a thematic break, so it never reaches here.
    """
    if not items:
        return None
    notes: list[Paragraph] = []
    for item in items:
        if len(item.blocks) != 1 or not isinstance(item.blocks[0], Paragraph):
            return None
        inlines = item.blocks[0].inlines
        if not inlines or any(not isinstance(node, Text) for node in inlines):
            return None
        text = "".join(node.text for node in inlines).strip()
        if _SIGNIFICANCE_NOTE.fullmatch(text) is None:
            return None
        notes.append(Paragraph(inlines=(Text("* " + text),)))
    return notes


def _parse_list(stream: _Stream, *, ordered: bool, inside_list: bool = False) -> list[Block]:
    open_tok = stream.next()
    close_type = "ordered_list_close" if ordered else "bullet_list_close"
    marked: list[tuple[int | None, ListItem]] = []
    while stream.peek() is not None and stream.peek().type == "list_item_open":
        item_open = stream.next()
        marker = _marker_number(item_open) if ordered else None
        item_blocks = _parse_blocks(
            stream, stop_types=("list_item_close",), inside_list=True
        )
        stream.skip_close("list_item_close")
        marked.append((marker, ListItem(blocks=tuple(item_blocks))))
    stream.skip_close(close_type)
    if not ordered:
        items = tuple(item for _marker, item in marked)
        if not inside_list and (open_tok.markup or "") == "*":
            notes = _significance_notes(items)
            if notes is not None:
                return notes
        return [ListBlock(ordered=False, items=items)]
    return [
        ListBlock(ordered=True, items=items, start=start)
        for start, items in _group_ordered_items(marked)
    ]


def _parse_blockquote(stream: _Stream) -> BlockQuote:
    stream.next()
    inner = _parse_blocks(stream, stop_types=("blockquote_close",))
    stream.skip_close("blockquote_close")
    return BlockQuote(blocks=tuple(inner))


def _parse_table(stream: _Stream) -> Table:
    stream.next()
    header: list[tuple[Inline, ...]] = []
    rows: list[tuple[tuple[Inline, ...], ...]] = []
    while stream.peek() is not None and stream.peek().type != "table_close":
        token = stream.peek()
        if token.type == "thead_open":
            stream.next()
            header_row = _parse_table_row(stream, cell_open="th_open", cell_close="th_close")
            header = list(header_row)
            while stream.peek() is not None and stream.peek().type != "thead_close":
                stream.next()
            stream.skip_close("thead_close")
        elif token.type == "tbody_open":
            stream.next()
            while stream.peek() is not None and stream.peek().type == "tr_open":
                rows.append(_parse_table_row(stream, cell_open="td_open", cell_close="td_close"))
            stream.skip_close("tbody_close")
        else:
            stream.next()
    stream.skip_close("table_close")
    return Table(header=tuple(header), rows=tuple(rows))


def _parse_table_row(
    stream: _Stream, *, cell_open: str, cell_close: str
) -> tuple[tuple[Inline, ...], ...]:
    open_tok = stream.next()
    if open_tok.type != "tr_open":
        raise ConvertError(f"Expected table row, found {open_tok.type}.")
    cells: list[tuple[Inline, ...]] = []
    while stream.peek() is not None and stream.peek().type != "tr_close":
        cell_tok = stream.next()
        if cell_tok.type not in {cell_open, "th_open", "td_open"}:
            continue
        inlines: list[Inline] = []
        while stream.peek() is not None and stream.peek().type not in {
            cell_close,
            "th_close",
            "td_close",
        }:
            inner = stream.next()
            if inner.type == "inline":
                inlines.extend(_parse_inlines(inner))
        close = stream.next()
        if close.type not in {cell_close, "th_close", "td_close"}:
            raise ConvertError("Unclosed table cell.")
        cells.append(tuple(inlines))
    stream.skip_close("tr_close")
    return tuple(cells)


def _parse_inlines(inline_token) -> list[Inline]:
    children = inline_token.children or []
    return _parse_inline_children(children)


def _parse_inline_children(children: list) -> list[Inline]:
    out: list[Inline] = []
    i = 0
    while i < len(children):
        token = children[i]
        if token.type == "text":
            out.append(Text(token.content))
            i += 1
        elif token.type == "softbreak":
            out.append(Text(" "))
            i += 1
        elif token.type == "hardbreak":
            out.append(Text("\n"))
            i += 1
        elif token.type == "code_inline":
            out.append(InlineCode(token.content))
            i += 1
        elif token.type == "strong_open":
            inner, i = _collect_until(children, i + 1, "strong_close")
            out.append(Strong(tuple(_parse_inline_children(inner))))
        elif token.type == "em_open":
            inner, i = _collect_until(children, i + 1, "em_close")
            out.append(Emphasis(tuple(_parse_inline_children(inner))))
        elif token.type == "image":
            src = token.attrGet("src") or ""
            alt = "".join(_text_of(child) for child in (token.children or []))
            if not alt:
                alt = token.content or ""
            out.append(ImageSpan(src=src, alt=alt))
            i += 1
        elif token.type == "link_open":
            href = token.attrGet("href") or ""
            inner, i = _collect_until(children, i + 1, "link_close")
            out.append(Link(tuple(_parse_inline_children(inner)), href))
        elif token.type in {"html_inline", "html_block"}:
            i += 1
        else:
            if token.content:
                out.append(Text(token.content))
            i += 1
    return out


def _collect_until(children: list, start: int, close_type: str) -> tuple[list, int]:
    inner: list = []
    i = start
    depth = 1
    open_type = close_type.replace("_close", "_open")
    while i < len(children):
        token = children[i]
        if token.type == open_type:
            depth += 1
            inner.append(token)
        elif token.type == close_type:
            depth -= 1
            if depth == 0:
                return inner, i + 1
            inner.append(token)
        else:
            inner.append(token)
        i += 1
    raise ConvertError(f"Unclosed {open_type}.")


def _text_of(token) -> str:
    if token.type == "text":
        return token.content
    if token.children:
        return "".join(_text_of(child) for child in token.children)
    return token.content or ""
