"""Word body → Markdown, including media export.

Supported constructs are written so a second conversion comes back to the
same Markdown. Word features this does not model (tracked changes, comments
written back, merged cells) are still left out.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from docx.document import Document as DocumentObject
from markdown_it import MarkdownIt
from docx.drawing import Drawing
from docx.oxml.ns import qn
from docx.table import Table as DocxTable
from docx.text.hyperlink import Hyperlink
from docx.text.paragraph import Paragraph as DocxParagraph

from docx2md.xmlutil import wxpath
from md2docx.figures import FIGURE_ATTR, FIGURE_TITLE_ATTR
from md2docx.images import stored_image_src

_HEADING_STYLES = {
    "Heading 1": 1,
    "Heading 2": 2,
    "Heading 3": 3,
}
_BULLET_FMTS = {"bullet", "none"}
_CODE_FONTS = {"courier new", "consolas", "courier"}
_IMAGE_EXT = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/jpg": "jpg",
    "image/gif": "gif",
    "image/bmp": "bmp",
}
_CODE_INFO_ATTR = "{https://github.com/ShanxSoftware/MD2DocX}code-info"
_ALWAYS_ESCAPE = set("\\`[]<")
_ASTERISK = "*"
_UNDERSCORE = "_"
_MD_INLINE = MarkdownIt("commonmark")
_ATX_LINE = re.compile(r"#{1,6}(?:\s|$)")
_BULLET_LINE = re.compile(r"[-+*](?:\s|$)")
_ORDERED_LINE = re.compile(r"(\d+)([.)])(?:\s|$)")
_THEMATIC_LINE = re.compile(r"([-*_])(?:\s*\1){2,}\s*$")


@dataclass
class _MdItem:
    ordinal: int
    text: str
    children: list["_MdList"] = field(default_factory=list)


@dataclass
class _MdList:
    ordered: bool
    ilvl: int
    num_id: int
    items: list[_MdItem] = field(default_factory=list)


def render_markdown(document: DocumentObject) -> tuple[str, list[tuple[str, bytes]]]:
    writer = _MarkdownWriter(document)
    return writer.render()


class _MarkdownWriter:
    def __init__(self, document: DocumentObject) -> None:
        self.document = document
        self.media: list[tuple[str, bytes]] = []
        self._blobs: dict[str, bytes] = {}
        self._image_index = 0
        self._level_cache: dict[tuple[int, int], tuple[str, int]] = {}
        self._next_ordinal: dict[tuple[int, int], int] = {}
        self._caption_alt: str | None = None

    def render(self) -> tuple[str, list[tuple[str, bytes]]]:
        blocks: list[str] = []
        items = list(self.document.iter_inner_content())
        index = 0
        while index < len(items):
            item = items[index]
            if isinstance(item, DocxTable):
                self._caption_alt = None
                md = self._table(item)
                if md:
                    blocks.append(md)
                index += 1
                continue
            if not isinstance(item, DocxParagraph):
                index += 1
                continue
            if _is_page_break_only(item):
                self._caption_alt = None
                blocks.append("<!-- pagebreak -->")
                index += 1
                continue
            if _is_horizontal_rule(item):
                self._caption_alt = None
                blocks.append("---")
                index += 1
                continue
            if self._is_caption_repeat(item):
                self._caption_alt = None
                index += 1
                continue
            figure_line = self._figure_caption_line(item)
            if figure_line is not None:
                self._caption_alt = None
                blocks.append(figure_line)
                index += 1
                continue
            if self._list_info(item) is not None:
                self._caption_alt = None
                index = self._append_list_run(items, index, blocks)
                continue
            md = self._paragraph(item)
            if md:
                blocks.append(md)
                self._caption_alt = _lone_image_alt(item)
            elif not _is_ignorable_empty(item):
                self._caption_alt = None
            index += 1
        text = "\n\n".join(blocks).strip()
        if text:
            text += "\n"
        return text, self.media

    def _is_caption_repeat(self, paragraph: DocxParagraph) -> bool:
        if self._caption_alt is None:
            return False
        if paragraph.text.strip() != self._caption_alt:
            return False
        if _style_name(paragraph).lower() == "caption":
            return True
        return paragraph._p.get(FIGURE_ATTR) is not None

    def _figure_caption_line(self, paragraph: DocxParagraph) -> str | None:
        raw = paragraph._p.get(FIGURE_ATTR)
        if raw is None or not str(raw).isdigit():
            return None
        number = int(raw)
        if number < 1:
            return None
        title = paragraph._p.get(FIGURE_TITLE_ATTR)
        if title is None:
            text = paragraph.text.strip()
            match = re.match(r"^Figure\s+\d+\.\s*(.*)\Z", text)
            title = match.group(1).strip() if match else ""
        title = title.strip()
        if title:
            return f"Figure {number}: {escape_plain(title)}"
        return f"Figure {number}:"

    def _append_list_run(self, items: list, index: int, blocks: list[str]) -> int:
        stack: list[_MdList] = []
        while index < len(items) and isinstance(items[index], DocxParagraph):
            paragraph = items[index]
            if _is_page_break_only(paragraph) or _is_horizontal_rule(paragraph):
                break
            info = self._list_info(paragraph)
            if info is None:
                break
            ordered, ilvl, num_id, start = info
            self._close_open_lists(stack, blocks, ilvl=ilvl, num_id=num_id, ordered=ordered)
            if (
                not stack
                or stack[-1].ilvl < ilvl
                or stack[-1].num_id != num_id
                or stack[-1].ordered != ordered
            ):
                stack.append(_MdList(ordered=ordered, ilvl=ilvl, num_id=num_id))
            ordinal = self._take_ordinal(num_id, ilvl, start) if ordered else 0
            stack[-1].items.append(
                _MdItem(ordinal=ordinal, text=_strip_block(self._inline_markdown(paragraph)))
            )
            index += 1
        self._flush_lists(stack, blocks)
        return index

    def _close_open_lists(
        self,
        stack: list[_MdList],
        blocks: list[str],
        *,
        ilvl: int,
        num_id: int,
        ordered: bool,
    ) -> None:
        while stack and stack[-1].ilvl > ilvl:
            self._pop_list(stack, blocks)
        while stack and stack[-1].ilvl == ilvl and (
            stack[-1].num_id != num_id or stack[-1].ordered != ordered
        ):
            self._pop_list(stack, blocks)

    def _flush_lists(self, stack: list[_MdList], blocks: list[str]) -> None:
        while stack:
            self._pop_list(stack, blocks)

    def _pop_list(self, stack: list[_MdList], blocks: list[str]) -> None:
        lst = stack.pop()
        if stack and stack[-1].items:
            stack[-1].items[-1].children.append(lst)
            return
        rendered = "\n".join(_render_list_lines(lst))
        if rendered:
            blocks.append(rendered)

    def _take_ordinal(self, num_id: int, ilvl: int, start: int) -> int:
        for key in [key for key in self._next_ordinal if key[0] == num_id and key[1] > ilvl]:
            del self._next_ordinal[key]
        key = (num_id, ilvl)
        if key not in self._next_ordinal:
            self._next_ordinal[key] = start
        value = self._next_ordinal[key]
        self._next_ordinal[key] = value + 1
        return value

    def _paragraph(self, paragraph: DocxParagraph) -> str:
        info = _code_info(paragraph)
        if info is None and self._legacy_code_block(paragraph):
            info = ""
        if info is not None:
            body = paragraph.text.replace("\r\n", "\n").rstrip("\n")
            return _fence(body, info)
        style = _style_name(paragraph)
        if style in _HEADING_STYLES:
            text = self._inline_markdown(paragraph, flatten=True).strip()
            if not text:
                return ""
            return f"{'#' * _HEADING_STYLES[style]} {text}"
        if style.lower() == "quote":
            text = _strip_block(self._inline_markdown(paragraph))
            if not text:
                return ""
            lines = [_protect_line(line) for line in text.split("\n")]
            return "\n".join(f"> {line}" if line else ">" for line in lines)
        text = _strip_block(self._inline_markdown(paragraph))
        if not text:
            return ""
        return "\n".join(_protect_line(line) for line in text.split("\n"))

    def _legacy_code_block(self, paragraph: DocxParagraph) -> bool:
        if "\n" not in paragraph.text:
            return False
        runs = [run for run in paragraph.runs if run.text.replace("\n", "")]
        return bool(runs) and all(self._is_code_run(run) for run in runs)

    def _table(self, table: DocxTable) -> str:
        rows: list[list[str]] = []
        for row in table.rows:
            cells = []
            seen: set[int] = set()
            for cell in row.cells:
                ident = id(cell._tc)
                if ident in seen:
                    continue
                seen.add(ident)
                cells.append(self._cell_markdown(cell))
            if cells:
                rows.append(cells)
        if not rows:
            return ""
        width = max(len(row) for row in rows)
        normalised = [row + [""] * (width - len(row)) for row in rows]
        header = normalised[0]
        body = normalised[1:] if len(normalised) > 1 else []
        lines = [
            "| " + " | ".join(header) + " |",
            "| " + " | ".join("---" for _ in header) + " |",
        ]
        for row in body:
            lines.append("| " + " | ".join(row) + " |")
        return "\n".join(lines)

    def _cell_markdown(self, cell) -> str:
        parts: list[str] = []
        for paragraph in cell.paragraphs:
            rendered = self._inline_markdown(paragraph, pipes=True, flatten=True).strip()
            if rendered:
                parts.append(rendered)
        return " ".join(parts)

    def _inline_markdown(self, paragraph: DocxParagraph, *, pipes: bool = False, flatten: bool = False) -> str:
        return _render_pieces(self._pieces(paragraph, pipes=pipes, flatten=flatten))

    def _pieces(self, paragraph: DocxParagraph, *, pipes: bool, flatten: bool) -> list:
        pieces: list = []
        for item in paragraph.iter_inner_content():
            if isinstance(item, Hyperlink):
                inner = self._run_pieces(item.runs, pipes=pipes, flatten=True)
                url = item.url or ""
                if url:
                    pieces.append(("link", url, inner))
                elif inner:
                    pieces.extend(inner)
                continue
            pieces.extend(self._run_pieces([item], pipes=pipes, flatten=flatten))
        return pieces

    def _run_pieces(self, runs, *, pipes: bool, flatten: bool) -> list:
        pieces: list = []
        for run in runs:
            buf: list[str] = []
            bold = bool(run.bold)
            italic = bool(run.italic)
            code = self._is_code_run(run)

            def flush() -> None:
                if not buf:
                    return
                raw = "".join(buf)
                buf.clear()
                if flatten:
                    raw = raw.replace("\n", " ")
                if raw == "":
                    return
                if code:
                    pieces.append(("code", raw, bold, italic, pipes))
                    return
                if flatten or "\n" not in raw:
                    pieces.append(("text", raw, bold, italic, pipes))
                    return
                parts = raw.split("\n")
                for index, part in enumerate(parts):
                    if part:
                        pieces.append(("text", part, bold, italic, pipes))
                    if index < len(parts) - 1:
                        pieces.append(("break",))

            for inner in run.iter_inner_content():
                if isinstance(inner, str):
                    buf.append(inner)
                elif isinstance(inner, Drawing) and inner.has_picture:
                    flush()
                    image = self._image_markdown(inner)
                    if image:
                        pieces.append(("image", image))
            flush()
        return pieces

    def _image_markdown(self, drawing: Drawing) -> str:
        try:
            image = drawing.image
        except ValueError:
            return ""
        ext = (image.ext or "").lstrip(".").lower()
        if not ext:
            ext = _IMAGE_EXT.get(image.content_type, "png")
        path = self._claim_image(drawing, image.blob, ext)
        if not path:
            return ""
        return f"![{escape_plain(_drawing_alt(drawing))}]({_destination(path)})"

    def _claim_image(self, drawing: Drawing, blob: bytes, ext: str) -> str | None:
        hint = _safe_image_relpath(_drawing_name(drawing))
        if hint and self._claim(hint, blob):
            return hint
        while self._image_index < 10000:
            self._image_index += 1
            candidate = f"media/image{self._image_index}.{ext}"
            if self._claim(candidate, blob):
                return candidate
        return None

    def _claim(self, path: str, blob: bytes) -> bool:
        safe = _safe_image_relpath(path)
        if safe is None:
            return False
        previous = self._blobs.get(safe)
        if previous is None:
            self._blobs[safe] = blob
            self.media.append((safe, blob))
            return True
        return previous == blob

    def _is_code_run(self, run) -> bool:
        name = (run.font.name or "").lower()
        if name in _CODE_FONTS:
            return True
        try:
            style = run.style
        except Exception:
            return False
        style_name = getattr(style, "name", "") or ""
        return "code" in style_name.lower()

    def _list_info(self, paragraph: DocxParagraph) -> tuple[bool, int, int, int] | None:
        """Return ordered, ilvl, numId, and the level's start. None if not a list.

        numId 0 is Word's "remove numbering" marker.
        """
        num_pr = None
        p_pr = paragraph._p.pPr
        if p_pr is not None:
            num_pr = p_pr.find(qn("w:numPr"))
        if num_pr is None:
            styled = _style_list(_style_name(paragraph))
            if styled is None:
                return None
            ordered, ilvl = styled
            return ordered, ilvl, -1 if ordered else -2, 1
        ilvl_el = num_pr.find(qn("w:ilvl"))
        num_id_el = num_pr.find(qn("w:numId"))
        ilvl_raw = ilvl_el.get(qn("w:val")) if ilvl_el is not None else None
        num_raw = num_id_el.get(qn("w:val")) if num_id_el is not None else None
        ilvl = int(ilvl_raw) if ilvl_raw else 0
        num_id = int(num_raw) if num_raw else 0
        if num_id == 0:
            return None
        fmt, start = self._level_props(num_id, ilvl)
        ordered = fmt not in _BULLET_FMTS
        return ordered, ilvl, num_id, max(start, 1)

    def _level_props(self, num_id: int, ilvl: int) -> tuple[str, int]:
        key = (num_id, ilvl)
        if key not in self._level_cache:
            self._level_cache[key] = _read_level_props(self.document, num_id, ilvl)
        return self._level_cache[key]


def escape_plain(text: str, *, pipes: bool = False) -> str:
    """Escape text so Markdown reads it back as the same characters.

    Backslash, backticks, brackets, and `<` always change the parse. `*` and
    `_` do that only when they would become emphasis (`a*b*c`, `_italic_`).
    A star between spaces (`a * b`) and an underscore inside a word
    (`pre_word_post`) are left alone.
    """
    chars: list[str] = []
    for ch in text:
        if ch in _ALWAYS_ESCAPE or (pipes and ch == "|"):
            chars.append("\\" + ch)
        else:
            chars.append(ch)
    candidate = "".join(chars)
    if _is_plain_literal(candidate):
        return candidate
    return _escape_emphasis_markers(candidate)


def _is_plain_literal(src: str) -> bool:
    """True when CommonMark keeps `src` as text and does not eat characters."""
    if src == "":
        return True
    tokens = _MD_INLINE.parse(src + "\n")
    inlines = [token for token in tokens if token.type == "inline"]
    allowed = {"paragraph_open", "inline", "paragraph_close"}
    if len(inlines) != 1 or any(token.type not in allowed for token in tokens):
        return False
    children = inlines[0].children or []
    if any(child.type != "text" for child in children):
        return False
    return "".join(child.content for child in children) == src


def _escape_emphasis_markers(text: str) -> str:
    chars: list[str] = []
    index = 0
    while index < len(text):
        ch = text[index]
        if ch not in {_ASTERISK, _UNDERSCORE} or _already_escaped(text, index):
            chars.append(ch)
            index += 1
            continue
        end = index + 1
        while end < len(text) and text[end] == ch and not _already_escaped(text, end):
            end += 1
        run = text[index:end]
        if _delimiter_can_mark(text, index, end, ch):
            chars.append("".join("\\" + item for item in run))
        else:
            chars.append(run)
        index = end
    return "".join(chars)


def _already_escaped(text: str, index: int) -> bool:
    slashes = 0
    cursor = index - 1
    while cursor >= 0 and text[cursor] == "\\":
        slashes += 1
        cursor -= 1
    return slashes % 2 == 1


def _delimiter_can_mark(text: str, start: int, end: int, marker: str) -> bool:
    before = text[start - 1] if start > 0 else " "
    after = text[end] if end < len(text) else " "
    left = _left_flanking(before, after)
    right = _right_flanking(before, after)
    if marker == _ASTERISK:
        return left or right
    before_punct = start > 0 and _is_punct(before)
    after_punct = end < len(text) and _is_punct(after)
    can_open = left and (not right or before_punct)
    can_close = right and (not left or after_punct)
    return can_open or can_close


def _left_flanking(before: str, after: str) -> bool:
    if _is_space(after):
        return False
    if not _is_punct(after):
        return True
    return _is_space(before) or _is_punct(before)


def _right_flanking(before: str, after: str) -> bool:
    if _is_space(before):
        return False
    if not _is_punct(before):
        return True
    return _is_space(after) or _is_punct(after)


def _is_space(ch: str) -> bool:
    return ch.isspace() or unicodedata.category(ch) == "Zs"


def _is_punct(ch: str) -> bool:
    if ch in "!\"#$%&'()*+,-./:;<=>?@[\\]^_`{|}~":
        return True
    return unicodedata.category(ch).startswith("P")


def _protect_line(line: str) -> str:
    """Escape a line that Markdown would read as a different block."""
    indent_len = len(line) - len(line.lstrip(" "))
    indent = line[:indent_len]
    stripped = line[indent_len:]
    if _ATX_LINE.match(stripped) or stripped.startswith(">") or _BULLET_LINE.match(stripped):
        return indent + "\\" + stripped
    ordered = _ORDERED_LINE.match(stripped)
    if ordered:
        return indent + ordered.group(1) + "\\" + ordered.group(2) + stripped[ordered.end(2) :]
    if stripped.startswith("|"):
        return indent + "\\" + stripped
    if _THEMATIC_LINE.match(stripped):
        return indent + "\\" + stripped
    return line


def _destination(url: str) -> str:
    if any(ch in url for ch in " \t\n<>") or url.count("(") != url.count(")"):
        safe = url.replace("\n", "").replace("<", "%3C").replace(">", "%3E")
        return f"<{safe}>"
    return url.replace("\\", "\\\\")


def _code_span(text: str) -> str:
    if text == "":
        return ""
    fence = "`"
    while fence in text:
        fence += "`"
    pad = " " if text.startswith("`") or text.endswith("`") or text.startswith(" ") or text.endswith(" ") else ""
    return f"{fence}{pad}{text}{pad}{fence}"


def _transition(bold_on: bool, italic_on: bool, bold: bool, italic: bool) -> str:
    """Open and close `*` / `**`. Italic markers sit inside bold markers."""
    if (bold_on, italic_on) == (bold, italic):
        return ""
    parts: list[str] = []
    if italic_on and not italic:
        parts.append("*")
    if bold_on and not bold:
        parts.append("**")
    if not bold_on and bold:
        parts.append("**")
    if not italic_on and italic:
        parts.append("*")
    return "".join(parts)


def _render_pieces(pieces: list, *, base_bold: bool = False, base_italic: bool = False) -> str:
    raw_lines: list[list] = [[]]
    for piece in pieces:
        if piece[0] == "break":
            raw_lines.append([])
        else:
            raw_lines[-1].append(piece)
    sequences = [_restyle_spaces(_expand_line(line)) for line in raw_lines]
    rendered: list[str] = []
    bold_on, italic_on = base_bold, base_italic
    for index, sequence in enumerate(sequences):
        text, bold_on, italic_on = _render_open(sequence, bold_on, italic_on)
        if index < len(sequences) - 1:
            opening = _opening_emphasis(sequences[index + 1], (bold_on, italic_on))
            if (bold_on, italic_on) != opening:
                text += _transition(bold_on, italic_on, opening[0], opening[1])
                bold_on, italic_on = opening
        rendered.append(text)
    if not rendered:
        return ""
    rendered[-1] += _transition(bold_on, italic_on, base_bold, base_italic)
    return "  \n".join(rendered)


def _render_open(sequence: list, bold_on: bool, italic_on: bool) -> tuple[str, bool, bool]:
    out: list[str] = []
    for item in sequence:
        kind = item[0]
        if kind == "image":
            out.append(item[1])
            continue
        if kind == "link":
            _, url, inner = item
            label = _render_pieces(inner, base_bold=bold_on, base_italic=italic_on).replace("\n", " ")
            out.append(f"[{label}]({_destination(url)})")
            continue
        _, text, bold, italic = item
        out.append(_transition(bold_on, italic_on, bold, italic))
        bold_on, italic_on = bold, italic
        out.append(text)
    return "".join(out), bold_on, italic_on


def _opening_emphasis(sequence: list, incoming: tuple[bool, bool]) -> tuple[bool, bool]:
    """Emphasis already in force at the first visible token of a line."""
    for item in sequence:
        if item[0] == "image":
            continue
        if item[0] == "link":
            return _pieces_emphasis(item[2])
        return (bool(item[2]), bool(item[3]))
    return incoming


def _expand_line(pieces: list) -> list:
    sequence: list[tuple] = []
    pending: tuple | None = None

    def flush() -> None:
        nonlocal pending
        if pending is not None:
            _, text, bold, italic, pipes = pending
            sequence.extend(_split_styled_text(text, bold, italic, pipes))
            pending = None

    for piece in pieces:
        kind = piece[0]
        if kind == "text":
            _, text, bold, italic, pipes = piece
            if pending is not None and pending[2:] == (bold, italic, pipes):
                pending = ("text", pending[1] + text, bold, italic, pipes)
            else:
                flush()
                pending = ("text", text, bold, italic, pipes)
            continue
        flush()
        if kind in {"image", "link"}:
            sequence.append(piece)
        elif kind == "code":
            _, text, bold, italic, _pipes = piece
            sequence.append(("code", _code_span(text), bold, italic))
    flush()
    return sequence


def _split_styled_text(text: str, bold: bool, italic: bool, pipes: bool) -> list[tuple]:
    """Split edge spaces but keep their emphasis. A later pass may drop it.

    Spaces stay styled until `_restyle_spaces` can see the neighbours. Peeling
    them immediately turns `**bold *and italic* inside**` into three phrases.
    """
    if not bold and not italic:
        return [("text", escape_plain(text, pipes=pipes), False, False)]
    lead = len(text) - len(text.lstrip(" "))
    trail = len(text) - len(text.rstrip(" "))
    if lead + trail >= len(text):
        return [("text", text, bold, italic)]
    parts: list[tuple] = []
    if lead:
        parts.append(("text", text[:lead], bold, italic))
    core = text[lead : len(text) - trail if trail else len(text)]
    parts.append(("text", escape_plain(core, pipes=pipes), bold, italic))
    if trail:
        parts.append(("text", text[-trail:], bold, italic))
    return parts


def _restyle_spaces(sequence: list) -> list:
    """Drop bold or italic on a space unless both neighbours keep that style.

    Pictures are skipped: they sit inside the phrase rather than ending it.
    A space at the start or end of the line loses emphasis so `* *` cannot
    form around it.
    """
    result: list[tuple] = []
    for index, item in enumerate(sequence):
        if item[0] != "text" or item[1].strip(" ") != "" or not (item[2] or item[3]):
            result.append(item)
            continue
        left = _neighbour_emphasis(sequence, index, -1)
        right = _neighbour_emphasis(sequence, index, 1)
        result.append(
            (
                "text",
                item[1],
                bool(item[2] and left[0] and right[0]),
                bool(item[3] and left[1] and right[1]),
            )
        )
    return result


def _neighbour_emphasis(sequence: list, index: int, direction: int) -> tuple[bool, bool]:
    cursor = index + direction
    while 0 <= cursor < len(sequence):
        flags = _emphasis_flags(sequence[cursor])
        if flags is not None:
            return flags
        cursor += direction
    return (False, False)


def _emphasis_flags(item: tuple) -> tuple[bool, bool] | None:
    """(every run bold, every run italic). None means 'look past this token'."""
    kind = item[0]
    if kind == "image":
        return None
    if kind == "text" and item[1].strip(" ") == "":
        return None
    if kind in {"text", "code"}:
        return (bool(item[2]), bool(item[3]))
    if kind == "link":
        return _pieces_emphasis(item[2])
    return (False, False)


def _pieces_emphasis(pieces: list) -> tuple[bool, bool]:
    flags: list[tuple[bool, bool]] = []
    for piece in pieces:
        kind = piece[0]
        if kind in {"break", "image"}:
            continue
        if kind in {"text", "code"}:
            if piece[1].strip(" ") == "":
                continue
            flags.append((bool(piece[2]), bool(piece[3])))
        elif kind == "link":
            flags.append(_pieces_emphasis(piece[2]))
    if not flags:
        return (False, False)
    return (all(bold for bold, _italic in flags), all(italic for _bold, italic in flags))


def _strip_block(text: str) -> str:
    """Trim blank lines. Keep the two spaces that encode a hard break."""
    if not text:
        return ""
    lines = text.split("\n")
    while lines and lines[0].strip() == "":
        lines.pop(0)
    while lines and lines[-1].strip() == "":
        lines.pop()
    return "\n".join(lines)


def _render_list_lines(lst: _MdList, indent: str = "") -> list[str]:
    lines: list[str] = []
    for item in lst.items:
        marker = f"{item.ordinal}." if lst.ordered else "-"
        item_lines = item.text.split("\n") if item.text else [""]
        lines.append(_list_line(f"{indent}{marker} {item_lines[0]}"))
        child_indent = indent + (" " * (len(marker) + 1))
        for extra in item_lines[1:]:
            lines.append(_list_line(f"{child_indent}{extra}"))
        for child in item.children:
            lines.extend(_render_list_lines(child, child_indent))
    return lines


def _list_line(line: str) -> str:
    if line.endswith("  "):
        return line
    return line.rstrip()


def _read_level_props(document: DocumentObject, num_id: int, ilvl: int) -> tuple[str, int]:
    """numFmt and start for one numbering level, including a startOverride."""
    try:
        numbering = document.part.numbering_part._element
    except Exception:
        return "decimal", 1
    num = None
    for candidate in wxpath(numbering, "./w:num"):
        if candidate.get(qn("w:numId")) == str(num_id):
            num = candidate
            break
    if num is None:
        return "decimal", 1
    fmt = "decimal"
    start = 1
    refs = wxpath(num, "./w:abstractNumId/@w:val")
    if refs:
        for abstract in wxpath(numbering, "./w:abstractNum"):
            if abstract.get(qn("w:abstractNumId")) != refs[0]:
                continue
            multi = wxpath(abstract, "./w:multiLevelType/@w:val")
            single = bool(multi) and multi[0] == "singleLevel"
            lvl = _lvl_with_ilvl(abstract, ilvl)
            if lvl is None and single:
                lvl = _lvl_with_ilvl(abstract, 0)
            if lvl is not None:
                fmts = wxpath(lvl, "./w:numFmt/@w:val")
                starts = wxpath(lvl, "./w:start/@w:val")
                if fmts:
                    fmt = fmts[0]
                if starts:
                    start = int(starts[0])
            break
    for override in wxpath(num, "./w:lvlOverride"):
        if override.get(qn("w:ilvl")) != str(ilvl):
            continue
        starts = wxpath(override, "./w:startOverride/@w:val")
        if starts:
            start = int(starts[0])
        lvl = override.find(qn("w:lvl"))
        if lvl is not None:
            fmts = wxpath(lvl, "./w:numFmt/@w:val")
            if fmts:
                fmt = fmts[0]
        break
    return fmt, start


def _lvl_with_ilvl(abstract, ilvl: int):
    for lvl in wxpath(abstract, "./w:lvl"):
        if lvl.get(qn("w:ilvl")) == str(ilvl):
            return lvl
    return None


def _style_name(paragraph: DocxParagraph) -> str:
    try:
        style = paragraph.style
    except Exception:
        return "Normal"
    if style is None:
        return "Normal"
    return style.name or "Normal"


def _style_list(style: str) -> tuple[bool, int] | None:
    """List Bullet 2 / List Number 3 when the paragraph has no numPr.

    Word's style number is 1-based: List Bullet 2 is ilvl 1.
    """
    name = style.strip().lower()
    for prefix, ordered in (("list number", True), ("list bullet", False)):
        if name == prefix:
            return ordered, 0
        head = prefix + " "
        if not name.startswith(head):
            continue
        tail = name[len(head) :].strip()
        if tail.isdigit():
            return ordered, max(0, int(tail) - 1)
    return None


def _code_info(paragraph: DocxParagraph) -> str | None:
    raw = paragraph._p.get(_CODE_INFO_ATTR)
    if raw is not None:
        return raw
    if _style_name(paragraph) == "Code":
        return ""
    return None


def _is_page_break_only(paragraph: DocxParagraph) -> bool:
    has_page = False
    for run in paragraph.runs:
        for br in run._r.br_lst:
            if br.type == "page":
                has_page = True
    if not has_page:
        return False
    return not paragraph.text.strip()


def _is_horizontal_rule(paragraph: DocxParagraph) -> bool:
    """Empty paragraph with a real bottom border. Text with a border is not one."""
    if paragraph.text.strip() or _is_page_break_only(paragraph):
        return False
    p_pr = paragraph._p.pPr
    if p_pr is None:
        return False
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        return False
    bottom = borders.find(qn("w:bottom"))
    if bottom is None:
        return False
    value = (bottom.get(qn("w:val")) or "").lower()
    return value not in {"", "nil", "none"}


def _is_ignorable_empty(paragraph: DocxParagraph) -> bool:
    if paragraph.text.strip():
        return False
    if _is_page_break_only(paragraph) or _is_horizontal_rule(paragraph):
        return False
    return _lone_image_alt(paragraph) is None


def _lone_image_alt(paragraph: DocxParagraph) -> str | None:
    if paragraph.text.strip():
        return None
    drawings: list[Drawing] = []
    for run in paragraph.runs:
        for item in run.iter_inner_content():
            if isinstance(item, Drawing) and item.has_picture:
                drawings.append(item)
    if len(drawings) != 1:
        return None
    return _drawing_alt(drawings[0])


def _drawing_alt(drawing: Drawing) -> str:
    values = drawing._drawing.xpath("./wp:inline/wp:docPr/@descr")
    if not values:
        values = drawing._drawing.xpath("./wp:anchor/wp:docPr/@descr")
    if values and values[0]:
        return values[0]
    titles = drawing._drawing.xpath("./wp:inline/wp:docPr/@title")
    if titles and titles[0]:
        return titles[0]
    return ""


def _drawing_name(drawing: Drawing) -> str:
    values = drawing._drawing.xpath("./wp:inline/wp:docPr/@name")
    if not values:
        values = drawing._drawing.xpath("./wp:anchor/wp:docPr/@name")
    return values[0] if values else ""


def _safe_image_relpath(value: str) -> str | None:
    """Same path md2docx will store on the picture. ``Picture 1`` has no suffix."""
    return stored_image_src(value or "")


def _fence(body: str, info: str) -> str:
    info = " ".join(info.replace("\r", " ").splitlines()).strip()
    fence = "```"
    for size in range(3, 12):
        candidate = "`" * size
        if candidate not in body and candidate not in info:
            fence = candidate
            break
    else:
        fence = "~~~"
        while fence in body:
            fence += "~"
    return f"{fence}{info}\n{body}\n{fence}"
