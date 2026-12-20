"""Open template, apply Markdown blocks, save .docx."""

from __future__ import annotations

import sys
from copy import deepcopy
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Twips
from docx.text.paragraph import Paragraph as DocxParagraph
from docx.text.run import Run

from md2docx import ConvertError
from md2docx.citations import (
    Citation,
    CitationSession,
    collect_citations,
    citation_keys,
    plan_bibliography,
    resolve_options,
    split_citation_text,
    split_front_matter,
    write_zotero_pref,
)
from md2docx.fields import fill_fields, find_body_stop, load_data, wxpath
from md2docx.figures import (
    FIGURE_ATTR,
    FIGURE_TITLE_ATTR,
    assign_figure_numbers,
    figure_label,
)
from md2docx.images import resolve_image, set_alt_text, set_image_source, stored_image_src
from md2docx.markdown import (
    BibliographyMarker,
    BlockQuote,
    CodeBlock,
    Emphasis,
    Figure,
    Heading,
    Image,
    ImageSpan,
    Inline,
    InlineCode,
    Link,
    ListBlock,
    PageBreak,
    Paragraph,
    Strong,
    Table,
    Text,
    ThematicBreak,
    parse_markdown,
    plain_text,
    promote_figures,
)
from md2docx.zotero import ZoteroLibrary, load_citation_file
from md2docx.mermaid import (
    prepare_mermaid_figures,
    publish_mermaid_files,
    resolve_mermaid_command,
)
from md2docx.svg import rasterise_svg
from md2docx.styles import (
    apply_monospace,
    apply_paragraph_styles,
    caption_style_name,
    code_style_name,
    heading_style,
    load_styles_file,
    quote_style_name,
    require_styles,
    table_style_name,
)

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_EMUS_PER_TWIP = 635
_MIN_COL_DXA = 720
_LIST_LEVELS = 9
_CODE_INFO_ATTR = "{https://github.com/ShanxSoftware/MD2DocX}code-info"
_BULLET_GLYPHS = ("•", "◦", "▪")
_TEMPLATE_MAIN = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
)
_DOCUMENT_MAIN = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
)


def convert(
    *,
    template: Path,
    input_md: Path,
    output: Path,
    data_path: Path | None = None,
    warn_stream=None,
    mermaid: str | None = None,
    mermaid_as_code: bool = False,
    styles_path: Path | None = None,
    zotero: bool = False,
    bibliography_style: str | None = None,
    zotero_library: str | None = None,
    bibliography_locale: str | None = None,
    bibliography: bool = False,
    zotero_url: str | None = None,
    citations_path: Path | None = None,
    zotero_client=None,
) -> Path:
    """Convert one Markdown file into a .docx using the template.

    Parse and fill first; save only at the end so a failed convert never
    writes a half document to --output. When styles_path is set, named
    paragraph styles are created or updated on the opened document before
    Markdown is inserted. The template path is not saved. Mermaid PNGs are
    written only after the body has been built. A failure deletes the ones
    this call created.
    """
    warn_stream = sys.stderr if warn_stream is None else warn_stream
    custom_styles = load_styles_file(styles_path) if styles_path is not None else None
    source = input_md.read_text(encoding="utf-8")
    _front, body = split_front_matter(source)
    options = resolve_options(
        _front,
        zotero=zotero,
        bibliography_style=bibliography_style,
        zotero_library=zotero_library,
        bibliography_locale=bibliography_locale,
        bibliography=bibliography,
        zotero_url=zotero_url,
        citations_path=citations_path,
    )
    blocks = parse_markdown(body)
    if not mermaid_as_code:
        blocks = promote_figures(blocks, mermaid=True)
    session = _citation_session(blocks, options, zotero_client)
    figure_numbers = assign_figure_numbers(blocks)
    mermaid_pngs = prepare_mermaid_figures(
        blocks,
        input_md.parent,
        resolve_mermaid_command(mermaid),
    )
    data = load_data(data_path) if data_path is not None else None

    try:
        document = Document(str(template))
    except Exception as exc:
        raise ConvertError(f"Cannot open template {template}: {exc}") from exc

    if custom_styles is not None:
        apply_paragraph_styles(document, custom_styles)
    require_styles(document, after_styles=custom_styles is not None)
    fill_fields(document, data)
    stop, remove_stop = find_body_stop(document)
    writer = _BodyWriter(
        document,
        stop,
        warn_stream=warn_stream,
        markdown_path=input_md,
        figure_numbers=figure_numbers,
        mermaid_pngs=mermaid_pngs,
        citations=session,
    )
    for block in blocks:
        writer.render(block)
    if session is not None and session.anchor_end:
        writer.write_bibliography()
    if session is not None:
        write_zotero_pref(document, session.document_xml())
    if remove_stop:
        parent = stop.getparent()
        if parent is not None:
            parent.remove(stop)
    created = publish_mermaid_files(input_md.parent, mermaid_pngs)
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        _save_as_docx(document, output)
    except Exception:
        for path in created:
            path.unlink(missing_ok=True)
        raise
    return output


def _citation_session(blocks, options, zotero_client) -> CitationSession | None:
    """Resolve citekeys before the template is opened.

    No client is built when Zotero is off. A citation file is read in place
    of contacting Zotero.
    """
    if not options.enabled:
        return None
    citations = collect_citations(blocks)
    keys = citation_keys(citations)
    anchor_id, anchor_end = plan_bibliography(
        blocks, enabled=True, force=options.bibliography
    )
    if options.citations_path is not None:
        resolution = load_citation_file(options.citations_path, keys)
    else:
        client = zotero_client
        if client is None:
            client = ZoteroLibrary(options.origin, library=options.library)
        resolution = client.resolve(
            keys,
            style=options.style_id,
            locale=options.locale if options.locale_set else None,
        )
    session = CitationSession(
        resolution=resolution,
        style_id=options.style_id,
        locale=options.locale,
        key_order=keys,
        has_bibliography=anchor_id is not None or anchor_end,
        anchor_id=anchor_id,
        anchor_end=anchor_end,
    )
    return session


def _bibliography_style(document: DocumentObject) -> str:
    try:
        document.styles["Bibliography"]
    except KeyError:
        return "Normal"
    return "Bibliography"


def _fld_char(kind: str):
    run = OxmlElement("w:r")
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), kind)
    run.append(fld)
    return run


def _instr_chunks(instr: str, size: int = 240) -> list[str]:
    if not instr:
        return [""]
    return [instr[index : index + size] for index in range(0, len(instr), size)]


def _save_as_docx(document: DocumentObject, output: Path) -> None:
    part = document.part
    content_type = getattr(part, "content_type", "")
    if content_type == _TEMPLATE_MAIN:
        try:
            part._content_type = _DOCUMENT_MAIN
        except Exception:
            pass
    document.save(str(output))


class _BodyWriter:
    """Insert Markdown blocks immediately before `stop` (the BODY marker)."""

    def __init__(
        self,
        document: DocumentObject,
        stop,
        *,
        warn_stream,
        markdown_path: Path,
        figure_numbers: dict[int, int] | None = None,
        mermaid_pngs: dict[int, tuple[str, bytes]] | None = None,
        citations: CitationSession | None = None,
    ) -> None:
        self.document = document
        self.stop = stop
        self.warn_stream = warn_stream
        self.markdown_path = markdown_path
        self._figure_numbers = figure_numbers or {}
        self._mermaid_pngs = mermaid_pngs or {}
        self._citations = citations
        self._quote_warned = False
        self._figure_caption_warned = False
        self._bullet_num_id = _ensure_bullet_numbering(document)
        self._landscape_open = False
        self._saved_sectpr = None

    def render(self, block, *, list_level: int = 0) -> None:
        if not isinstance(block, Table):
            self._close_landscape_section()
        if isinstance(block, Heading):
            paragraph = self._paragraph(heading_style(block.level))
            self._inlines(paragraph, block.inlines)
            self._bibliography_here(block)
        elif isinstance(block, Paragraph):
            paragraph = self._paragraph("Normal")
            self._inlines(paragraph, block.inlines)
        elif isinstance(block, BlockQuote):
            self._quote(block)
        elif isinstance(block, ListBlock):
            self._list(block, level=list_level)
        elif isinstance(block, Table):
            self._table(block)
        elif isinstance(block, CodeBlock):
            self._code(block)
        elif isinstance(block, Image):
            self._image(block)
        elif isinstance(block, Figure):
            self._figure(block)
        elif isinstance(block, ThematicBreak):
            self._thematic_break()
        elif isinstance(block, PageBreak):
            self._page_break()
        elif isinstance(block, BibliographyMarker):
            self._bibliography_here(block)
        else:
            raise ConvertError(f"Unsupported Markdown block: {type(block).__name__}.")

    def _page_break(self) -> None:
        paragraph = self._paragraph("Normal")
        paragraph.add_run().add_break(WD_BREAK.PAGE)

    def _bibliography_here(self, block) -> None:
        session = self._citations
        if session is None or session.anchor_id != id(block):
            return
        self.write_bibliography()

    def write_bibliography(self) -> None:
        session = self._citations
        if session is None:
            return
        paragraph = self._paragraph(_bibliography_style(self.document))
        self._append_field(
            paragraph._p,
            paragraph,
            session.bibliography_instr(),
            session.bibliography_display(),
            bold=False,
            italic=False,
        )

    def _paragraph(self, style: str | None) -> DocxParagraph:
        new_p = OxmlElement("w:p")
        self.stop.addprevious(new_p)
        paragraph = DocxParagraph(new_p, self.document)
        if style:
            paragraph.style = style
        return paragraph

    def _quote(self, block: BlockQuote) -> None:
        style, missing = quote_style_name(self.document)
        if missing and not self._quote_warned:
            self.warn_stream.write(
                "Warning: template has no Quote style; block quotes use Normal.\n"
            )
            self._quote_warned = True
        for child in block.blocks:
            if isinstance(child, Paragraph):
                paragraph = self._paragraph(style)
                self._inlines(paragraph, child.inlines)
            else:
                self.render(child)

    def _thematic_break(self) -> None:
        paragraph = self._paragraph("Normal")
        p_pr = paragraph._p.get_or_add_pPr()
        border = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "12")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "auto")
        border.append(bottom)
        p_pr.append(border)

    def _list(self, block: ListBlock, *, level: int, ordered_num_id: int | None = None) -> None:
        if level >= _LIST_LEVELS:
            raise ConvertError(
                "Lists nested deeper than nine levels are not supported. "
                "Word numbering stops at level 9."
            )
        if block.ordered:
            numbering = self.document.part.numbering_part._element
            if ordered_num_id is not None and _level_start(numbering, ordered_num_id, level) == block.start:
                num_id = ordered_num_id
            else:
                num_id = _append_ordered_num(numbering, level, block.start)
            child_ordered_num: int | None = num_id
        else:
            num_id = self._bullet_num_id
            child_ordered_num = None
        for item in block.items:
            for child in item.blocks:
                if isinstance(child, Paragraph):
                    paragraph = self._paragraph("Normal")
                    _apply_numbering(paragraph, num_id=num_id, ilvl=level)
                    self._inlines(paragraph, child.inlines)
                elif isinstance(child, ListBlock):
                    self._list(
                        child,
                        level=level + 1,
                        ordered_num_id=child_ordered_num if child.ordered else None,
                    )
                else:
                    self.render(child, list_level=level)

    def _table(self, block: Table) -> None:
        header = list(block.header)
        rows = list(block.rows)
        n_cols = max(
            [len(header), *(len(row) for row in rows)],
            default=0,
        )
        if n_cols == 0:
            return
        if self._needs_landscape(n_cols):
            self._open_landscape_section()
        else:
            self._close_landscape_section()
        n_rows = (1 if header else 0) + len(rows)
        table = self.document.add_table(rows=n_rows, cols=n_cols)
        style = table_style_name(self.document)
        if style:
            try:
                table.style = style
            except ValueError:
                pass
        self.stop.addprevious(table._tbl)
        all_rows: list[tuple[tuple, ...]] = []
        if header:
            all_rows.append(tuple(header))
        all_rows.extend(rows)
        for r_idx, row in enumerate(all_rows):
            for c_idx in range(n_cols):
                cell = table.cell(r_idx, c_idx)
                paragraph = cell.paragraphs[0]
                paragraph.text = ""
                if c_idx < len(row):
                    self._inlines(paragraph, row[c_idx])
        _constrain_table(
            table,
            self._active_content_width(),
            _table_column_weights(all_rows, n_cols),
        )

    def _code(self, block: CodeBlock) -> None:
        style = code_style_name(self.document) or "Normal"
        paragraph = self._paragraph(style)
        paragraph._p.set(_CODE_INFO_ATTR, block.info or "")
        lines = block.text.split("\n") if block.text else [""]
        for index, line in enumerate(lines):
            run = paragraph.add_run(line)
            if code_style_name(self.document) is None:
                apply_monospace(run)
            if index < len(lines) - 1:
                run.add_break()

    def _image(self, block: Image) -> None:
        paragraph = self._paragraph("Normal")
        self._write_picture(paragraph._p, paragraph, block.src, block.alt)
        caption = caption_style_name(self.document)
        if caption and block.alt:
            cap = self._paragraph(caption)
            if self._citations is not None:
                self._write_text(
                    cap._p, cap, block.alt, bold=False, italic=False, monospace=False
                )
            else:
                cap.add_run(block.alt)

    def _figure(self, block: Figure) -> None:
        number = self._figure_numbers.get(id(block))
        if number is None:
            raise ConvertError("Figure is missing a number.")
        label = figure_label(number, block.title)
        alt = block.alt.strip() or label
        paragraph = self._paragraph("Normal")
        if block.mermaid is not None:
            rendered = self._mermaid_pngs.get(id(block))
            if rendered is None:
                raise ConvertError("Mermaid figure was not rendered.")
            relative, png = rendered
            self._insert_picture(paragraph._p, paragraph, BytesIO(png), alt, relative)
        else:
            self._write_picture(paragraph._p, paragraph, block.src, alt)
        self._write_figure_caption(number, block.title, label)

    def _write_figure_caption(self, number: int, title: str, label: str) -> None:
        style = caption_style_name(self.document)
        if style is None:
            style = "Normal"
            if not self._figure_caption_warned:
                self.warn_stream.write(
                    "Warning: template has no Caption style; figure captions use Normal.\n"
                )
                self._figure_caption_warned = True
        paragraph = self._paragraph(style)
        paragraph._p.set(FIGURE_ATTR, str(number))
        paragraph._p.set(FIGURE_TITLE_ATTR, title.strip())
        label_run = paragraph.add_run(f"Figure {number}")
        label_run.bold = True
        tail = label[len(f"Figure {number}") :]
        cited = self._citations is not None and any(
            isinstance(piece, Citation) for piece in split_citation_text(title)
        )
        if cited:
            self._write_text(
                paragraph._p, paragraph, tail, bold=False, italic=True, monospace=False
            )
        else:
            tail_run = paragraph.add_run(tail)
            tail_run.italic = True

    def _inlines(self, paragraph: DocxParagraph, inlines: tuple[Inline, ...], *, bold: bool = False, italic: bool = False) -> None:
        self._write_inlines(paragraph._p, paragraph, inlines, bold=bold, italic=italic)

    def _write_inlines(self, container, paragraph: DocxParagraph, inlines: tuple[Inline, ...], *, bold: bool, italic: bool) -> None:
        for node in inlines:
            if isinstance(node, Text):
                self._write_text(container, paragraph, node.text, bold=bold, italic=italic, monospace=False)
            elif isinstance(node, Strong):
                self._write_inlines(container, paragraph, node.children, bold=True, italic=italic)
            elif isinstance(node, Emphasis):
                self._write_inlines(container, paragraph, node.children, bold=bold, italic=True)
            elif isinstance(node, InlineCode):
                self._write_text(container, paragraph, node.text, bold=bold, italic=italic, monospace=True)
            elif isinstance(node, ImageSpan):
                self._write_picture(container, paragraph, node.src, node.alt)
            elif isinstance(node, Link):
                self._write_link(container, paragraph, node.href, node.children, bold=bold, italic=italic)
            else:
                raise ConvertError(f"Unsupported Markdown inline: {type(node).__name__}.")

    def _write_text(self, container, paragraph: DocxParagraph, text: str, *, bold: bool, italic: bool, monospace: bool) -> None:
        if self._citations is not None and not monospace:
            pieces = split_citation_text(text)
            if any(isinstance(piece, Citation) for piece in pieces):
                for piece in pieces:
                    if isinstance(piece, str):
                        self._write_plain_text(
                            container, paragraph, piece, bold=bold, italic=italic, monospace=False
                        )
                    else:
                        self._append_field(
                            container,
                            paragraph,
                            self._citations.citation_instr(piece),
                            self._citations.citation_display(piece),
                            bold=bold,
                            italic=italic,
                        )
                return
        self._write_plain_text(
            container, paragraph, text, bold=bold, italic=italic, monospace=monospace
        )

    def _write_plain_text(self, container, paragraph: DocxParagraph, text: str, *, bold: bool, italic: bool, monospace: bool) -> None:
        parts = text.split("\n")
        for index, part in enumerate(parts):
            if part:
                run = self._new_run(container, paragraph)
                run.text = part
                self._style_run(run, bold=bold, italic=italic, monospace=monospace)
            if index < len(parts) - 1:
                run = self._new_run(container, paragraph)
                self._style_run(run, bold=bold, italic=italic, monospace=monospace)
                run.add_break(WD_BREAK.LINE)

    def _write_link(self, container, paragraph: DocxParagraph, href: str, children: tuple[Inline, ...], *, bold: bool, italic: bool) -> None:
        if not href:
            self._write_inlines(container, paragraph, children, bold=bold, italic=italic)
            return
        link = OxmlElement("w:hyperlink")
        link.set(qn("r:id"), paragraph.part.relate_to(href, RT.HYPERLINK, is_external=True))
        container.append(link)
        self._write_inlines(link, paragraph, children, bold=bold, italic=italic)

    def _write_picture(self, container, paragraph: DocxParagraph, src: str, alt: str) -> None:
        path = resolve_image(src, self.markdown_path)
        stored = stored_image_src(src) or src
        if path.suffix.lower() == ".svg":
            png = rasterise_svg(path)
            self._insert_picture(container, paragraph, BytesIO(png), alt, stored)
            return
        self._insert_picture(container, paragraph, str(path), alt, stored)

    def _insert_picture(self, container, paragraph: DocxParagraph, image, alt: str, src: str) -> None:
        run = self._new_run(container, paragraph)
        try:
            run.add_picture(image, width=self._active_content_width())
        except ConvertError:
            raise
        except Exception as exc:
            raise ConvertError(f"Cannot insert image {src}: {exc}") from exc
        set_alt_text(run, alt)
        set_image_source(run, src)

    def _append_field(
        self,
        container,
        paragraph: DocxParagraph,
        instr: str,
        result: str,
        *,
        bold: bool,
        italic: bool,
    ) -> None:
        container.append(_fld_char("begin"))
        for chunk in _instr_chunks(instr):
            run = self._new_run(container, paragraph)
            text = OxmlElement("w:instrText")
            text.set(qn("xml:space"), "preserve")
            text.text = chunk
            run._r.append(text)
        container.append(_fld_char("separate"))
        if result:
            self._write_plain_text(
                container, paragraph, result, bold=bold, italic=italic, monospace=False
            )
        else:
            self._new_run(container, paragraph)
        container.append(_fld_char("end"))

    def _new_run(self, container, paragraph: DocxParagraph) -> Run:
        element = OxmlElement("w:r")
        container.append(element)
        return Run(element, paragraph)

    def _style_run(self, run: Run, *, bold: bool, italic: bool, monospace: bool) -> None:
        if bold:
            run.bold = True
        if italic:
            run.italic = True
        if monospace:
            apply_monospace(run)

    def _active_sectpr(self):
        return _body_sectpr(self.document)

    def _active_content_width(self) -> Emu:
        return Emu(_content_dxa(self._active_sectpr()) * _EMUS_PER_TWIP)

    def _needs_landscape(self, n_cols: int) -> bool:
        if n_cols < 1:
            return False
        if self._landscape_open and self._saved_sectpr is not None:
            portrait_dxa = _content_dxa(self._saved_sectpr)
            landscape_dxa = _content_dxa(self._active_sectpr())
            return landscape_dxa > portrait_dxa and n_cols * _MIN_COL_DXA > portrait_dxa
        current = self._active_sectpr()
        current_dxa = _content_dxa(current)
        wider_dxa = _swapped_content_dxa(current)
        return wider_dxa > current_dxa and n_cols * _MIN_COL_DXA > current_dxa

    def _open_landscape_section(self) -> None:
        """Start a landscape section for the table that follows.

        A paragraph `w:sectPr` describes the section that *ends* at that
        paragraph, not the section after it. Content before the table keeps
        the previous page setup on that break. The body `sectPr` is then
        swapped to landscape so the table sits on the wider page. The next
        block that does not need the width calls `_close_landscape_section`.
        If the table is the last block, the body stays landscape and Word
        does not add a blank portrait page.
        """
        if self._landscape_open:
            return
        body = self.document.element.body
        original = _body_sectpr(self.document)
        if _has_content_before(self.stop):
            previous = deepcopy(original)
            _set_section_type(previous, "nextPage")
            self.stop.addprevious(_paragraph_ending_section(previous))
        landscape = deepcopy(original)
        _set_section_type(landscape, "nextPage")
        _make_landscape(landscape)
        body.replace(original, landscape)
        self._saved_sectpr = original
        self._landscape_open = True

    def _close_landscape_section(self) -> None:
        if not self._landscape_open or self._saved_sectpr is None:
            return
        body = self.document.element.body
        landscape = _body_sectpr(self.document)
        closer = deepcopy(landscape)
        _set_section_type(closer, "nextPage")
        self.stop.addprevious(_paragraph_ending_section(closer))
        body.replace(landscape, self._saved_sectpr)
        self._saved_sectpr = None
        self._landscape_open = False


def _apply_numbering(paragraph: DocxParagraph, *, num_id: int, ilvl: int) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    ilvl_el = OxmlElement("w:ilvl")
    ilvl_el.set(qn("w:val"), str(ilvl))
    num_id_el = OxmlElement("w:numId")
    num_id_el.set(qn("w:val"), str(num_id))
    numPr.append(ilvl_el)
    numPr.append(num_id_el)
    pPr.append(numPr)


def _ensure_bullet_numbering(document: DocumentObject) -> int:
    """Return a numId whose levels 0–8 are bullets.

    Templates ship a singleLevel bullet that only defines ilvl 0. A nested
    item on that numId has no level of its own, and docx2md then reads the
    missing format as decimal (``1.``). Reuse a definition only when every
    level is already a bullet.
    """
    numbering = document.part.numbering_part._element
    bullet_id = _find_multilevel_bullet_num(numbering)
    if bullet_id is not None:
        return bullet_id
    max_abs, max_num = _numbering_max_ids(numbering)
    max_abs += 1
    max_num += 1
    _append_abstract(numbering, max_abs, kind="bullet")
    _append_num(numbering, max_num, max_abs)
    return max_num


def _append_ordered_num(numbering, ilvl: int, start: int) -> int:
    """New numId whose `ilvl` begins at `start`. Nested levels use decimal too."""
    max_abs, max_num = _numbering_max_ids(numbering)
    max_abs += 1
    max_num += 1
    _append_abstract(numbering, max_abs, kind="decimal", starts={ilvl: max(start, 1)})
    _append_num(numbering, max_num, max_abs)
    return max_num


def _level_start(numbering, num_id: int, ilvl: int) -> int | None:
    num = _find_num_element(numbering, num_id)
    if num is None:
        return None
    for override in wxpath(num, "./w:lvlOverride"):
        if override.get(qn("w:ilvl")) != str(ilvl):
            continue
        values = wxpath(override, "./w:startOverride/@w:val")
        if values:
            return int(values[0])
    refs = wxpath(num, "./w:abstractNumId/@w:val")
    if not refs:
        return None
    abstract = _find_abstract_element(numbering, refs[0])
    if abstract is None:
        return None
    lvl = _find_lvl_element(abstract, ilvl)
    if lvl is None:
        return None
    values = wxpath(lvl, "./w:start/@w:val")
    return int(values[0]) if values else 1


def _find_num_element(numbering, num_id: int):
    for num in wxpath(numbering, "./w:num"):
        if num.get(qn("w:numId")) == str(num_id):
            return num
    return None


def _find_abstract_element(numbering, abstract_id: str):
    for abstract in wxpath(numbering, "./w:abstractNum"):
        if abstract.get(qn("w:abstractNumId")) == str(abstract_id):
            return abstract
    return None


def _find_lvl_element(abstract, ilvl: int):
    for lvl in wxpath(abstract, "./w:lvl"):
        if lvl.get(qn("w:ilvl")) == str(ilvl):
            return lvl
    return None


def _numbering_max_ids(numbering) -> tuple[int, int]:
    abstracts = [int(v) for v in wxpath(numbering, "./w:abstractNum/@w:abstractNumId")]
    nums = [int(v) for v in wxpath(numbering, "./w:num/@w:numId")]
    return max(abstracts, default=0), max(nums, default=0)


def _find_multilevel_bullet_num(numbering) -> int | None:
    needed = set(range(_LIST_LEVELS))
    for abstract in wxpath(numbering, "./w:abstractNum"):
        if not needed <= _bullet_levels(abstract):
            continue
        abs_id = abstract.get(qn("w:abstractNumId"))
        for num in wxpath(numbering, "./w:num"):
            ref = wxpath(num, "./w:abstractNumId/@w:val")
            if ref and ref[0] == abs_id:
                return int(num.get(qn("w:numId")))
    return None


def _bullet_levels(abstract) -> set[int]:
    found: set[int] = set()
    for lvl in wxpath(abstract, "./w:lvl"):
        raw = lvl.get(qn("w:ilvl"))
        fmts = wxpath(lvl, "./w:numFmt/@w:val")
        if raw is None or not fmts or fmts[0] not in {"bullet", "none"}:
            continue
        found.add(int(raw))
    return found


def _append_abstract(
    numbering, abstract_id: int, *, kind: str, starts: dict[int, int] | None = None
) -> None:
    starts = starts or {}
    if kind == "bullet":
        levels = [
            _lvl_xml(i, "bullet", _BULLET_GLYPHS[i % len(_BULLET_GLYPHS)])
            for i in range(_LIST_LEVELS)
        ]
    else:
        levels = [
            _lvl_xml(i, "decimal", f"%{i + 1}.", start=starts.get(i, 1))
            for i in range(_LIST_LEVELS)
        ]
    xml = (
        f'<w:abstractNum xmlns:w="{_W_NS}" w:abstractNumId="{abstract_id}">'
        '<w:multiLevelType w:val="multilevel"/>'
        + "".join(levels)
        + "</w:abstractNum>"
    )
    element = parse_xml(xml)
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(element)
    else:
        numbering.append(element)


def _append_num(numbering, num_id: int, abstract_id: int) -> None:
    xml = (
        f'<w:num xmlns:w="{_W_NS}" w:numId="{num_id}">'
        f'<w:abstractNumId w:val="{abstract_id}"/>'
        "</w:num>"
    )
    numbering.append(parse_xml(xml))


def _lvl_xml(ilvl: int, num_fmt: str, lvl_text: str, start: int = 1) -> str:
    left = 720 * (ilvl + 1)
    text = (
        lvl_text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )
    return (
        f'<w:lvl w:ilvl="{ilvl}">'
        f'<w:start w:val="{start}"/>'
        f'<w:numFmt w:val="{num_fmt}"/>'
        f'<w:lvlText w:val="{text}"/>'
        '<w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr>'
        "</w:lvl>"
    )


def _body_sectpr(document: DocumentObject):
    sect = document.element.body.find(qn("w:sectPr"))
    if sect is None:
        raise ConvertError("Template is missing a section. Cannot insert Markdown.")
    return sect


def _dxa_attr(element, name: str) -> int:
    if element is None:
        return 0
    raw = element.get(qn(name))
    return int(raw) if raw else 0


def _content_dxa(sectpr) -> int:
    pg_sz = sectpr.find(qn("w:pgSz"))
    pg_mar = sectpr.find(qn("w:pgMar"))
    return _dxa_attr(pg_sz, "w:w") - _dxa_attr(pg_mar, "w:left") - _dxa_attr(pg_mar, "w:right")


def _swapped_content_dxa(sectpr) -> int:
    """Content width if page width and height were exchanged. Margins stay put."""
    pg_sz = sectpr.find(qn("w:pgSz"))
    pg_mar = sectpr.find(qn("w:pgMar"))
    return _dxa_attr(pg_sz, "w:h") - _dxa_attr(pg_mar, "w:left") - _dxa_attr(pg_mar, "w:right")


def _set_section_type(sectpr, value: str) -> None:
    typ = sectpr.find(qn("w:type"))
    if typ is None:
        typ = OxmlElement("w:type")
        sectpr.insert(0, typ)
    typ.set(qn("w:val"), value)


def _make_landscape(sectpr) -> None:
    pg_sz = sectpr.find(qn("w:pgSz"))
    if pg_sz is None:
        raise ConvertError("Template section has no page size.")
    width = _dxa_attr(pg_sz, "w:w")
    height = _dxa_attr(pg_sz, "w:h")
    pg_sz.set(qn("w:w"), str(height))
    pg_sz.set(qn("w:h"), str(width))
    pg_sz.set(qn("w:orient"), "landscape")


def _paragraph_ending_section(sectpr):
    paragraph = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    p_pr.append(sectpr)
    paragraph.append(p_pr)
    return paragraph


def _has_content_before(stop) -> bool:
    """True when a section break is needed so earlier body text stays put.

    The styles-only empty paragraph that marks the insertion point does not
    count: breaking before it would leave a blank first page.
    """
    parent = stop.getparent()
    if parent is None:
        return False
    for child in parent.iterchildren():
        if child is stop:
            return False
        if child.tag == qn("w:sectPr"):
            continue
        if child.tag == qn("w:p"):
            text = "".join(child.itertext()).strip()
            p_pr = child.find(qn("w:pPr"))
            has_break = p_pr is not None and p_pr.find(qn("w:sectPr")) is not None
            if text or has_break:
                return True
            continue
        return True
    return False


def _table_column_weights(
    rows: list[tuple[tuple[Inline, ...], ...]], n_cols: int
) -> list[int]:
    weights = [1] * n_cols
    for row in rows:
        for index in range(n_cols):
            if index < len(row):
                weights[index] += max(len(plain_text(row[index])), 1)
            else:
                weights[index] += 1
    return weights


def _column_widths_dxa(weights: list[int], total_dxa: int) -> list[int]:
    n_cols = len(weights)
    if n_cols == 0:
        return []
    if n_cols == 1:
        return [total_dxa]
    safe = [max(int(weight), 1) for weight in weights]
    raw_sum = sum(safe)
    widths = [max(1, (total_dxa * weight) // raw_sum) for weight in safe]
    widths[-1] = total_dxa - sum(widths[:-1])
    if widths[-1] < 1:
        base = total_dxa // n_cols
        widths = [base] * n_cols
        widths[-1] = total_dxa - base * (n_cols - 1)
    return widths


def _constrain_table(table, width, weights: list[int]) -> None:
    """Pin table and columns to the template content width (dxa / EMU)."""
    n_cols = len(table.columns)
    if n_cols == 0:
        return
    total_dxa = max(int(width) // _EMUS_PER_TWIP, n_cols)
    col_dxa = _column_widths_dxa(weights, total_dxa)

    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    table.autofit = False

    for index, dxa in enumerate(col_dxa):
        table.columns[index].width = Twips(dxa)
    for row in table.rows:
        for index, tc in enumerate(row._tr.tc_lst):
            if index < len(col_dxa):
                tc.width = Twips(col_dxa[index])
            no_wrap = tc.tcPr.find(qn("w:noWrap")) if tc.tcPr is not None else None
            if no_wrap is not None:
                tc.tcPr.remove(no_wrap)
