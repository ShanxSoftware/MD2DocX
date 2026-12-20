"""Figure numbering. Explicit numbers are kept; the rest fill the gaps."""

from __future__ import annotations

from md2docx import ConvertError
from md2docx.markdown import Block, BlockQuote, Figure, ListBlock

FIGURE_ATTR = "{https://github.com/ShanxSoftware/MD2DocX}figure"
FIGURE_TITLE_ATTR = "{https://github.com/ShanxSoftware/MD2DocX}figure-title"


def iter_figures(blocks: list[Block]) -> list[Figure]:
    """Figures in the order the body writer will emit them."""
    found: list[Figure] = []

    def walk(seq: tuple[Block, ...] | list[Block]) -> None:
        for block in seq:
            if isinstance(block, Figure):
                found.append(block)
            elif isinstance(block, ListBlock):
                for item in block.items:
                    walk(item.blocks)
            elif isinstance(block, BlockQuote):
                walk(block.blocks)

    walk(blocks)
    return found


def assign_figure_numbers(blocks: list[Block]) -> dict[int, int]:
    """Map ``id(figure)`` to the number printed in the caption.

    An explicit number is kept. Using the same explicit number twice is an
    error. A figure with no number takes the lowest positive integer that
    no figure has taken, and explicit numbers are reserved first so a later
    ``Figure 3`` is not also given to an earlier unnumbered figure.
    """
    figures = iter_figures(blocks)
    explicit: list[int] = []
    for figure in figures:
        if figure.number is None:
            continue
        if figure.number < 1:
            raise ConvertError(
                f"Figure numbers start at 1 (found {figure.number})."
            )
        explicit.append(figure.number)
    duplicates = sorted({number for number in explicit if explicit.count(number) > 1})
    if duplicates:
        listed = ", ".join(str(number) for number in duplicates)
        raise ConvertError(f"Figure number {listed} is used more than once.")
    used = set(explicit)
    nxt = 1
    assigned: dict[int, int] = {}
    for figure in figures:
        if figure.number is not None:
            assigned[id(figure)] = figure.number
            continue
        while nxt in used:
            nxt += 1
        assigned[id(figure)] = nxt
        used.add(nxt)
        nxt += 1
    return assigned


def figure_label(number: int, title: str) -> str:
    """Visible caption text. The title is italic in Word; this is the plain form."""
    title = title.strip()
    if title:
        return f"Figure {number}. {title}"
    return f"Figure {number}."
