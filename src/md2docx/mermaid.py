"""Render a ```mermaid fence with a local mmdc. No CDN and no network fetch."""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path

from md2docx import ConvertError
from md2docx.figures import iter_figures
from md2docx.markdown import Block

_TIMEOUT_SECONDS = 60


def resolve_mermaid_command(explicit: str | None) -> str | None:
    """``--mermaid``, then ``MD2DOCX_MERMAID``, then ``mmdc`` on PATH."""
    if explicit and explicit.strip():
        return explicit.strip()
    env = os.environ.get("MD2DOCX_MERMAID", "").strip()
    if env:
        return env
    return shutil.which("mmdc")


def prepare_mermaid_figures(
    blocks: list[Block],
    markdown_dir: Path,
    command: str | None,
) -> dict[int, tuple[str, bytes]]:
    """Render each mermaid figure to PNG bytes and a path under ``media/``.

    Files are not written here. The converter writes them only after the
    document has been built, so a later failure leaves no half-written media.
    """
    figures = [figure for figure in iter_figures(blocks) if figure.mermaid is not None]
    if not figures:
        return {}
    if not command:
        raise ConvertError(
            "Mermaid renderer not found. Set --mermaid or MD2DOCX_MERMAID to "
            "the local mmdc program, or install mmdc on PATH. A mermaid fence "
            "is rendered or the convert fails. Use --mermaid-as-code, or the "
            "info string mermaid-code, to leave the fence as code."
        )
    if not _command_exists(command):
        raise ConvertError(
            f"Mermaid renderer not found: {command}. Set --mermaid or "
            "MD2DOCX_MERMAID to the local mmdc program."
        )
    rendered: dict[int, tuple[str, bytes]] = {}
    used: set[str] = set()
    for index, figure in enumerate(figures, start=1):
        source = figure.mermaid or ""
        if not source.strip():
            raise ConvertError("Mermaid fence is empty.")
        png = render_mermaid_png(command, source)
        relative = _plan_path(markdown_dir, index, png, used)
        used.add(relative)
        rendered[id(figure)] = (relative, png)
    return rendered


def render_mermaid_png(command: str, source: str) -> bytes:
    """Run mmdc on a temp file. The diagram source is never a shell argument."""
    with tempfile.TemporaryDirectory(prefix="md2docx-mermaid-") as tmp:
        folder = Path(tmp)
        src = folder / "diagram.mmd"
        dest = folder / "diagram.png"
        src.write_text(source, encoding="utf-8")
        argv = [command, "-i", str(src), "-o", str(dest), "-b", "white"]
        if os.name == "nt" and command.lower().endswith((".cmd", ".bat")):
            argv = ["cmd", "/c", *argv]
        try:
            completed = subprocess.run(
                argv,
                capture_output=True,
                timeout=_TIMEOUT_SECONDS,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise ConvertError(
                "Mermaid renderer timed out (mmdc, 60 seconds)."
            ) from exc
        except OSError as exc:
            raise ConvertError(f"Cannot run Mermaid renderer {command}: {exc}") from exc
        if completed.returncode != 0 or not dest.is_file():
            detail = (completed.stderr or completed.stdout or b"").decode(
                "utf-8", "replace"
            ).strip()
            tail = detail[-500:] if detail else "no output"
            raise ConvertError(f"Mermaid renderer failed ({command}): {tail}")
        png = dest.read_bytes()
    if not png.startswith(b"\x89PNG"):
        raise ConvertError(f"Mermaid renderer did not write a PNG ({command}).")
    return png


def publish_mermaid_files(
    markdown_dir: Path, rendered: dict[int, tuple[str, bytes]]
) -> list[Path]:
    """Write rendered diagrams beside the Markdown. Return paths created now."""
    created: list[Path] = []
    root = markdown_dir.resolve()
    for relative, blob in rendered.values():
        dest = (markdown_dir / relative).resolve()
        if dest != root and root not in dest.parents:
            raise ConvertError(
                f"Refusing to write Mermaid image outside the Markdown folder: {relative}"
            )
        dest.parent.mkdir(parents=True, exist_ok=True)
        if dest.exists():
            if dest.read_bytes() != blob:
                raise ConvertError(f"Mermaid image path already has different bytes: {relative}")
            continue
        dest.write_bytes(blob)
        created.append(dest)
    return created


def _plan_path(root: Path, index: int, png: bytes, used: set[str]) -> str:
    """Prefer ``media/mermaid-N.png``. Do not overwrite a different file."""
    for generation in range(1, 100):
        name = (
            f"media/mermaid-{index}.png"
            if generation == 1
            else f"media/mermaid-{index}-{generation}.png"
        )
        if name in used:
            continue
        dest = root / name
        if not dest.exists() or dest.read_bytes() == png:
            return name
    raise ConvertError(f"Could not place Mermaid image media/mermaid-{index}.png.")


def _command_exists(command: str) -> bool:
    candidate = Path(command)
    if candidate.is_file():
        return True
    return shutil.which(command) is not None
