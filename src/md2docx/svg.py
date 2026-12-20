"""Rasterise a local SVG to PNG. No network fetches.

The first backend that is installed is used. Render failures are not hidden
behind a later backend: a present tool that cannot read the file is an error.
"""

from __future__ import annotations

import os
import shutil
import subprocess
from io import BytesIO
from pathlib import Path

from md2docx import ConvertError

_PNG = b"\x89PNG\r\n\x1a\n"


def rasterise_svg(path: Path) -> bytes:
    """Return PNG bytes for ``path``. Exit-style error if no rasteriser exists."""
    installed = False
    failures: list[str] = []
    for backend in _BACKENDS:
        try:
            png = backend(path)
        except ConvertError:
            raise
        except Exception as exc:
            installed = True
            failures.append(f"{backend.__name__}: {exc}")
            continue
        if png is None:
            continue
        installed = True
        if not png.startswith(_PNG):
            failures.append(f"{backend.__name__}: output was not a PNG")
            continue
        return png
    if not installed:
        raise ConvertError(
            "SVG rasteriser not found. Install svglib, reportlab, rlPyCairo, "
            "and pycairo (pip install -e \".[svg]\"), or install cairosvg where "
            "Cairo is available, or put rsvg-convert on PATH (MD2DOCX_RSVG). "
            f"Cannot rasterise {path}."
        )
    detail = "; ".join(failures)
    raise ConvertError(f"Cannot rasterise SVG {path}. {detail}")


def _cairosvg(path: Path) -> bytes | None:
    try:
        import cairosvg
    except Exception:
        return None
    try:
        png = cairosvg.svg2png(url=str(path))
    except Exception as exc:
        raise ConvertError(f"Cannot rasterise SVG {path} with cairosvg: {exc}") from exc
    return png


def _rsvg(path: Path) -> bytes | None:
    configured = os.environ.get("MD2DOCX_RSVG", "").strip()
    command = configured or shutil.which("rsvg-convert")
    if not command:
        return None
    if not _command_exists(command):
        raise ConvertError(
            f"SVG rasteriser not found: {command}. "
            "MD2DOCX_RSVG should point at rsvg-convert."
        )
    from tempfile import TemporaryDirectory

    with TemporaryDirectory(prefix="md2docx-svg-") as tmp:
        dest = Path(tmp) / "figure.png"
        argv = [command, "-o", str(dest), str(path)]
        if os.name == "nt" and command.lower().endswith((".cmd", ".bat")):
            argv = ["cmd", "/c", *argv]
        try:
            completed = subprocess.run(
                argv,
                capture_output=True,
                timeout=60,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise ConvertError(
                f"SVG rasteriser timed out (rsvg-convert): {path}."
            ) from exc
        except OSError as exc:
            raise ConvertError(f"Cannot run SVG rasteriser {command}: {exc}") from exc
        if completed.returncode != 0 or not dest.is_file():
            detail = (completed.stderr or completed.stdout or b"").decode(
                "utf-8", "replace"
            ).strip()
            tail = detail[-500:] if detail else "no output"
            raise ConvertError(f"Cannot rasterise SVG {path} with rsvg-convert: {tail}")
        return dest.read_bytes()


def _svglib(path: Path) -> bytes | None:
    try:
        from reportlab.graphics import renderPM
        from svglib.svglib import svg2rlg
    except Exception:
        return None
    drawing = svg2rlg(str(path))
    if drawing is None:
        raise ConvertError(f"Cannot rasterise SVG {path}: the file could not be read.")
    buffer = BytesIO()
    try:
        renderPM.drawToFile(drawing, buffer, fmt="PNG")
    except Exception as exc:
        raise ConvertError(f"Cannot rasterise SVG {path} with svglib: {exc}") from exc
    return buffer.getvalue()


def _command_exists(command: str) -> bool:
    candidate = Path(command)
    if candidate.is_file():
        return True
    return shutil.which(command) is not None


_BACKENDS = (_cairosvg, _rsvg, _svglib)
