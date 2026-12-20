"""MD2DocX — deterministic Markdown to Word conversion.

Public exceptions: CliError (exit 2), ConvertError (exit 1). Unexpected
exceptions are handled in cli.main and point at BUG_ISSUE_URL.
"""

from __future__ import annotations

__version__ = "0.1.0"

BUG_ISSUE_URL = "https://github.com/ShanxSoftware/MD2DocX/issues/new?template=bug.yml"


class CliError(Exception):
    """Path or argument error. CLI exits 2."""


class ConvertError(Exception):
    """Conversion error. CLI exits 1. Not a product bug."""
