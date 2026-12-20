"""docx2md — Word to Markdown plus comments JSON.

Same exception family as md2docx: CliError (exit 2), ConvertError (exit 1).
"""

from __future__ import annotations

from md2docx import BUG_ISSUE_URL, CliError, ConvertError

__version__ = "0.1.0"

__all__ = ["BUG_ISSUE_URL", "CliError", "ConvertError", "__version__"]
