"""CLI entry: argparse, path checks, expected vs unexpected errors.

Do not mark --input/--output as argparse `required`. That would make
`--help` and `--version` fail when used alone. Presence is checked in
validate_args() instead.
"""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from docx2md import BUG_ISSUE_URL, CliError, ConvertError, __version__
from docx2md.convert import convert

BUG_BLURB = f"""docx2md hit an unexpected error. This is a bug.

Please open an issue:
{BUG_ISSUE_URL}

Include the command, docx2md version, this traceback, and a reduced .docx
if you can (not a branded template).
"""


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx2md",
        description=(
            "Convert one Word document to Markdown and write comments JSON. "
            "Comments fidelity is required; Markdown is best-effort."
        ),
    )
    parser.add_argument(
        "--input",
        metavar="PATH",
        help="Existing .docx file.",
    )
    parser.add_argument(
        "--output",
        metavar="PATH",
        help="Destination .md path. Parent directories are created if needed.",
    )
    parser.add_argument(
        "--comments",
        metavar="PATH",
        help=(
            "Destination JSON for Word comments. Default: <output_stem>.comments.json "
            "beside the Markdown file."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"docx2md {__version__}",
    )
    return parser


def _require_path(value: str | None, flag: str) -> Path:
    if not value:
        raise CliError(f"Missing required argument {flag}.")
    return Path(value)


def validate_args(args: argparse.Namespace) -> tuple[Path, Path, Path]:
    """Return resolved paths or raise CliError (exit 2)."""
    input_docx = _require_path(args.input, "--input")
    output_md = _require_path(args.output, "--output")

    if input_docx.suffix.lower() != ".docx":
        raise CliError(f"--input must be a .docx file: {input_docx}")
    if not input_docx.is_file():
        raise CliError(f"Input not found: {input_docx}")

    if output_md.suffix.lower() != ".md":
        raise CliError(f"--output must end with .md: {output_md}")

    if args.comments:
        comments_path = Path(args.comments)
        if comments_path.suffix.lower() != ".json":
            raise CliError(f"--comments must be a .json file: {comments_path}")
    else:
        comments_path = output_md.with_name(output_md.stem + ".comments.json")

    if input_docx.resolve() == output_md.resolve():
        raise CliError("Refusing to overwrite the input path.")
    if input_docx.resolve() == comments_path.resolve():
        raise CliError("Refusing to overwrite the input path.")

    return input_docx, output_md, comments_path


def _run(argv: list[str]) -> int:
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:
        code = exc.code
        if code is None:
            return 0
        if isinstance(code, int):
            return code
        return 2

    input_docx, output_md, comments_path = validate_args(args)
    convert(
        input_docx=input_docx,
        output_md=output_md,
        comments_path=comments_path,
    )
    sys.stdout.write(str(output_md) + "\n")
    sys.stdout.write(str(comments_path) + "\n")
    return 0


def main(argv: list[str] | None = None) -> int:
    """CLI entry used by `python -m docx2md` and the `docx2md` console script."""
    argv = list(sys.argv[1:] if argv is None else argv)
    try:
        return _run(argv)
    except CliError as exc:
        sys.stderr.write(str(exc) + "\n")
        return 2
    except ConvertError as exc:
        sys.stderr.write(str(exc) + "\n")
        return 1
    except SystemExit as exc:
        code = exc.code
        if code is None:
            return 0
        if isinstance(code, int):
            return code
        sys.stderr.write(str(code) + "\n")
        return 2
    except Exception:
        traceback.print_exc(file=sys.stderr)
        sys.stderr.write("\n" + BUG_BLURB)
        return 1
