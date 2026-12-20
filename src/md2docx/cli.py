"""CLI entry: argparse, path checks, expected vs unexpected errors.

Do not mark --template/--input/--output as argparse `required`. That would
make `--help` and `--version` fail when used alone. Presence is checked in
validate_args() instead.
"""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from md2docx import BUG_ISSUE_URL, CliError, ConvertError, __version__
from md2docx.convert import convert

BUG_BLURB = f"""md2docx hit an unexpected error. This is a bug.

Please open an issue:
{BUG_ISSUE_URL}

Include the command, md2docx version, this traceback, the template name
(not a branded .dotx file), and a reduced Markdown sample if you can.
"""


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="md2docx",
        description=(
            "Convert one Markdown file to a Word document using a branded .dotx "
            "or .docx template. No model in the loop."
        ),
    )
    parser.add_argument(
        "--template",
        metavar="PATH",
        help="Existing .dotx or .docx brand file. Never overwritten.",
    )
    parser.add_argument(
        "--input",
        metavar="PATH",
        help="Existing Markdown file.",
    )
    parser.add_argument(
        "--output",
        metavar="PATH",
        help="Destination .docx path. Parent directories are created if needed.",
    )
    parser.add_argument(
        "--data",
        metavar="PATH",
        help=(
            "Optional JSON object of template field values. Keys match content-"
            "control Tags (or {{KEY}} tokens). Required when the template has fields."
        ),
    )
    parser.add_argument(
        "--styles",
        metavar="PATH",
        help=(
            "Optional JSON file of paragraph styles (for example pack.styles.json). "
            "Creates or updates named styles on the opened document before Markdown "
            "is inserted. The template file is left unchanged. Pass the same file "
            "on the next convert; the Markdown does not store it."
        ),
    )
    parser.add_argument(
        "--zotero",
        action="store_true",
        help=(
            "Resolve pandoc-style [@citekey] citations against local Zotero "
            "or Better BibTeX and write Zotero Word fields. Omit it and the "
            "convert does not contact Zotero. Do not combine with --citations."
        ),
    )
    parser.add_argument(
        "--citations",
        metavar="PATH",
        help=(
            "JSON file of citation items (for example paper.citations.json). "
            "Writes Zotero Word fields from those items. Does not contact "
            "Zotero and does not use an API key. Do not combine with --zotero."
        ),
    )
    parser.add_argument(
        "--bibliography-style",
        metavar="STYLE",
        help=(
            "Bibliography style when --zotero or --citations is on. Default apa. "
            "A short id (apa), a file name (apa.csl), or a Zotero style URI."
        ),
    )
    parser.add_argument(
        "--bibliography-locale",
        metavar="LOCALE",
        help=(
            "Citation locale when --zotero or --citations is on. Default en-US. "
            "Stored on the document. Passed to Zotero only for --zotero."
        ),
    )
    parser.add_argument(
        "--bibliography",
        action="store_true",
        help=(
            "Insert a Zotero bibliography at the end when --zotero or --citations "
            "is on and the Markdown has no bibliography marker."
        ),
    )
    parser.add_argument(
        "--zotero-library",
        metavar="NAME",
        help=(
            "Personal library name or id for --zotero. "
            "Overrides MD2DOCX_ZOTERO_LIBRARY. Group libraries need Better BibTeX."
        ),
    )
    parser.add_argument(
        "--zotero-url",
        metavar="URL",
        help=(
            "Local Zotero origin. Default http://127.0.0.1:23119 "
            "(or MD2DOCX_ZOTERO_URL). Loopback addresses only."
        ),
    )
    parser.add_argument(
        "--mermaid",
        metavar="PATH",
        help=(
            "Local mmdc program for mermaid fences. Overrides MD2DOCX_MERMAID. "
            "When omitted, mmdc on PATH is used. A mermaid fence fails the "
            "convert when no renderer is available."
        ),
    )
    parser.add_argument(
        "--mermaid-as-code",
        action="store_true",
        help=(
            "Leave mermaid fences as code. The info string mermaid-code does "
            "the same for one fence and is kept on a round trip."
        ),
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"md2docx {__version__}",
    )
    return parser


def _require_path(value: str | None, flag: str) -> Path:
    if not value:
        raise CliError(f"Missing required argument {flag}.")
    return Path(value)


def validate_args(
    args: argparse.Namespace,
) -> tuple[Path, Path, Path, Path | None, Path | None, Path | None]:
    """Return resolved paths or raise CliError (exit 2)."""
    template = _require_path(args.template, "--template")
    input_md = _require_path(args.input, "--input")
    output = _require_path(args.output, "--output")
    data_path = Path(args.data) if args.data else None
    styles_path = Path(args.styles) if args.styles else None
    citations_path = Path(args.citations) if args.citations else None

    if template.suffix.lower() not in {".dotx", ".docx"}:
        raise CliError(f"--template must be a .dotx or .docx file: {template}")
    if not template.is_file():
        raise CliError(f"Template not found: {template}")

    if input_md.suffix.lower() != ".md":
        raise CliError(f"--input must be a .md file: {input_md}")
    if not input_md.is_file():
        raise CliError(f"Input not found: {input_md}")

    if output.suffix.lower() != ".docx":
        raise CliError(f"--output must end with .docx: {output}")

    if template.resolve() == output.resolve():
        raise CliError("Refusing to overwrite the template path.")

    if data_path is not None:
        if data_path.suffix.lower() != ".json":
            raise CliError(f"--data must be a .json file: {data_path}")
        if not data_path.is_file():
            raise CliError(f"JSON data file not found: {data_path}")

    if styles_path is not None:
        if styles_path.suffix.lower() != ".json":
            raise CliError(
                "--styles must be a .json file (for example pack.styles.json): "
                f"{styles_path}"
            )
        if not styles_path.exists():
            raise CliError(f"Styles file not found: {styles_path}")
        if not styles_path.is_file():
            raise CliError(f"--styles must be a file: {styles_path}")

    if citations_path is not None:
        if citations_path.suffix.lower() != ".json":
            raise CliError(
                "--citations must be a .json file (for example paper.citations.json): "
                f"{citations_path}"
            )
        if not citations_path.exists():
            raise CliError(f"Citation file not found: {citations_path}")
        if not citations_path.is_file():
            raise CliError(f"--citations must be a file: {citations_path}")

    return template, input_md, output, data_path, styles_path, citations_path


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

    template, input_md, output, data_path, styles_path, citations_path = validate_args(args)
    convert(
        template=template,
        input_md=input_md,
        output=output,
        data_path=data_path,
        mermaid=args.mermaid,
        mermaid_as_code=bool(args.mermaid_as_code),
        styles_path=styles_path,
        zotero=bool(args.zotero),
        bibliography_style=args.bibliography_style,
        zotero_library=args.zotero_library,
        bibliography_locale=args.bibliography_locale,
        bibliography=bool(args.bibliography),
        zotero_url=args.zotero_url,
        citations_path=citations_path,
    )
    sys.stdout.write(str(output) + "\n")
    return 0


def main(argv: list[str] | None = None) -> int:
    """CLI entry used by `python -m md2docx` and the `md2docx` console script."""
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
