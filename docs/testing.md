# Testing protocol

pytest is the gate. New behaviour needs a test that would have failed before the change.

## Gate (every change)

1. Create a venv and install the package:

   ```bash
   python -m venv .venv
   .venv/bin/pip install -e ".[dev]"
   ```

   On Windows PowerShell:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip install -e ".[dev]"
   ```

2. Run pytest (`.\.venv\Scripts\pytest` on Windows). All tests must pass.
3. `python -m md2docx --help` and `python -m docx2md --help` must match the README usage sections.
4. When the change touches mapping or images, convert the sample:

   ```bash
   python -m md2docx --template templates/psychoedu.dotx --input examples/sample.md --output exports/sample.docx
   ```

   `exports/*.docx` is gitignored.

## When you change Markdown mapping

1. Add a fixture snippet under `tests/`.
2. Assert visible text, Word style name, and for images the OPC part.
3. Run the convert check above.

## When you change templates or fields

1. Styles-only path: `psychoedu.dotx` plus `sample.md`, no `--data`.
2. Content-control path: a test-generated fixture plus JSON (see `tests/test_fields.py`).
3. Token fallback: `{{TITLE}}` / `{{BODY}}`.
4. Confirm headers, footers, and cover boilerplate survive BODY insertion.
5. After placeholder `.dotx` files are replaced with brand files: keep the same style names, convert the sample, and open the `.docx` in Word once. Headless agents should say they could not open Word.

## When you change the CLI

Update README so it matches `--help`. CLI contract tests must cover the new flag or exit code.

## What not to test

- No network tests. Zotero tests talk only to a loopback fake Better BibTeX server, or to a temporary SQLite file. They do not call the public network or a personal Zotero library.
- Do not require Microsoft Word in CI.
- Do not commit `exports/*.docx` except an optional golden under `tests/fixtures/`.

## Bugs versus expected failures

Expected exit 1 or 2 (missing image, missing style, leftover field, invalid JSON) are not bugs unless the message is wrong.

Unexpected stderr that includes a traceback and `https://github.com/ShanxSoftware/MD2DocX/issues/new?template=bug.yml` is a product bug.

```bash
python -m md2docx --version
python -m docx2md --version
```

Coverage already in the suite includes:

- a wide pipe table that stays in one portrait section, and a many-column table that moves to a landscape section
- on `templates/psychoedu.dotx`, 12 columns stay portrait and 13 flip
- a Markdown page-break marker that becomes `w:br` of type `page`
- `docx2md` comments JSON from a fixture with at least two comments, plus CLI exit 2 when `--input` or `--output` is missing
- ordered lists that keep their start numbers in both directions
- round trip of `tests/fixtures/edge-cases.md` and `tests/fixtures/edge-cases.docx`
- figures, SVG raster, Mermaid fail-or-render, custom styles JSON, live `--zotero` fields, and `--citations` fields without a socket
