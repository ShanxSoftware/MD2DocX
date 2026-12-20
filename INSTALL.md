# Install MD2DocX

This page is the install guide for the two command-line programs in this repository: `md2docx` and `docx2md`. A short quick-start is also in [`README.md`](README.md).

## Requirements

- Python 3.11 or later (`requires-python = ">=3.11"` in `pyproject.toml`)
- `pip`
- Git, if you are cloning the repository

Runtime packages pinned in `pyproject.toml` and `requirements.txt`:

- `python-docx==1.2.0`
- `markdown-it-py==4.2.0`

Optional SVG raster stack (the `svg` extra, also installed with `dev`):

- `svglib==2.2.0`
- `reportlab==5.0.1`
- `rlPyCairo==0.4.0`
- `pycairo==1.29.1`

Development extra `dev` also pins `pytest==9.1.1`.

`pycairo` needs Cairo development headers and Python development headers when it is built from source. On Debian or Ubuntu that is `libcairo2-dev`, `pkg-config`, and `python3-dev`. CI in `.github/workflows/tests.yml` installs `libcairo2-dev` and `pkg-config`; GitHub's `setup-python` action already provides the Python headers.

## Clone and create a virtual environment

```bash
git clone https://github.com/ShanxSoftware/MD2DocX.git
cd MD2DocX
python -m venv .venv
```

Linux and macOS:

```bash
.venv/bin/pip install -e ".[dev]"
.venv/bin/python -m md2docx --help
.venv/bin/python -m docx2md --help
```

Windows PowerShell:

```powershell
python -m venv .venv
.\.venv\Scripts\pip install -e ".[dev]"
.\.venv\Scripts\python -m md2docx --help
.\.venv\Scripts\python -m docx2md --help
```

A runtime-only install omits pytest and the SVG extra:

```bash
.venv/bin/pip install -e .
```

To add SVG raster support without the test extra:

```bash
.venv/bin/pip install -e ".[svg]"
```

After install, the console scripts `md2docx` and `docx2md` are on the virtual environment `PATH`. `python -m md2docx` and `python -m docx2md` do the same work.

## Confirm the install

```bash
.venv/bin/python -m md2docx --version
.venv/bin/python -m docx2md --version
.venv/bin/pytest -q
```

On Windows PowerShell, use `.\.venv\Scripts\python` and `.\.venv\Scripts\pytest`.

Convert the sample Markdown with a placeholder template:

```bash
.venv/bin/python -m md2docx \
  --template templates/psychoedu.dotx \
  --input examples/sample.md \
  --output exports/sample.docx
```

The program prints the output path on success. `exports/*.docx` is gitignored.

## Optional local tools

These are not Python package dependencies. The converter looks for them only when the matching Markdown construct is present.

- SVG: first `cairosvg` if it imports, then `rsvg-convert` on `PATH` or `MD2DOCX_RSVG`, then the `svg` extra (`svglib`, `reportlab`, `rlPyCairo`, `pycairo`). A `.svg` image with no rasteriser exits 1.
- Mermaid: `--mermaid`, else `MD2DOCX_MERMAID`, else `mmdc` on `PATH`. A fence whose info string is exactly `mermaid` fails the convert when no renderer is available. `--mermaid-as-code` leaves those fences as code.
- Live Zotero (`--zotero` only): local Zotero on a loopback origin. Default `http://127.0.0.1:23119`, or `MD2DOCX_ZOTERO_URL`. `--citations` does not contact Zotero and does not need these tools.

## Environment variables

| Variable | Used by | Meaning |
|---|---|---|
| `MD2DOCX_ZOTERO_URL` | `md2docx --zotero` | Loopback Zotero origin. Default `http://127.0.0.1:23119`. Must not include a username or password. |
| `MD2DOCX_ZOTERO_LIBRARY` | `md2docx --zotero` | Personal library name or id. `--zotero-library` overrides it. |
| `MD2DOCX_ZOTERO_DIR` | `md2docx --zotero` | Zotero data directory when the sqlite copy path is used. Otherwise the profile `extensions.zotero.dataDir`, otherwise `~/Zotero`. |
| `MD2DOCX_MERMAID` | `md2docx` | Path to local `mmdc`. `--mermaid` overrides it. |
| `MD2DOCX_RSVG` | `md2docx` | Path to `rsvg-convert` when Cairo/`cairosvg` is not used. |

No API key is read or stored. `--citations` and `--zotero` do not take a Zotero Web API key.

## Uninstall

```bash
.venv/bin/pip uninstall md2docx
```

The distribution name in `pyproject.toml` is `md2docx`. Both console scripts belong to that package.
