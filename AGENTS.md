# AGENTS.md

Notes for coding agents and contributors working in this repository. User-facing install and CLI detail lives in [`README.md`](README.md) and [`INSTALL.md`](INSTALL.md). The behaviour contract lives in [`docs/spec.md`](docs/spec.md).

## Repository purpose

This repository ships two CLIs that mirror each other. Do not create a second GitHub repository for the reverse converter.

| Program | Direction | Job |
|---|---|---|
| `md2docx` | Markdown to Word | Deterministic convert into a branded `.dotx` or `.docx` template. No model in the loop. |
| `docx2md` | Word to Markdown plus comments JSON | Reverse path for review loops. Preserves Word comments (author, date, anchor text, comment body). Tracked changes are out of scope. |

Package layout:

```text
src/md2docx/    Markdown to Word
src/docx2md/    Word to Markdown plus comments
```

Entry points in `pyproject.toml`:

- `md2docx = md2docx.cli:main`
- `docx2md = docx2md.cli:main`

Also support `python -m md2docx` and `python -m docx2md`.

## Standing rules

- Keep README, INSTALL, AGENTS, and the docs under `docs/` accurate when behaviour changes.
- Use Australian English in user-facing strings and docs (`licence`, `organisation`, `behaviour`, `initialise`, `serialise`, `colour` in prose). Keep code identifiers, API names, `LicenseRef-MITNC-1.0`, and the verbatim `LICENSE` text exact.
- Fail loud. Do not write an empty or half `.docx` or `.md` on error.
- Do not call a language model from either CLI.
- Do not fetch images or styles files from the network.
- Do not overwrite a `--template` path.
- Ground flags, environment variables, and architecture notes in the code. Do not invent features.

## Licence

MITNC-1.0 (`LicenseRef-MITNC-1.0`). Copyright Jakob Shanks. Full text: [`LICENSE`](LICENSE).

Package metadata in `pyproject.toml` uses `license = { text = "LicenseRef-MITNC-1.0" }` and `authors = [{ name = "Jakob Shanks" }]`.

## Layout

```text
AGENTS.md
README.md
INSTALL.md
LICENSE
pyproject.toml
requirements.txt
src/md2docx/
src/docx2md/
templates/
examples/
tests/
docs/
.github/
exports/          gitignore contents except .gitkeep
```

Do not invent extra packages or a plugin system.

## `md2docx` modules

| Module | Role |
|---|---|
| `cli.py` | argparse, path checks, exit codes 0 / 1 / 2 |
| `convert.py` | open template, insert Markdown, tables, lists, page geometry, save `.docx` |
| `markdown.py` | parse Markdown into blocks with markdown-it-py |
| `styles.py` | required and optional Word styles; `--styles` JSON |
| `fields.py` | content controls and `{{KEY}}` tokens; `BODY` insertion marker |
| `images.py` | local image resolve and insert; no network |
| `figures.py` | Figure N numbering and caption attributes |
| `svg.py` | rasterise local SVG to PNG |
| `mermaid.py` | local `mmdc` render for `mermaid` fences |
| `citations.py` | pandoc citekeys, Zotero Word fields, bibliography marker |
| `zotero.py` | local Zotero / Better BibTeX lookup for `--zotero` |

`--citations` reads a JSON file through `zotero.load_citation_file` and writes fields without opening a socket. `--zotero` contacts local Zotero only.

## `docx2md` modules

| Module | Role |
|---|---|
| `cli.py` | argparse, path checks, exit codes |
| `convert.py` | open `.docx`, write Markdown, media, and comments JSON |
| `markdown.py` | Word body to Markdown |
| `comments.py` | comments JSON |
| `xmlutil.py` | Word XML helpers |

## CLI contract

`md2docx` required flags: `--template`, `--input`, `--output`. Optional: `--data`, `--styles`, `--zotero`, `--citations`, `--bibliography-style`, `--bibliography-locale`, `--bibliography`, `--zotero-library`, `--zotero-url`, `--mermaid`, `--mermaid-as-code`, `--version`.

`docx2md` required flags: `--input`, `--output`. Optional: `--comments`, `--version`.

Exit `2` on argument or path errors. Exit `1` on conversion errors. Exit `0` on success. Unexpected exceptions print a traceback and `https://github.com/ShanxSoftware/MD2DocX/issues/new?template=bug.yml`.

`--citations` together with `--zotero` exits 2. Citation flags without `--zotero`, `--citations`, or front matter `zotero: true` exit 2.

## Tests

Follow [`docs/testing.md`](docs/testing.md). pytest is the gate. New behaviour needs a test.

```bash
python -m venv .venv
.venv/bin/pip install -e ".[dev]"
.venv/bin/pytest -q
```

Zotero tests use a loopback fake Better BibTeX server or a temporary SQLite file. They do not call the public network or a personal Zotero library. CI does not open Microsoft Word.

## Templates

Placeholder templates: `templates/psychoedu.dotx`, `templates/academic.dotx`, `templates/ministerial.dotx`. Required style names: Heading 1, Heading 2, Heading 3, Normal. See [`templates/README.md`](templates/README.md).

## Non-goals

- PDF export
- Batch or directory convert as a product feature
- LaTeX or math rendering, PlantUML, or model-drawn charts
- Tracked-changes round trip
- A web API
- Rewriting source prose
- A separate repository for `docx2md`
- Setting keep-with-next on headings in the converter
- Zotero Web API sync or a Zotero API key
- `docx2md` extracting `ADDIN ZOTERO` fields back to citekeys
