# MD2DocX

MD2DocX is a document bridge with two command-line programs in one repository. `md2docx` converts Markdown into a Word `.docx` using a branded `.dotx` or `.docx` template. `docx2md` converts a Word `.docx` back to Markdown and writes Word comments to JSON. Conversion is deterministic. There is no language model in the convert loop.

Install instructions: [`INSTALL.md`](INSTALL.md). Behaviour contract: [`docs/spec.md`](docs/spec.md). Tests: [`docs/testing.md`](docs/testing.md). Contributor notes: [`AGENTS.md`](AGENTS.md).

## Programs

| Program | Direction | What it does |
|---|---|---|
| `md2docx` | Markdown to Word | Opens a `.dotx` or `.docx` template, inserts Markdown at the body marker, and writes a `.docx`. Never overwrites the template path. |
| `docx2md` | Word to Markdown | Writes Markdown for the supported body constructs and a comments JSON file (author, date, anchored text, comment body). Comments are not written back into the Word file. |

## Quick start

```bash
python -m venv .venv
.venv/bin/pip install -e ".[dev]"
.venv/bin/python -m md2docx \
  --template templates/psychoedu.dotx \
  --input examples/sample.md \
  --output exports/sample.docx
.venv/bin/python -m docx2md \
  --input exports/sample.docx \
  --output exports/sample.md \
  --comments exports/sample.comments.json
```

Windows PowerShell uses `.\.venv\Scripts\pip` and `.\.venv\Scripts\python`. Full install notes, extras, and environment variables are in [`INSTALL.md`](INSTALL.md).

`--template`, `--input`, and `--output` are required for `md2docx`. `--input` and `--output` are required for `docx2md`. Exit `2` is an argument or path error. Exit `1` is a conversion error. Exit `0` is success. Errors go to stderr. The output path is printed to stdout on success (`docx2md` also prints the comments path).

## CLI: `md2docx`

```bash
python -m md2docx \
  --template templates/psychoedu.dotx \
  --input examples/sample.md \
  --output exports/sample.docx
```

Cover fields, when the template has named content controls or `{{KEY}}` tokens:

```bash
python -m md2docx \
  --template templates/psychoedu.dotx \
  --input examples/sample.md \
  --output exports/sample.docx \
  --data examples/sample-data.json
```

Optional paragraph styles:

```bash
python -m md2docx \
  --template templates/psychoedu.dotx \
  --input examples/sample.md \
  --output exports/sample.docx \
  --styles examples/sample.styles.json
```

Citation file (does not contact Zotero):

```bash
python -m md2docx \
  --template templates/academic.dotx \
  --input tests/fixtures/citations.md \
  --output exports/citations.docx \
  --citations tests/fixtures/citations.api.json
```

Live local Zotero:

```bash
python -m md2docx \
  --template templates/academic.dotx \
  --input tests/fixtures/citations.md \
  --output exports/citations.docx \
  --zotero
```

```text
--template              existing .dotx or .docx (never overwritten)
--input                 existing .md file
--output                destination .docx (parent directories created)
--data                  optional JSON object of template field values
--styles                optional paragraph-style JSON (for example pack.styles.json)
--zotero                resolve pandoc cites against local Zotero and write Zotero Word fields
--citations             JSON file of library items; writes Zotero fields and does not contact Zotero
--bibliography-style    style id when --zotero or --citations is on (default apa; also apa.csl or a style URI)
--bibliography-locale   locale stored on the document (default en-US; passed to Zotero only for --zotero)
--bibliography          append a bibliography when the Markdown has no marker
--zotero-library        personal library name or id for --zotero (or MD2DOCX_ZOTERO_LIBRARY)
--zotero-url            local Zotero origin for --zotero (default http://127.0.0.1:23119, or MD2DOCX_ZOTERO_URL)
--mermaid               local mmdc program for mermaid fences (else MD2DOCX_MERMAID, else mmdc on PATH)
--mermaid-as-code       leave mermaid fences as code for this convert
--version               print md2docx version
```

`--data` is required only when the template has named fields. `--styles` is optional. `--citations` and `--zotero` must not be combined. Leave both off, and leave front matter `zotero: true` off, and cite markers stay typed text.

## CLI: `docx2md`

```bash
python -m docx2md \
  --input exports/sample.docx \
  --output exports/sample.md \
  --comments exports/sample.comments.json
```

```text
--input      existing .docx
--output     destination .md
--comments   optional comments JSON path (default: <output_stem>.comments.json)
--version    print docx2md version
```

If `--comments` is omitted, comments are written to `<output_stem>.comments.json` beside the Markdown file. Embedded pictures are written next to the Markdown, using the relative path stored on the picture when that path stays inside the output folder. Otherwise they are named `media/imageN.ext`. A path that would leave the output folder is refused.

Comments JSON includes `id`, `author`, `date`, `anchor_text`, `text`, and `resolved` (`false` when not detectable). A comment with no range in the body is still emitted, with empty `anchor_text` and a `note`. Tracked changes are not extracted.

## Markdown support (`md2docx`)

| Markdown | Word |
|---|---|
| `#` `##` `###` | Heading 1 / 2 / 3 |
| paragraphs, `**bold**`, `*italic*`, `[text](url)` | Normal with runs; the link is a Word hyperlink |
| `>` | Quote (or Normal with a warning if Quote is missing) |
| lists | bullets and numbered lists, including nested lists. Numbered markers are the real ordinals (a list that starts at 5 stays 5) |
| pipe tables | Table Grid if that style exists. Pinned to the page content width; a very wide table moves to a landscape page |
| `<!-- pagebreak -->` | soft page break |
| `[@citekey]` | Zotero citation field when `--citations` or `--zotero` is on; otherwise the typed text |
| fenced code | `Code` style if present, else Normal plus a monospaced run. A fence is marked so a one-line fence is not read back as inline code |
| `![alt](relative/path)` | picture, alt text, Caption style when present. A safe relative path is stored and written back |
| `---` | empty paragraph with a bottom border |

`####` and deeper headings fail the convert. Raw HTML, footnotes, and definition lists are not implemented, except the page-break HTML comment and, when `--citations` or `--zotero` is on, the bibliography marker.

### Citations (Zotero)

Two switches write Zotero Word fields. Omit both, and omit front matter `zotero: true`, and the markers stay as typed text.

`--citations paper.citations.json` reads items already present in the JSON file. The converter does not contact Zotero and does not take an API key. Do not combine it with `--zotero`.

`--zotero` (or front matter `zotero: true`) looks the same citekeys up in Zotero on this machine. That path needs Zotero running. It still does not use an API key.

```markdown
Adler argued [@adler2020] for a short measure.

A later page is cited [@beck2019, p. 12].

Two sources agree [@adler2020; @cole2021].

<!-- bibliography -->
```

Also accepted: `[see @adler2020; @cole2021, pp. 3-4]`, `[-@adler2020]` (omit the author), and a bare `@adler2020` (author in the text). A cite inside a code span or a fenced code block stays code. An address such as `studio@example.com` is not a cite.

The bibliography field is inserted at `<!-- bibliography -->`, or after the first heading whose text is exactly `References` or `Bibliography`. One marker only. `--bibliography` appends the field when neither marker is present.

Front matter, when it contains one of these keys, is not copied into the document:

```markdown
---
zotero: true
bibliography_style: apa
zotero_library: My Library
bibliography_locale: en-US
---
```

`bibliography_style` accepts `apa`, `apa.csl`, or `http://www.zotero.org/styles/apa`. The default is APA. Locale defaults to `en-US`. With `--zotero` it is passed through to Zotero only when you set it. With `--citations` it is stored on the document and is not sent anywhere.

### Citation file

The JSON object has one required key, `items`. Other top-level keys are ignored. Each Markdown citekey is a key in `items`. An item the Markdown does not cite is ignored.

A Zotero API item:

```json
{
  "items": {
    "adler2020": {
      "key": "AAAA0001",
      "library": { "type": "user", "id": 42 },
      "data": {
        "itemType": "journalArticle",
        "title": "Synthetic attention scale",
        "creators": [{ "creatorType": "author", "firstName": "Ada", "lastName": "Adler" }],
        "date": "2020",
        "publicationTitle": "Journal of Synthetic Measures"
      }
    }
  }
}
```

`key` is the Zotero item key. `library.id` is the user id, or the group id when `library.type` is `group`. The field stores `http://zotero.org/users/42/items/AAAA0001` (or `groups` for a group library). An optional `bibliography` string on the item is the reference line until Refresh. Without it, the line is a plain author, year, and title.

The same `items` object may instead be CSL, as in `tests/fixtures/zotero-library.json`: a `citation-key`, a `custom.uri`, and an optional `custom.itemID`. An item with no item key, or no library id and no `custom.uri`, exits 1. A citekey in the Markdown that is missing from the file exits 1 and names the key. No new `.docx` is written. Invalid JSON, a missing path, or a suffix other than `.json` exits 2. `--zotero-library` and `--zotero-url` are not used with `--citations`.

Fixtures: `tests/fixtures/citations.md` and `tests/fixtures/citations.api.json` (synthetic items only).

### Local Zotero (`--zotero`)

The connector is local only. In order:

1. Better BibTeX JSON-RPC at `http://127.0.0.1:23119/better-bibtex/json-rpc` (override with `--zotero-url` or `MD2DOCX_ZOTERO_URL`; loopback addresses only).
2. The Zotero local API on the same origin, when Settings, Advanced allows other applications on this computer to communicate with Zotero.
3. A copy of the personal library `zotero.sqlite`, and only after Zotero answers `/connector/ping`. The data directory is `MD2DOCX_ZOTERO_DIR`, otherwise the directory in the Zotero profile, otherwise `~/Zotero`. Group libraries need Better BibTeX.

There is no API key in the repo or on the command line. A key that is missing, or a Zotero that is not running, exits 1 and names the problem on stderr. No `.docx` is written. Citation flags without `--zotero`, `--citations`, or `zotero: true` exit 2. `--citations` together with `--zotero` exits 2.

Word fields use `ADDIN ZOTERO_ITEM CSL_CITATION` and `ADDIN ZOTERO_BIBL … CSL_BIBLIOGRAPHY`. Document preferences sit in one custom property, `ZOTERO_PREF` (data-version 3). The visible cite text is a preview until Refresh in Word. `docx2md` does not turn those fields back into citekeys.

### Soft page breaks

On its own line, any of these starts the next block on a new Word page:

```markdown
<!-- pagebreak -->
```

```markdown
<!-- newpage -->
```

```markdown
\newpage
```

The converter inserts a soft page break (`w:br` with `w:type="page"`). It does not start a new Word section.

### Tables

Every pipe table is pinned to the content width of the page it sits on (page width minus the left and right margins). Columns share that width in proportion to their text, autofit is off, and cell text wraps.

A table that cannot give each column half an inch (720 twips) on the current page, and for which a landscape page would be wider, is placed on its own landscape page, in a new section, and pinned to that wider content width. Anything after the table returns to the previous orientation. If the table is the last block, the document ends on that landscape page.

### Lists

Bullet lists stay bullets. Numbered lists keep their start:

```markdown
1. first list
2. still the first list

1. second list starts again at 1

5. this list starts at 5
6. then 6
```

A run of `1.` markers is one list starting at 1. Any other number that is not the next integer starts a new list. Nested numbered lists restart at 1 (or at the number written) and the parent continues afterwards.

`docx2md` writes the same markers from Word, including a list Word itself starts at 5.

### Pictures and figures

Images resolve relative to the Markdown file. Missing files and `http(s):` URLs fail. There is no network fetch. Pictures are scaled to the content width of the page they sit on and keep their aspect ratio. `.png`, `.jpg`, `.jpeg`, `.gif`, `.bmp`, and `.svg` are allowed. PNG is recommended.

A path such as `media/diagram.png` is stored on the picture. `./media/diagram.png` is stored as `media/diagram.png`. Absolute paths and `..` are embedded for the Word file, then `docx2md` writes them as `media/imageN.ext` inside the output folder.

A plain image stays a plain image. A standalone image is a figure when a caption line follows it, or when the alt text is already `Figure N. title`:

```markdown
![A line chart of weekly scores](media/scores.png)

Figure: Weekly scores
```

`Figure. Weekly scores`, `**Figure.** Weekly scores`, and `Figure 2: Weekly scores` are the same convention. Word writes one caption: the number in bold, the title in italic (`Figure 1. Weekly scores`), using the `Caption` style when the template has it and `Normal` (with one warning) when it does not. Unnumbered figures take the lowest free number starting at 1. An explicit number is kept. The same explicit number twice fails the convert.

### SVG

A local `.svg` is rasterised to PNG before it is embedded. `media/chart.svg` is stored as `media/chart.png`. Install the `svg` extra (it is part of `dev`), or use `cairosvg` where Cairo is installed, or set `MD2DOCX_RSVG` to `rsvg-convert`. If the file or the rasteriser is missing, the convert exits 1 and writes no document.

### Mermaid

A fence with the info string `mermaid` is rendered with a local `mmdc`, or the convert fails. The renderer is `--mermaid`, or `MD2DOCX_MERMAID`, or `mmdc` on `PATH`. The PNG is written beside the Markdown file as `media/mermaid-1.png` and inserted as a figure. Nothing is downloaded.

`--mermaid-as-code` leaves those fences as code for one convert. The info string `mermaid-code` does the same for a single fence and is kept on a round trip. A `plantuml` fence stays code.

## Templates

| File | Use |
|---|---|
| `templates/psychoedu.dotx` | Group psychoeducation packs |
| `templates/academic.dotx` | Essays, notes, research summaries |
| `templates/ministerial.dotx` | Ministry-facing documents |

Every template must define Heading 1, Heading 2, Heading 3, and Normal. Missing any of those aborts the convert. Quote, Caption, Code, and Table Grid are optional.

Placeholder `.dotx` files in this repo are style shells with a footer label. Replace them with brand files in Word without renaming those styles. Keep-with-next on Heading 1 to Heading 3 is a template style setting. The converter does not set it.

See [`templates/README.md`](templates/README.md) for field tags and body insertion.

### Custom paragraph styles (`--styles`)

`--styles` points at a UTF-8 JSON file. The conventional name is `name.styles.json`. The converter opens the template, creates or updates the named paragraph styles on that in-memory document, then inserts the Markdown. The template path is left unchanged.

Allowed style names: Heading 1, Heading 2, Heading 3, Normal, Quote, Caption, Code. Properties: `font` (or `font_name`), `size_pt`, `bold`, `italic`, `colour` (or `color`), `space_before_pt`, `space_after_pt`, `line_spacing`. Use one font key and one colour key.

`docx2md` does not write the styles file. Pass the same `--styles` path on the next `md2docx`.

### Where Markdown lands

1. A content control whose Tag is `BODY`, or
2. a paragraph whose text is exactly `{{BODY}}`, or
3. the empty body of a styles-only template, or
4. appended after existing boilerplate.

Cover pages and headers or footers are preserved.

### Cover fields (`--data`)

In Word, insert a Plain Text content control. Tag equals the JSON key (`title`, `author`, `date`, and so on). Do not map the control to Custom XML. If a content control is not possible, type `{{KEY}}` in a paragraph, table cell, header, or footer.

`--data` example:

```json
{
  "title": "Sample session",
  "subtitle": "Converter fixture",
  "author": "Example Author",
  "date": "19 September 2026"
}
```

Flat object only. Extra keys are ignored. Nested objects are an argument error (exit 2). A named field in the template with no JSON value fails the convert.

## Tests

```bash
.venv/bin/pytest -q
```

Windows PowerShell: `.\.venv\Scripts\pytest -q`

See [`docs/testing.md`](docs/testing.md).

## Bugs

Expected failures (missing file, missing style, leftover field, bad JSON) print a short stderr message.

Unexpected errors print a traceback and this issue URL:

https://github.com/ShanxSoftware/MD2DocX/issues/new?template=bug.yml

Include the command, `python -m md2docx --version` or `python -m docx2md --version`, the traceback, the template name (not a branded `.dotx`), and a reduced Markdown sample if you can.

## What these tools do not do

- Call a language model or rewrite prose
- Invent citations, headings, or images
- Fetch images, or a styles file, from the network
- Write PDF
- Extract tracked changes
- Convert Zotero Word fields back into citekeys

## Licence

This project is licensed under MITNC-1.0 (`LicenseRef-MITNC-1.0`).

Copyright Jakob Shanks

See [`LICENSE`](LICENSE) for the full licence text.
