# MD2DocX specification

Companion to [`README.md`](../README.md), [`INSTALL.md`](../INSTALL.md), and [`AGENTS.md`](../AGENTS.md). This is the behaviour contract for `md2docx` and `docx2md`.

## Source of truth

1. Document prose lives in Markdown.
2. Brand lives in Word templates (`templates/*.dotx` or a supplied `.docx`).
3. An accepted Markdown file is converted here. The `.docx` is an export, not the master.
4. If the Word file is wrong, fix the Markdown or the template styles, then convert again.

## Arguments

```text
--template              path to .dotx or .docx brand file (required)
--input                 path to .md (required)
--output                path to .docx to write (required)
--data                  optional JSON object of template field values
--styles                optional paragraph-style JSON (for example pack.styles.json)
--zotero                optional; pandoc cites become Zotero Word fields via local Zotero
--citations             optional JSON file of library items; writes the same fields and does not contact Zotero
--bibliography-style    style when --zotero or --citations is on (default apa)
--bibliography-locale   locale stored on the document (default en-US; passed to Zotero only for --zotero)
--bibliography          append a bibliography when the Markdown has no marker
--zotero-library        personal library name or id for --zotero
--zotero-url            local Zotero origin for --zotero (default http://127.0.0.1:23119)
--mermaid               local mmdc program for mermaid fences
--mermaid-as-code       leave mermaid fences as code
--version               print md2docx version
```

Exit `2` on argument or path errors. Exit `1` on conversion errors. Exit `0` on success.

`--data` is required when the template has named fields (content-control Tags, or `{{KEY}}` tokens other than `{{BODY}}`). Extra JSON keys are ignored. Nested objects are invalid.

## Where Markdown lands

First match wins:

1. A block content control tagged `BODY`
2. A paragraph whose text is exactly `{{BODY}}`
3. The empty body of a styles-only template
4. Appended after existing boilerplate

Cover pages, headers, and footers stay put.

## Cover fields

In Word: Developer, Plain Text Content Control, Tag equals the JSON key. Do not map to Custom XML. Fallback: `{{KEY}}` in a paragraph, table cell, header, or footer.

A leftover named field is a conversion failure.

## Citations (Zotero)

`--citations PATH.json` writes Zotero fields from items in the JSON file. The converter does not contact Zotero, does not take an API key, and does not need an existing `.docx`. `--zotero`, or front matter `zotero: true`, resolves the same citekeys against local Zotero instead. Omit both and the markers stay as typed text. Do not combine `--citations` with `--zotero`.

Syntax: `[@citekey]`, `[@citekey, p. 12]`, `[@a; @b]`, plus `[see @a; @b, pp. 3-4]`, `[-@citekey]`, and a bare `@citekey`. Code spans and fenced code are left alone.

The bibliography field goes at `<!-- bibliography -->`, or after a heading whose visible text is `References` or `Bibliography`. One of those only. `--bibliography` appends a field when there is no marker.

Default style is APA (`http://www.zotero.org/styles/apa`). Override with `--bibliography-style` or `bibliography_style` (`apa`, `apa.csl`, or a full style URI). `--bibliography-locale` / `bibliography_locale` is stored on the document. It is passed through to Zotero only on the `--zotero` path, and only when set. The document default is `en-US`.

The citation file's only required key is `items`, keyed by the Markdown citekey. A Zotero API item supplies `key`, `library.id` (`library.type` `user` or `group`), and `data`. The field URI is `http://zotero.org/users/{id}/items/{key}`, or `groups` for a group library. CSL items, as in `tests/fixtures/zotero-library.json`, use `custom.uri` instead. An optional `bibliography` string is the reference line until Refresh. Without it the line is plain author, year, and title. Unused items are ignored. The converter does not save the item into a library.

Contact order for `--zotero` only: Better BibTeX JSON-RPC on `http://127.0.0.1:23119` (`--zotero-url` or `MD2DOCX_ZOTERO_URL`, loopback only), then the Zotero local API if it is enabled, then a copy of the personal `zotero.sqlite` after `/connector/ping` succeeds. Data directory: `MD2DOCX_ZOTERO_DIR`, else the profile `extensions.zotero.dataDir`, else `~/Zotero`. Library hint: `--zotero-library`, `zotero_library`, or `MD2DOCX_ZOTERO_LIBRARY`. No API keys. `--zotero-library` and `--zotero-url` do not apply to `--citations`.

Word codes are `ADDIN ZOTERO_ITEM CSL_CITATION` and `ADDIN ZOTERO_BIBL … CSL_BIBLIOGRAPHY`. Preferences are one custom property, `ZOTERO_PREF`, data-version 3. The letters between the field separator and the field end are a preview until Word Refresh.

Exit 1: Zotero not running on the live path, unresolved citekey (the key is named), a citation-file item with no item key or no library id and no `custom.uri`, duplicate citekey, or a style Zotero rejects. No new `.docx`. An existing `--output` file is left as it was. Exit 2: citation flags without `--zotero`, `--citations`, or `zotero: true`; `--citations` combined with `--zotero`; a citation file that is missing, not JSON, or not a `.json` file; an empty style or library; a non-loopback `--zotero-url`; or `zotero:` set to something other than true or false.

`docx2md` does not convert the fields back to citekeys. Cover-page `{{TOKEN}}` fields stay in `fields.py`.

## Markdown that converts

`#` `##` `###`, paragraphs, `**bold**`, `*italic*`, `[text](url)`, lists, `>` quotes, pipe tables, fenced code, `![alt](relative/path)`, `---`.

Those constructs round-trip. Markdown to Word to Markdown matches the Markdown, aside from the spellings below. Word to Markdown to Word matches the visible body (runs, links, list numbers, pictures, rules, code, and page orientation), not the zip bytes. Comments are extracted to JSON and are not written back.

`<!-- newpage -->` and `\newpage` come back as `<!-- pagebreak -->`. `*` bullets come back as `-`. A run of `1.` comes back as `1.` `2.` `3.`. `_emphasis_` comes back as `*emphasis*`. `./media/a.png` comes back as `media/a.png`.

Significance asterisks stay asterisks. `.42*` and `.31**` come back as written when the rest of the paragraph is plain text. A legend `* p < .05. ** p < .01. *** p < .001.` comes back as `\* p \< .05. ** p \< .01. *** p \< .001.`, and `*p < .05` comes back with each asterisk escaped. `*group*` and `**time**` in the same sentence stay emphasis. A line of only `***` comes back as `---`. A bullet written `* item` still comes back as `- item`.

Soft page breaks: a line that is only `<!-- pagebreak -->`, `<!-- newpage -->`, or `\newpage`. These become a Word page break, not a new section.

Pipe tables are constrained to the section content width (page width minus left and right margins). Columns wrap. A table that cannot give every column half an inch on the current page, where landscape is strictly wider, is placed in a landscape section, still clamped to that page, and the following blocks return to the previous orientation. A table that is the last block does not leave a blank portrait page after it. On the brand templates, 12 columns stay portrait and 13 or more flip when landscape is wider. Two wide tables share the landscape section. A later narrow table returns to portrait. A template that is already landscape is not flipped again.

`---` is an empty paragraph with a direct bottom border. A paragraph whose text is `---` is not a rule.

Ordered lists keep their start number in both directions. `1.` `2.` `3.` is one list. A later `1.` after a finished count is a new list. `5.` `6.` `7.` starts at 5. Nested numbered lists restart; the parent continues. Each top-level Markdown list gets its own numbering instance.

`####` and deeper fail. Raw HTML, footnotes, and definition lists are not converted (except the page-break comment, and `<!-- bibliography -->` when `--citations` or `--zotero` is on). Without either of those, that comment is ignored, like other HTML.

## Styles

Every template must define Heading 1, Heading 2, Heading 3, and Normal. Missing any of those aborts the convert.

Quote, Caption, Code, and Table Grid are optional. Missing Quote warns and uses Normal. Missing Caption still sets picture alt text.

Keep-with-next on headings is a template style (set it on Heading 1 to Heading 3 in the `.dotx`). The converter does not override it.

### Custom paragraph styles (`--styles`)

Optional UTF-8 JSON, conventionally `name.styles.json`. Applied to the opened template before Markdown insertion. The template file is left unchanged. Save goes only to `--output`.

The `"styles"` object is the only top-level property. Names: Heading 1, Heading 2, Heading 3, Normal, Quote, Caption, Code. Properties: `font` (or `font_name`), `size_pt`, `bold`, `italic`, `colour` (or `color`), `space_before_pt`, `space_after_pt`, `line_spacing`. Use one font key and one colour key.

`line_spacing` is a multiple of single spacing. 1 is single, 1.15 is the usual body spacing, and 2 is double. It is stored as Word automatic line spacing (240ths of a line). Point size belongs in `size_pt` (greater than 0, at most 1638, nearest half-point). Spacing before and after are points from 0 to 1584. Colour is `#RRGGBB`.

A property left out keeps the template value. An empty object creates a missing Quote, Caption, or Code style and leaves an existing style's other settings in place. A Heading style that the file has to create, because the template does not define it, receives the usual outline level: Heading 1 is 0, Heading 2 is 1, Heading 3 is 2.

`docx2md` does not write the styles file. Pass the same `--styles` path on the next `md2docx`.

Exit 2: missing path, not a file, suffix other than `.json`, invalid JSON, unknown style, unknown property, or a value of the wrong kind. Exit 1: a required style still missing after apply, or the name exists but is not a paragraph style. No `.docx` is written for those failures.

## Pictures and figures

- Store binaries next to the Markdown, usually `media/`.
- Reference with `![alt text](media/name.png)`.
- Allowed types: `.png`, `.jpg`, `.jpeg`, `.gif`, `.bmp`, and `.svg`. PNG is recommended. `.svg` is rasterised to PNG.
- Alt text becomes Word alt text and, when the `Caption` style exists, a caption. A caption that only repeats the alt is not written out again as a paragraph.
- A safe relative path is stored on the picture and written back. `./` is dropped. Absolute paths and `..` are not stored; `docx2md` then uses `media/imageN.ext` and will not write outside the output folder.
- Missing files and `http(s):` URLs fail. No network fetches.

### Figure captions

A standalone image becomes a figure in either of these forms:

```markdown
![A line chart of weekly scores](media/scores.png)

Figure: Weekly scores
```

```markdown
![Figure 2. Weekly scores](media/scores.png)
```

The first form also accepts `Figure. Weekly scores`, `**Figure.** Weekly scores`, and an explicit number (`Figure 2: Weekly scores` or `Figure 2. Weekly scores`). A following caption line wins over alt text.

Word inserts the picture, scaled to the current section's content width, then one caption paragraph. The style is `Caption` when the template has it, otherwise `Normal` and one warning. The number is bold and the title is italic.

Unnumbered figures take the lowest free positive integer. Explicit numbers are reserved first. The same explicit number twice fails the convert. Numbers start at 1.

### SVG

Local `.svg` is rasterised to PNG and embedded. The picture's stored path uses the `.png` suffix (`media/chart.svg` comes back as `media/chart.png`).

Rasteriser, first one installed:

1. `cairosvg`, where Cairo itself is installed
2. `rsvg-convert` on PATH, or `MD2DOCX_RSVG`
3. `svglib`, `reportlab`, `rlPyCairo`, and `pycairo` (the `svg` extra; included in `dev`)

A missing file or a missing rasteriser exits 1 and does not write the document.

### Mermaid

A fence whose info string is exactly `mermaid` is rendered to PNG with a local `mmdc`, or the convert fails. Nothing is fetched from a CDN.

`--mermaid` overrides `MD2DOCX_MERMAID`. If neither is set, `mmdc` on PATH is used. The PNG is written to `media/mermaid-1.png` beside the Markdown file and inserted as a figure.

`--mermaid-as-code` leaves every mermaid fence as code for that convert. The info string `mermaid-code` does the same for one fence and survives a round trip. `plantuml` stays code.

## `docx2md`

```text
--input      existing .docx (required)
--output     destination .md (required)
--comments   optional comments JSON path (default: <output_stem>.comments.json)
--version    print docx2md version
```

Exit codes match `md2docx`. Supported body constructs round-trip as described above. Comments JSON keeps author, date, anchored text, and comment body. Pictures are written next to the Markdown file.

## Failure policy

Fail if the template, input, image, styles file, or a required Word style is missing. Do not ship a half document. Invalid styles JSON and unknown style properties exit 2. A required style still missing after `--styles` is applied exits 1.

Unexpected exceptions (tracebacks) are product bugs. Expected missing-file, missing-style, and leftover-field errors are not.
