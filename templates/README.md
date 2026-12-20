# Templates

Brand masters are Word templates (`.dotx`). The converter writes `.docx` and must never overwrite these files.

Style names the converter looks up (keep these stable when you drop in brand files):

- Required: Heading 1, Heading 2, Heading 3, Normal. Missing any of these aborts convert.
- Optional: Quote, Caption, Code, Table Grid. Placeholders in this repo define Quote and Caption so tests have something to map to.

| File | Audience |
|---|---|
| `psychoedu.dotx` | Group psychoeducation packs |
| `academic.dotx` | Academic and research write-ups |
| `ministerial.dotx` | Ministry-facing documents |

The committed `.dotx` files are style shells with a footer label (`Psychoeducation` / `Academic` / `Ministerial`). Replace them with real brand files in Word without renaming the styles.

Font, size, colour, and spacing tweaks can live in a `--styles` JSON file (`name.styles.json`). The converter applies that file to the opened document and does not save over the template. See the README.

Orphan headings (H1 to H3 as the last line of a page) are a style setting, not converter work. In the brand file, set Keep with next on Heading 1, Heading 2, and Heading 3. `md2docx` applies those styles as they stand.

## Fields and cover pages

In Word: Developer, Plain Text Content Control, Properties, Tag equals the JSON key used in `--data` (for example `title`). Leave Custom XML mapping off.

If a content control is awkward, type `{{title}}` in a paragraph, table cell, header, or footer instead.

Put the article body in a control tagged `BODY`, or a paragraph whose text is exactly `{{BODY}}`.

Do not put fields in floating text boxes. python-docx cannot fill those reliably.
