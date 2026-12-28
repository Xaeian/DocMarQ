# Markdown document guide

How to write markdown that renders cleanly to PDF through [`pdfmarq`](https://github.com/Xaeian/PDFMarQ) and DOCX through [`docmarq`](https://github.com/Xaeian/DocMarQ).
Both read the same source, so one file serves both.

The document says what it is; its look is decided per conversion and never written into the file.
That is why there are no keys here for page size, margins or fonts.

## Quick start

```md
---
title: Quarterly report
author: Emilian Świtalski
---

# Summary

Revenue is up 23% year-over-year.
```

Everything else has sensible defaults.

## Frontmatter

YAML between `---` markers at top of the file.
Rendered as a paper document, it becomes the banner on page 1.

```yaml
---
id: RM-001           # unique document code
title: Markdown document guide
version: v2.3.1
author: Emilian Świtalski
status: approved     # draft/review/approved/deprecated/archived
entity: Gdynia Maritime University
address: Morska 81/87, 81-225 Gdynia
created: 2024-09-15  # first written, set once
updated: 2026-03-22  # last content change
logo: umg.svg        # .svg/.png/.jpg
subject: Short description for /Subject metadata
keywords: policy, workflow, reference
---
```

Every field is optional and unknown keys pass through untouched, so documents can carry whatever else your tooling needs.

`title` and `author` also fill `/Title` and `/Author`.
`subject` and `keywords` never show in the banner; they fill `/Subject` and `/Keywords`, searchable by DMS systems.
`keywords` takes comma-separated text or a YAML list.
Write dates bare: quoted ones pass through as text, and the two formats then disagree on how to print them.

First heading repeating `title` word for word is dropped, so title is not printed twice, and its anchor goes with it, so do not link to it.

Language of everything the renderer writes itself (callout labels, the word for "page", date format) is chosen at conversion, not in the file.

### Statuses

| Status       | Colour    | Meaning                                                       |
| ------------ | --------- | ------------------------------------------------------------- |
| `draft`      | blue-grey | Work in progress. Content is incomplete or unreviewed.        |
| `review`     | amber     | Content is complete and waiting for approval.                 |
| `approved`   | green     | Officially accepted. Current and binding.                     |
| `deprecated` | red       | Still accessible but no longer recommended. Being phased out. |
| `archived`   | violet    | Historical record only. Not valid for current use.            |

Status is an administrative decision, so changing it bumps neither `version` nor `updated`.
Values outside the table are not rejected: they print as grey badges in capitals, so typos show up as colourless labels rather than errors.

## Content

Standard GitHub-flavored markdown works in both.
For syntax itself, [Markdown](https://github.com/Xaeian/Markdown) is the reference; this guide covers only what both renderers add, and where they part ways.

### Where formats differ

PDF is the richer target.
If a document may end up as DOCX, do not lean on the middle column.

| Written as                    | PDF                                 | DOCX                                   |
| ----------------------------- | ----------------------------------- | -------------------------------------- |
| fenced code with language     | coloured by Pygments                | plain, hint is dropped                 |
| `$x^2$` and `$$…$$`           | drawn, blocks numbered `(1)`, `(2)` | real Word equation, unnumbered         |
| formula inside table cell     | drawn                               | drops back to `$…$` as text            |
| formatting in table cell      | bold, links and images all work     | text survives, images leave their alt  |
| footnote ref `[^1]`           | jumps to definition                 | superscript only, not clickable        |
| `- [x]` task list             | checkbox                            | literal `[x]`                          |
| `==mark==`, `^sup^`, `~sub~`  | rendered                            | literal characters                     |
| `:rocket:`                    | emoji                               | literal `:rocket:`                     |
| definition list               | rendered                            | one paragraph, literal `:`             |
| `<b> <i> <code> <br>`         | rendered                            | rendered, only `<br>` in table cells   |

Formulas themselves are safe in both.
Table cells mixing text with anything else are not: in DOCX a cell is a string, so formatting flattens and pictures among text shrink to `[alt]`.
A picture alone in its cell is drawn in both formats.
Both formats render HTML tags `<b>/<strong>`, `<i>/<em>`, `<code>` and `<br>`, and PDF draws `<hr>` as well.
DOCX table cells hold plain text, so of these they keep only `<br>`.
Tags carrying attributes are stripped, so `<b class="x">` is not one of them.
All other HTML goes in both formats, so prefer `---` over `<hr>`.

### Lists

Under numbered items, nested lists need three or four spaces; two make them siblings instead, in both formats.
In PDF that still looks about right, because you get the marker you typed, so the mistake is easy to miss.
Under bullets, two spaces are fine.

Nested lists starting at anything other than `1.` need a blank line above, or the parent item swallows them and text runs together on one line.
With that blank line any starting number reads as a list.
PDF then prints numbers as written, while Word counts on from the first one through its own list style.

### Images

Keep files next to your markdown and link them relatively.
Everything the document needs has to travel with it: absolute paths, paths leading out of its own folder and `https://` addresses all fail to load.

Give figures their own paragraph and let them size themselves.
They fill text width as far as their resolution allows, stop at 120mm tall and sit centred, so exported charts span the column while small icons stay icons.
PDF and DOCX land on the same box.

Images alone in a paragraph share that width: two side by side become two half-width figures, eight become two rows of four.
Images on the same line as text stay inline at line height, in both formats, so put captions in the next paragraph, never beside the picture.

Title slot sizes a figure by hand when automatic size is wrong:

```md
![diagram](schema.svg "max_h=80 align=C")
```

| Key     | Effect                                           |
| ------- | ------------------------------------------------ |
| `max_w` | Cap width in mm, aspect ratio preserved          |
| `max_h` | Cap height in mm, aspect ratio preserved         |
| `w`     | Set width in mm                                  |
| `h`     | Set height in mm                                 |
| `scale` | Multiplier on natural size, `1.0` means 100%     |
| `align` | `L`, `C` or `R`, block images default to `C`     |

`scale` runs first, from natural size, then `w` and `h`, then `max_*` clamps the result, so caps always win.

Missing files never stop the conversion: PDF prints `[Image not found: …]`, DOCX leaves alt text, and the document comes out looking finished, with a hole in it.

### Formulas

Inline `$x^2$` and block `$$...$$` both draw as real maths.
LaTeX spellings `\(x^2\)` and `\[...\]` read as the same thing, so text pasted from LaTeX or an AI assistant needs no conversion.

PDF numbers display formulas `(1)`, `(2)` down the right margin.
`\tag{X1.1}` names the label itself: it replaces the number in PDF and stands right-aligned next to the equation in DOCX.

### Mermaid diagrams

Fenced `mermaid` blocks compile to PNG and embed like any other figure.
The same image DSL applies, written after the language, as in ` ```mermaid max_h=80 align=C `.

Without a renderer the source stays a plain fenced block, so the document still builds.

### Callouts

```md
> [!NOTE]
> Plain information block.
```

Five types: `NOTE`, `TIP`, `IMPORTANT`, `WARNING`, `CAUTION`.
Each gets coloured left border and bold label in document language, so Polish gives `Notatka`, `Wskazówka`, `Ważne`, `Ostrzeżenie` and `Uwaga`.
Callouts and plain `>` quotes hold any block: lists, tables, code, formulas.

### Internal links

Each heading registers a GitHub-style slug: lowercase, spaces to hyphens, unicode kept, runs collapsed to one.
Headings with the same text get numbered slugs, `setup` and then `setup-1`, as on GitHub.

Links to missing slugs stay readable rather than dangling: plain text in DOCX, styled but inert in PDF.
The dropped duplicate title counts as missing, so links to it are text, not jumps.

Footnote refs `[^1]` jump to their definition in PDF.
DOCX prints superscript but registers no anchor, and definitions collect at the end of the document rather than becoming Word footnotes.

## Layout directives

HTML comments that control page flow, inert in ordinary markdown renderers.

```md
<!-- pagebreak -->

<!-- group -->
A block that must stay together.
<!-- /group -->
```

`pagebreak` forces a break at that point.
`group` keeps its content on one page, breaking pre-emptively when the block would fit on the next; groups larger than a page flow normally.
Both must stand alone in their comment, so `<!-- pagebreak now -->` is an ordinary comment and does nothing.
`group` takes one word, `wide`: with `columns=2` in the style, `<!-- group wide -->` spans the page between runs of columns, and in one column it is an ordinary group.
With `floats` in the style, PDF moves blocks that would leave a gap: wide groups to the top of the next page, groups setting pictures, tables or listings under captions, without headings, to the top of the next column.
Groups of text, and every group in DOCX, stay where written.

## Templates

Documents with placeholders are templates: one record fills one document, a table of records fills a series, such as one letter to many addresses.
`pdfmarq.merge` and `docmarq.merge` fill them with data your script reads from CSV, JSON or anything else.
Documents never filled print their braces as written.

```md
---
title: Service contract
date: "{{ signed }}"
to: ["{{ name }} {{ surname }}", "{{ city }}"]
vars:
  rate: "30.50"   # default, a record can change it
  id_card:        # left empty: every record must fill it
---

Concluded with **{{ name }} {{ surname }}**, identity card {{ id_card }}.

{% if student == "yes" %}
The contractor is a student.
{% endif %}

| Task | Hours |
|---|--:|
{% for task in tasks %}
| {{ task.name }} | {{ task.hours }} |
{% endfor %}
```

- Placeholders in frontmatter go in quotes, as `date: "{{ signed }}"`.
  Unquoted, YAML reads their braces as a mapping, and the template stops with that hint.
- `vars` holds variables of the file itself: defaults a record can change, and empty entries every record must fill.
  Empty cells take the default.
  Placeholders inside `vars` values print as written, since `vars` hold values.
- Lines holding a tag vanish when they print nothing and stay lines of their own otherwise.
  Optional table rows and list items are one line, as `{% if note %}| {{ note }} |{% endif %}`, and keep their indent.
- Values print as written, `*`, `|` and `<` included, without spaces around them.
  `{{ value | md }}` inserts markdown from data, as `safe` does, and is the form inside code and math, where a backslash would show.
- Join values in the text, as `{{ name }} {{ surname }}`: beside `{% set %}` blocks or `md` values, `~`, `join` and `format` escape them the wrong way.
- Values of several lines keep their lines, which breaks rows of a table: join them there, as `{{ address | replace("\n", ", ") }}`.
- Any text is true in `{% if %}`, `no`, `0` and Excel's `FALSE` included.
  Compare instead, as `{% if student == "yes" %}`, or leave the cell empty.
- `{{ value | default("-", true) }}` covers empty cells; `default("-")` alone covers only fields the record lacks.
- `{{ amount | number }}` and `{{ signed | date }}` print in language and date format chosen at conversion, as `1 234,50` and `12.01.2026 r.` for Polish.
- Literal `{{` or `{%`, as in LaTeX or mermaid hexagons, goes inside `{% raw %}` and `{% endraw %}`.
- Clauses kept in their own files join with `{% include "clauses/" ~ clause ~ ".md" %}`, from the template's folder.
  A blank line before `{% endfor %}` keeps one clause from running into the next.

When your script gives the whole table as one field, such as `people`, the template makes one document with a section per record:

```md
{% for person in people %}
## {{ person.name }} {{ person.surname }}

Completed the course on {{ person.date }}.
{% if not loop.last %}

<!-- pagebreak -->
{% endif %}

{% endfor %}
```

Frontmatter, page numbers and signing lines then belong to the whole document, not to each record.

Data from Excel, for whatever reads it:
- save it as "CSV UTF-8";
- format columns with leading zeros, such as document numbers, as text, or Excel drops the zeros;
- format dates as `YYYY-MM-DD`;
- name columns as variables, `first_name` rather than `First name`.

## Pre-flight checklist

1. `title:` and `author:` are set, and `status:` is honest.
2. `id:` is set if the document belongs to a controlled set, such as DMS or audit trail.
3. `created:` untouched, `updated:` current.
4. All images and logo sit beside the source and travel with it.
   Nothing points outside the document's own folder.
5. Output has been opened once.
   Files that would not load leave placeholders, not errors.
6. If the document may also become DOCX, nothing in it leans on the PDF column.
