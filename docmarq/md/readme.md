# `docmarq.md`

Markdown engine: content written into a `DOCX`, after its last block.
Requires `pip install docmarq[md]`.

The engine writes content only.
The page around it (banner, header, footer, signing lines) belongs to document packages:

- [`docmarq.paper`](../paper/readme.md): documentation with frontmatter banner, `md_to_docx` and `md_into`
- [`docmarq.legal`](../legal/readme.md): letters, statements, contracts, parallel versions, `md_to_docx` and `md_parallel_to_docx`

## Engine API

```py
from docmarq import DOCX
from docmarq.md import MarkdownRenderer, MarkdownStyle

doc = DOCX("out.docx")
renderer = MarkdownRenderer(doc, MarkdownStyle(), base_dir=".")
renderer.render(text) # parse + index + render_tokens, frontmatter dropped
doc.save()
```

`render()` writes a whole document at once.
Packages that lay out pages themselves work in steps:

- `renderer.parse(text)` returns tokens, frontmatter dropped
- `renderer.index(tokens)` registers heading slugs that `[text](#slug)` links resolve to, once per document before any part is written;
  `index(tokens, prefix="v2-")` keeps bookmarks of several documents in one file apart
- `renderer.render_tokens(tokens[a:b])` writes any slice after the last block
- `renderer.render_tokens(part, style)` sets that part in its own style: font, size, leading, paragraph gap; heading slugs run on across parts
- `renderer.render_tokens(part, below=mm)` matches pdfmarq, where it keeps room under columns; each call opens and closes sections of its own
- `renderer.frontmatter_file(fm, key)` gives the file that `key` names in frontmatter, warning when it is missing;
  `renderer.frontmatter_picture(fm, key)` warns of a picture that does not open as well
- `renderer.write_inline(inline)` writes runs of an inline token into the open paragraph, for text a package sets itself, such as captions

Functions of `docmarq.md` go with them:

- `top_blocks(tokens)` gives `(start, end)` of each top-level block, `<!-- group -->` counting as one
- `first_section(tokens)` gives where the first `##` starts, and `closing_breaks(tokens)` where closing page breaks start, for a file ending there to leave them out
- `group_options(content)` gives `["wide"]` for `<!-- group wide -->`, the one option of groups, which spans the page between runs of columns
- `split_frontmatter(text)`, `metadata_from_frontmatter(fm)` and `docx_metadata(fm, overrides)` read frontmatter, which the engine itself never writes
- `people(value)` reads `author`-like values as persons, each a mapping with `name` first, ORCID or e-mail after a name joining it, and `byline(value)` gives their names on one line

The renderer sets up its document as the style asks: Word's heading styles, body typography, hyphenation.
`emoji_font` sets emoji in a face that has them, as pdfmarq draws them, and `None` leaves them as written.
`emoji_dots` turns 🔴 🟡 🟢 into `●` of text in their color, for programs that draw emoji in black alone.
`columns=2` in the style sets text in two columns, which Word balances: text before the first `##` spans the page, and `<!-- group wide -->` sets its blocks across it between runs of columns.
With `floats`, tables whose words no column holds go across the page there too, alone or with their group; Word keeps no blocks waiting for the top of a column, so the rest stands where written.

Content goes wherever the core writes: in `doc.columns(2)` it flows through columns, inside `with doc.into(cell, width)` it fills a table cell, and tables and images fit that width.

## Flowing text

```py
MarkdownStyle(justify=True, hyphenate="pl", keep_together=True, h2_size=None)
```

- `justify` sets paragraphs, list items, quotes and notes flush to both edges.
  Their last line and lines ended by a hard break stay left.
- `hyphenate` turns on Word's automatic hyphenation, in the language it names.
  Word splits words by the language of their text, so `pl` makes the document Polish.
  Headings, table cells and code keep their words whole.
  The `DOCX` it writes into uses mm, as the engine does, or the renderer refuses it.
- `bind_single_letters="aiouwz"` names one-letter words that a no-break space ties to the next word, so no line ends with `w` or `i`, as Polish typesetting asks.
  Capitals bind only where a sentence or clause opens, after a stop, colon or bracket, or among capitals, as in titles, so `Table I` and Roman `V` stay free.
  Letters opening a bracket or quote bind too, as `(w` or `„w`.
  Numbers keep to their units, `5 V`, and a unit after a number pulls no word along.
  It holds in paragraphs, lists, quotes, headings, table cells and titles of `paper` and `legal`, while code stays as written.
  `lang_style` sets it for `pl`, `cs` and `sk`.
- `keep_together=True` keeps each paragraph on one page, and each top-level list with its items.
  `False`, the default, leaves page breaks to Word.
- `first_indent` sets first lines of body paragraphs in by that many mm, as books and journals do.
  Paragraphs of lists, quotes and footnotes keep flush,
  and so do those opening in lowercase right under a formula, going on with its sentence: `where x is ...`.
- `line_height=None` writes no leading on paragraphs or list items, so Word's paragraph style sets it, as templates do.
  Only docmarq has it: pdfmarq has no paragraph style to leave leading to.
- `table_rules` rules tables by `grid`, `rows` or `head` (above, below and under the header), `table_double` doubles outer rules, `table_header_bg=None` leaves headers unshaded.
  `font_table` names another face for cells, such as a journal's narrower one.
- `math_number_left` sets `\tag` of a formula at the left edge of its line, as some journals number them.
- Heading size `None` follows `body_size`.
  Sizes, `head_mode` and rules under `#` and `##` restyle Word's `Heading 1…6`, so the whole document follows.
  `head_mode` without `Italic` leaves the slant Word gives some levels, as `Heading 4`.
- `head_gap_top` adds to the paragraph gap above a heading, `head_gap_bot` sets the gap below it, both in mm.
  Left at `None`, each level keeps its own gaps.
- Ordered lists keep their delimiter, `1.` or `1)`, and Word counts on from their first number.

Defaults (`justify=False`, `hyphenate=None`, `keep_together=False`, sizes 20/16/13/11) give classic documentation look.

## Internal links

Markdown anchor links work out of the box:

```md
See the [Notify characteristic](#bluetooth-low-energy) section.

## Bluetooth Low Energy
...
```

Each heading auto-registers a GitHub-style slug _(lowercase, spaces → hyphens, unicode preserved)_ as a Word bookmark.
Links to non-existent slugs render as plain text rather than as dangling hyperlinks.

## Local links

Paths without scheme _(`[x](file.md)`, `[x](folder/doc)`, `[x](/absolute/path)`)_ render as text, not linked, by default.
Set `link_root` to make them real URLs:

```py
MarkdownStyle(
  link_root="https://docs.company.com",  # root to prepend
  link_base="projects/foo",              # subfolder this doc sits in
)
```

Resolution:
- `[x](file.md)` → `https://docs.company.com/projects/foo/file.md`
- `[x](/abs/path)` → `https://docs.company.com/abs/path` _(absolute ignores base)_

## Style

```py
MarkdownStyle(
  para_gap=3, # mm between paragraphs
  h1_size=20, h2_size=16, h3_size=13, h4_size=11, h5_size=11, h6_size=11,
  h1_underline=True, h2_underline=True,
  head_color=(0.09, 0.11, 0.13), # of Word's heading styles
  hr_thick=0.5, # pt, rules and signing lines
  footnote_label=None, # a rule above the footnotes, True a title in the style's language
)
```

`lang_style("pl"|"de"|...)` builds a `MarkdownStyle` with callout labels and bibliography word of a built-in preset _(`en`, `pl`, `de`, `fr`, `es`, `it`, `cs`, `sk`, `pt`)_.
Document packages layer their own labels on top.

Above footnotes `footnote_label=None` draws a thin rule, which suits notes and short acts.
`footnote_label=True` titles them instead, as a level-2 heading, with the word of its language: `Literatura` in `pl`, `References` in `en`.
Any text titles them with its own word, as `footnote_label="Bibliografia"`.
`docmarq.paper` titles them unasked, while the engine and `docmarq.legal` keep the rule.
Documents ending with a heading have titled them already: entries follow that heading, with no second title and no rule.

### Intentional divergences from pdfmarq

Same field names with deliberately different values, so do not "fix" these:

| Field | pdfmarq | docmarq | Why |
| --- | --- | --- | --- |
| `line_height` | `1.4` | `1.15` | multiple of Word's "Single", ~1.22× the size in Calibri, so lines stand 1.4× their size apart as in pdfmarq |
| `font_body`, `font_head` / `font_mono` | `Vera` / `Courier` | `Calibri` / `Consolas` | embedded TTF vs font resolved on reader's machine |
| `keep_together` | `None`: whole in one column, flowing in columns | `False` | pdfmarq measures each block; Word breaks pages itself |
| `math_fontset` | `stixsans` | `stix` | fallback formulas blend with Word's serif Cambria Math |
| `emoji_font` | inert | read | pdfmarq draws emoji as pictures, and this field lets docmarq styles carry over |
| `emoji_dots` | _absent_ | `False` | pdfmarq draws emoji in color, so it has no dead field for it |
| `syntax_theme` | Pygments style name | _absent_ | docmarq has no syntax highlighting, so it has no dead field for it |
| `head_gap_top` / `head_gap_bot` | `3` / `1.5` mm | `None` | each Word heading level keeps its own gaps |
| `hr_thick` | `0.3` pt | `0.5` pt | Word keeps line widths in eighths of a point |
| `mark_bg` | read | inert | DOCX keeps `==mark==` as text, and this field lets pdfmarq styles carry over |

pdfmarq's style also holds fields for drawing details Word decides itself: `table_pad` and `table_*_thick` widths, `code_block_gap`, `code_block_pad` and `code_block_radius`, `quote_*`, `list_indent`, `mono_size`, `*_mode` faces and more.
docmarq has none of them, so styles that set them stay with pdfmarq.
`MarkdownRenderer` takes `font_dir` in docmarq, for mermaid and SVG text; pdfmarq's `PDF` holds its own.

`gutter` of `md_to_docx` is Word's native one, on the left of every page; pdfmarq folds it into the left margin.

## Features

```md
# Headings h1 through h6

**bold** *italic* ***bold italic*** ~~strike~~ `inline code`

- Unordered lists
  - Nested
1. Ordered lists

| GFM | tables |
| --- | -----: |
| A   |  right |

> Blockquote with left border

> [!NOTE]
> GitHub-style callouts: NOTE / TIP / IMPORTANT / WARNING / CAUTION

Footnotes[^1] collect at the end of the document.
[^1]: Definition at end of doc.
```

Fenced code stays plain, its language accepted and ignored, and a `mermaid` block draws a diagram.

Word handles pagination on open, so there's no analytical page-break pass.
Paragraphs and tables reflow naturally.

Table cells and headings hold what paragraphs do: emphasis, code, links, formulas and pictures.
A picture alone in its cell is sized as pdfmarq sizes it.
Inline HTML tags pdfmarq draws, `<b>`, `<strong>`, `<i>`, `<em>`, `<code>` and `<br>`, are drawn alike.
Other raw HTML is dropped, so prefer `---` over `<hr>`.

CommonMark reads an image over a `---` line as a setext heading holding that picture.
`docmarq` keeps it a figure and draws the line as a rule, as the author meant.

## Mixing with core API

```py
from docmarq import DOCX, RichSegment
from docmarq.md import MarkdownRenderer, MarkdownStyle
from docmarq.parts import signatures
with DOCX("out.docx") as doc:
  # Hand-crafted cover page
  doc.font("Calibri", 28, "Bold").para("Title", align="C")
  doc.font(size=11, mode="Regular")
  doc.page_break()
  # Markdown body
  MarkdownRenderer(doc, MarkdownStyle()).render(open("body.md").read())
  # Signing lines
  label = RichSegment("", size=9, color=(0.4, 0.4, 0.4), italic=True)
  signatures(doc, ["Signature"], label, gap=20, width=70, thick=0.5)
```

A cover followed by a paper document, with banner, page number and signing lines, goes through [`docmarq.paper.md_into`](../paper/readme.md#md_into).

## Math formulas

Inline `$...$` and display `$$...$$` (also ` ```math ` fences) render as **native Word equations (OMML)**: editable in Word's equation editor, selectable, and scaling with font and zoom.
The converter is self-contained, built straight on OOXML with no extra runtime dependency, and covers common markdown math:

```md
Inline $E = mc^2$ and the quadratic root $x = \frac{-b \pm \sqrt{b^2-4ac}}{2a}$.

$$\sum_{i=1}^{n} i = \frac{n(n+1)}{2}$$

$$f(x) = \begin{cases} 1 & x > 0 \\ 0 & x \le 0 \end{cases}$$
```

Supported:

- superscripts and subscripts, `\frac` / `\dfrac` / `\tfrac` / `\binom`, `\sqrt` and `\sqrt[n]`
- big operators (`\sum`, `\prod`, `\int`, `\oint`, ...) with limits
- Greek, relation, operator, arrow and set symbols, functions (`\sin`, `\log`, `\lim_{...}`, ...)
- delimiters (`\left ... \right`), accents (`\hat`, `\vec`, `\bar`, `\dot`, ...), `\overline` / `\underline`
- matrices (`matrix` / `pmatrix` / `bmatrix` / `vmatrix` / `cases`)
- font commands (`\mathbb`, `\mathcal`, `\mathbf`, `\mathrm`, `\text`, ...)

LaTeX outside this subset falls back to a **matplotlib-rendered image**, so formulas still appear and raw `$...$` never does.
Inline fallback images are baseline-aligned.
`\tag{...}` becomes a right-aligned equation label, Word style.

```py
MarkdownStyle(
  math_enable=True,     # False leaves `$...$` as plain text
  math_fontset="stix",  # fallback image fontset (matplotlib mathtext)
)
```

Image fallback needs matplotlib (`pip install docmarq[math]`).
Without it, or where matplotlib cannot draw them either, formulas stay in the document as code, with a warning naming the reason.

## Not supported (use `pdfmarq` if you need them)

- Syntax highlighting in fenced code _(language hint is accepted, ignored)_
- Task lists, `==mark==`, `^sup^`, `~sub~`, emoji shortcodes and definition lists, which stay literal text
- Clickable footnote references: `[^1]` prints superscript `[1]`, and definitions collect at the end

## Optional deps for features

Installed by `pip install docmarq[md]`:
- `markdown-it-py`, `mdit-py-plugins`: parser + GFM plugins
- `PyYAML`: frontmatter

System tool via npm, **not on PyPI**:
- `mermaid-cli` for ` ```mermaid ` blocks: `npm install -g @mermaid-js/mermaid-cli`.
  Without it diagram source goes to `mermaid.ink` over HTTP, with one warning per process.
  `mermaid_remote=False` keeps it offline and renders a code block instead.

Missing dependencies degrade their feature, never the document: diagrams and formulas come out as their own source, with a warning naming the reason.

## Drawings kept on disk

Drawn diagrams stay in `~/.cache/marq`, where the next document finds them, and pdfmarq reads the same ones.
`MARQ_CACHE_DIR` in the environment names another folder.
