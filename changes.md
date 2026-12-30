# Changes `docmarq`

## `0.5.3` Cells, pictures

- Formatting, links, formulas and pictures in table cells
- A diagram, formula or picture left out warns with the reason
- `MARQ_CACHE_DIR` names the folder drawn diagrams stay in
- `emoji_dots` turns 🔴 🟡 🟢 into dots of text, colored in every program
- Large tables set several times faster
- Fix: phone photos stand upright
- Fix: a diagram `mmdc` refuses is no longer sent to mermaid.ink

## `0.5.2` HTML, cover

- `<br>`, `<b>`, `<i>` and `<code>` drawn as in pdfmarq
- `legal.md_into` writes a letter or contract after your own pages, such as a cover
- Fix: lists, tables, code and formulas in a quote no longer fall apart or out of it
- Fix: a table inside a cell no longer runs past its edge
- Fix: the page stays A4 under any `unit=`

## `0.5.1` Columns & layout

- Two columns in any document, balanced by Word, `<!-- group wide -->` across the page
- A table too narrow for its words says so, and with `floats` goes across the page
- Tables in a face of their own, equation numbers on the left: `font_table`, `math_number_left`
- Printing on both sides, even pages mirrored for binding: `two_sided`
- Table of contents Word fills as it opens the file: `toc()`
- Paragraphs, headers, footers and layout tables through the API alone
- Fixes across formulas and page breaks

## `0.5.0` Slides & articles

- Slides: 16:9 pages, pictures in table cells
- Articles: indented paragraphs, ruled and double-ruled tables, rows kept whole, drop caps
- Word footnotes, numbered, marked or unmarked
- Emoji in an emoji face, so Word no longer prints them as boxes
- No line ends with a lone `w` or `i`, and no unit leaves its number
- Authors with ORCID and e-mail
- Titled bibliography
- Portuguese preset
- Text a package sets itself, written as the engine writes a paragraph
- Fix: images in text and table cells printed as `[image]`
- Fixes across SVG arrowheads, table padding and metadata

## `0.4.1` Mail merge

- Breaking: image helpers moved to `docmarq.images`
- `docmarq.merge`: templates filled from one record or a table
- `DOCX.new_para`, `new_table` and other block calls
- Messages only through `warnings`
- Fix: frontmatter and titles

## `0.4.0` Legal documents

- Breaking: `md_to_docx` and the banner moved to `docmarq.paper`
- Breaking: the markdown engine works in mm only
- `docmarq.legal`: letters, contracts, language versions side by side
- `docmarq.paper.md_into` writes after a cover
- Columns, justified and hyphenated text, small capitals
- Fixes across lists, tables, bookmarks and metadata

## `0.3.7` Table widths

- Table columns sized by content, as in `pdfmarq`

## `0.3.6` SVG fonts

- SVG text uses document fonts, via `register_fonts`

## `0.3.5` Math input

- LaTeX math delimiters `\[...\]` and `\(...\)` accepted
- `\tag{...}` becomes a right-aligned equation label, Word style

## `0.3.4` Image sizing

- Block images fill text width down to `image_min_dpi`
- Images alone in a paragraph become a row of figures, wrapping into a grid
- Mermaid diagrams size like any other figure
- Block images centred by default, matching `pdfmarq`
- Fix: `scale=` assumed 96 DPI

## `0.3.3` Numbering & lists

- Ordered lists keep author's numbering, `ordered(start=)`
- SVG rasterizer moved to `docmarq.svg`, usable without markdown
- `mermaid_remote=False` keeps diagram source off the network
- Fix: paragraph properties in OOXML order, blocks inside list items

## `0.3.2` Naming

- Style fields renamed: `font_body`, `banner`, `banner_compact`, `sign`
- Sign scenarios from `sign_labels`

## `0.3.1` Sharp SVG

- SVG → PNG at higher resolution
- `svglib`, `rlPyCairo`, `Pillow` as core deps

## `0.3.0` Caller-owned styling

- Breaking: `render:` block dropped, `page=A4` replaces `width` / `height` / `landscape`, `para_gap_pt` → `para_gap`
- Signature block, `entity` / `address`, duplicate-title skip
- Fixes across Word styles, tables, images and metadata

## `0.2.2` Inline code styling

- Inline `code` honors `mono_family` + code colors
- Warnings: code block in blockquote, missing `PyYAML`

## `0.2.1` SVG deps

- `svglib` + `rlPyCairo` included in `docmarq[md]`

## `0.2.0` Math & gutter

- Math formulas → native Word equations _(OMML)_ + image fallback
- `render:` keys `gutter`, `header`
- Wider paragraph spacing

## `0.1.1` Fonts & mermaid

- `.svg` image conversion
- `head_family` for heading typography
- Frontmatter `logo:` via `base_dir`
- `render:` keys
- Mermaid: info-string DSL, `font_body` labels

## `0.1.0` Initial release

Fluent `.docx` generation.
The `[md]` extra renders markdown with banner headers, mermaid diagrams and GitHub callouts.
