# Legal document guide

How to write markdown for letters, statements and contracts rendered through [`docmarq.legal`](readme.md).

The file is the document: its text, with its facts in frontmatter.
Its look (columns, fonts, signing lines) is chosen at rendering and never written into the file.

## Quick start

```md
---
title: Statement
place: Gdynia
date: 2026-10-07
from: |
  Jan Kowalski
  81/87 Sea Street, 81-225 Gdynia
---

I declare that the information given in the application is true.
```

Rendered with `sign=["legible signature"]` this is a complete statement: sender and date on top, title, text, signing line on the right.

## Frontmatter

YAML between `---` markers at the top.
Every key is optional, and a missing one leaves its element out.

| Key | Where it lands | Notes |
| --- | --- | --- |
| `title` | centred under header rows | the only title, not repeated as `#` in the text; written in normal case, since small capitals come from the style |
| `place`, `date` | right of the sender's first line | bare dates take the format of their language, other text prints as written |
| `from` | top left | YAML block or list, one line each |
| `to` | under the sender, flush with right or left margin | same; side comes from the style |
| `ref` | under the recipient, in bold after its label, `Sygn. akt` in Polish | case number from the court's letter |
| `logo` | own row at the top, or beside title and preamble | position comes from the style, not from the file |
| `attachments` | numbered list under signing lines | YAML list |

`title`, `author`, `subject` and `keywords` also fill document properties Word shows.
Values are plain text: markdown inside them prints as written.

## Typical documents

- **Statement, power of attorney**: `title`, `place`, `date`, `from`, text, one signing line.
- **Letter, application, complaint, notice**: add `to` and, where there are any, `attachments`; letters to a court add `ref`.
- **Contract**: `title`, preamble naming the parties as ordinary text, clauses under `##` headings, two signing lines.
- **Protocol**: like a contract, often with tables in the text.

## Writing the text

Paragraph signs are part of the text, so type them: `## §1. Subject of the contract`.
No § is numbered for you: references like "under §5" are kept true by hand, and statements or letters have no § at all.

- One clause per paragraph or list item.
- Numbered points use `1.` or `1)`: your delimiter is kept, and Word counts on from the first number.
- Everything before the first `##` is the preamble.
  Style may set it apart in its own face, size and spacing.
- `##` headings are set at body size in legal style; write `**§1**.` to make only the number bold when the style sets headings in Regular.

## Two columns

With `columns=2` in the style, the preamble spans the page and clauses from the first `##` flow in two columns.
Word ends columns level on their last page, so contracts that fit one page with their signing lines stay on one page.

## Several language versions

Each language version is an ordinary document in its own file, with its own frontmatter.
Rendered side by side with `md_parallel_to_docx`, top-level blocks pair up in order and every pair starts level.

- Keep the structure identical: same headings at same levels, same paragraphs, lists and tables in the same order.
- Versions with a block more or less, or a heading against a paragraph, are refused with the number of the first block where they part ways.
- Blocks taller than the rest of a page break across it, both versions together.
- `<!-- pagebreak -->` stands between blocks, never inside a quote, list or group.
- Signing lines are shared: give them labels in both languages, `Zleceniodawca / Principal`.

## Pre-flight checklist

1. Title is in frontmatter and not repeated as `#` in the text.
2. Every paragraph sign and every reference to one is typed and matches.
3. Dates are bare `2026-10-07`, unless their wording must stay exactly as written.
4. Language versions have the same block structure, heading for heading.
5. Output has been opened once in Word.
