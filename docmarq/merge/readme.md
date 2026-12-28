# `docmarq.merge`

Mail merge: a markdown template filled with one record gives one document, with a list of records one document per record.
Requires `pip install docmarq[md]`.
How to write templates is in the [markdown guide](../md/guide.md#templates).

Filled text is plain markdown, so it goes to any document package: `docmarq.paper`, `docmarq.legal`, after a cover through `md_into`, or as language versions side by side.

## `fill`: one record

```py
from docmarq.legal import md_to_docx, md_parallel_to_docx, lang_style
from docmarq.merge import fill

record = {"name": "Jan", "surname": "Kowalski", "signed": "2026-01-12"}
md_to_docx(fill(template, record), "contract.docx", style=lang_style("pl"))
md_to_docx(fill(notice), "notice.docx") # a template whose own `vars` fill it, no record
pl, en = fill([template_pl, template_en], record) # language versions, in the order given
md_parallel_to_docx([pl, en], "contract-pl-en.docx", styles=[lang_style("pl"), lang_style("en")])
md_to_docx(fill(certificates, {"people": rows}), "certificates.docx") # a table as one document
```

`fill` returns markdown, or a list of it for a list of templates.
A table given as one field makes one document, its template looping over records with page breaks between them.
Its rows then skip checks of `merge`: empty rows, cells past the header and byte-order mark.

## `merge`: list of records

```py
import csv
from pathlib import Path
from docmarq.legal import md_to_docx, lang_style
from docmarq.merge import merge

HERE = Path(__file__).parent
STYLE = lang_style("pl")
template = (HERE / "contract.md").read_text(encoding="utf-8")
with open(HERE / "people.csv", encoding="utf-8-sig", newline="") as file:
  rows = list(csv.DictReader(file, delimiter=";"))
for doc in merge(template, rows, name="{{ surname }}-{{ name }}",
    base_dir=HERE, date_format=STYLE.date_format, lang="pl"):
  md_to_docx(doc.text, str(HERE / "out" / f"{doc.name}.docx"), style=STYLE, base_dir=str(HERE))
```

Each result is `Merged(name, text, data)`:
- `name`: file name from the `name` pattern, which sees the fields and `n`, the record number; without a pattern, that number zero-padded;
- `text`: filled markdown, a list of them when `template` is a list of language versions;
- `data`: the record itself, for anything your loop sets per record, as `replace(STYLE, sign=[...])`.

`base_dir` is the root of `{% include %}`, `date_format` the format of `date`, and `lang` gives separators of `number`, in `fill` as in `merge`.

## Records

Records are mappings, field name to value: one goes to `fill`, a list of them to `merge`.
Reading files is up to the caller: a JSON object or YAML mapping is one record, and `csv.DictReader` or a JSON array gives a list of them as it is.
CSV readers settle separator, encoding and quoting; values are taken as they come, text or typed.
A list given to `fill`, or one mapping to `merge`, raises `TypeError` naming the other.

## Checks

`merge` checks every record before it returns any, and `fill` its one; `MergeError` lists every problem:
- template syntax, with line of the file, or name and line of an included one;
- frontmatter placeholders without quotes;
- records that are no mappings, are empty, or hold more cells than their header has names;
- field names that are no variable names, or that Jinja keeps for itself, as `true`, `none`, `loop`, `range` and `n`;
- byte-order mark before the first field name, from CSV read without `utf-8-sig`;
- empty `vars` entries that a record does not fill;
- fields the template reads and the record lacks, with line of the template or included file;
- problems in one of several language versions, with its number;
- file names that come out empty or repeat, letter case aside.

```text
2 of 120 records cannot be filled:
  record 7 (Kowalski-Jan): `id_card` is required and empty
  record 12 (Nowak-Anna): line 14: 'rate_gross' is undefined
```

Fields no template reads give a `RuntimeWarning`, since they are usually typos.

File names lose characters Windows refuses and a dot or space at the end, keep 100 characters at most, and `CON` or `CON.txt` gets `_` before the first dot.

## Sandbox

Templates run in Jinja2's immutable sandbox: they cannot reach Python's internals, files or network, nor change data, so one record never leaks into the next.
- `include` reads only below `base_dir`, and fails without it.
- `**` takes exponents up to 100, and `*` builds at most 100000 characters or items.
- `random` and `lipsum` are gone, so one record always gives one document.

Other ways to spend time or memory remain, such as nested loops or `center`, so services filling templates from strangers run them in a process they can stop.
