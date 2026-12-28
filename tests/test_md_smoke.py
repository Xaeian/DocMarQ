# tests/test_md_smoke.py

"""Markdown rendering smoke: small samples through `md_to_docx` produce valid DOCX (no crash)."""

import warnings
import pytest
from conftest import NS, assert_valid_docx, docx_text, docx_xml
from docmarq import DOCX
from docmarq.md import MarkdownRenderer
from docmarq.paper import md_to_docx, lang_style
from docmarq.constants import A4

#----------------------------------------------------------------------------------------- Markdown

def md_minimal_renders(tmp_path):
  path = tmp_path / "min.docx"
  md_to_docx("# Title\n\nHello world.", str(path))
  assert_valid_docx(path)

def md_all_headings_render(tmp_path):
  path = tmp_path / "head.docx"
  md_to_docx(
    "# H1\n## H2\n### H3\n#### H4\n##### H5\n###### H6\n\nbody",
    str(path),
  )
  assert_valid_docx(path)

def md_emphasis_and_code(tmp_path):
  path = tmp_path / "em.docx"
  src = "Plain **bold**, *italic*, `code`, ~~strike~~, [link](https://x.com)."
  md_to_docx(src, str(path))
  assert_valid_docx(path)

def md_inline_html_tags(tmp_path):
  # The tags pdfmarq draws: a line broken in a paragraph and in a cell, words kept apart
  path = tmp_path / "html.docx"
  src = "one<br>two <b>bold</b> <i>slant</i> <code>mono</code>\n\n| a<br>b |\n| --- |\n| c |\n"
  md_to_docx(src, str(path))
  text = docx_text(path)
  assert "one\ntwo" in text and "a\nb" in text
  root = docx_xml(path)
  def props(word): return root.xpath(f"//w:r[contains(w:t, '{word}')]/w:rPr", namespaces=NS)[0]
  assert props("bold").xpath("w:b", namespaces=NS)
  assert props("slant").xpath("w:i", namespaces=NS)
  def face(word): return props(word).xpath("w:rFonts/@w:ascii", namespaces=NS)
  assert face("mono") and face("mono") != face("slant")

def md_lists_bullet_and_ordered(tmp_path):
  path = tmp_path / "lists.docx"
  md_to_docx("- a\n- b\n\n1. one\n2. two", str(path))
  assert_valid_docx(path)

def md_table_renders(tmp_path):
  path = tmp_path / "tab.docx"
  src = (
    "| A | B | C |\n"
    "|---|--:|:-:|\n"
    "| a | 1 | x |\n"
    "| b | 2 | y |\n"
  )
  md_to_docx(src, str(path))
  assert_valid_docx(path)

def md_blockquote_and_callout(tmp_path):
  path = tmp_path / "bq.docx"
  src = "> normal quote\n\n> [!NOTE]\n> note callout"
  md_to_docx(src, str(path))
  assert_valid_docx(path)

def a_formula_in_a_quote_sheds_the_marks_of_its_lines(tmp_path):
  pytest.importorskip("mdit_py_plugins", minversion="0.7") # as the extra asks
  renderer = MarkdownRenderer(DOCX(str(tmp_path / "q.docx")))
  def formula(md): return [t.content.split() for t in renderer.parse(md) if t.type == "math_block"]
  assert formula("> $$\n> a > b\n> $$\n") == [["a", ">", "b"]]
  assert formula("> > $$\n> > a\n> > > b\n> > $$\n") == [["a", ">", "b"]] # its own `>` stays
  assert formula("- > $$\n  > a\n  > $$\n") == [["a"]]
  assert formula("$$\na\n> b\n$$\n") == [["a", ">", "b"]] # no quote, no marks

def a_quote_holds_any_block(tmp_path):
  path = tmp_path / "quote.docx"
  src = ("> [!NOTE]\n> Before.\n>\n> - one\n> - two\n>\n> 1. first\n>\n> $$a > b$$\n>\n"
    "> ```\n> x = 1\n> ```\n>\n> | A |\n> |---|\n> | 1 |\n\nAfter.\n")
  with warnings.catch_warnings():
    warnings.simplefilter("error")
    md_to_docx(src, str(path))
  assert_valid_docx(path)
  body = docx_xml(path).find("w:body", NS)
  [quote] = body.findall("w:tbl", NS)
  cell = quote.find("w:tr/w:tc", NS)
  paras = [("".join(p.itertext()), p.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS))
    for p in cell.findall("w:p", NS)]
  assert paras == [("Note", ""), ("Before.", ""), ("one", "ListBullet"), ("two", "ListBullet"),
    ("first", "ListNumber"), ("a>b", ""), ("x = 1", ""), ("", "")]
  assert ["".join(c.itertext()) for c in cell.findall("w:tbl//w:tc", NS)] == ["A", "1"]
  assert "After." in ["".join(p.itertext()) for p in body.findall("w:p", NS)]

def a_quote_of_paragraphs_alone_needs_no_cell(tmp_path):
  path = tmp_path / "plain.docx"
  md_to_docx("> One.\n>\n> Two.\n\n> [!TIP]\n> Three.\n", str(path))
  body = docx_xml(path).find("w:body", NS)
  assert not body.findall("w:tbl", NS)
  assert len(body.xpath("w:p[w:pPr/w:pBdr/w:left]", namespaces=NS)) == 4 # the title of the tip too

def md_frontmatter_metadata(tmp_path):
  path = tmp_path / "fm.docx"
  src = "---\ntitle: Doc\nauthor: Xaeian\n---\n\n# Doc\n\nBody."
  md_to_docx(src, str(path))
  assert_valid_docx(path)

def md_page_landscape_flips_page(tmp_path):
  # Orientation comes from `page=`, never from the document
  path = tmp_path / "ls.docx"
  doc = md_to_docx("# Wide content", str(path), page=A4.landscape())
  assert doc.page_width > doc.page_height
  assert_valid_docx(path)

def md_frontmatter_never_sets_geometry(tmp_path):
  # A leftover `render:` block is inert content, not configuration
  src = "---\nrender:\n  landscape: true\n---\n\n# Content"
  doc = md_to_docx(src, str(tmp_path / "inert.docx"))
  assert doc.page_width < doc.page_height

@pytest.mark.parametrize("label, title", [
  (None, None), ("Bibliografia", "Bibliografia"), (True, "Literatura"),
], ids=["rule", "own word", "language word"])
def md_footnote_label_titles_the_bibliography(tmp_path, label, title):
  # A rule by default, or a title: the style's own word, or its language's with `True`.
  # It starts no page of its own: a page break is the author's, put where it is wanted.
  path = str(tmp_path / "fn.docx")
  style = lang_style("pl", footnote_label=label)
  md_to_docx("Body[^1].\n\n[^1]: footnote text.", path, style=style)
  titles = {"Literatura", "Bibliografia", "References"} & set(docx_text(path).split())
  assert titles == ({title} if title else set())
  assert not docx_xml(path, "word/document.xml").xpath(
    "//w:br[@w:type='page'] | //w:pageBreakBefore", namespaces=NS)
  assert not docx_xml(path, "word/styles.xml").xpath(
    "//w:style[@w:styleId='Heading2']//w:pageBreakBefore", namespaces=NS)

@pytest.mark.parametrize("src, title", [
  ("Body[^1].\n\n[^1]: footnote text.", "Literatura"),
  ("Body[^1].\n\n### Bibliografia\n\n[^1]: footnote text.", "Bibliografia"),
], ids=["language word", "own heading"])
def md_paper_titles_the_bibliography_unasked(tmp_path, src, title):
  # A paper titles its footnotes in its language, unless it ends with a heading of its own
  path = str(tmp_path / "fn.docx")
  md_to_docx(src, path, style=lang_style("pl"))
  words = docx_text(path).split()
  assert [w for w in words if w in {"Literatura", "Bibliografia"}] == [title]
  assert not docx_xml(path, "word/document.xml").xpath("//w:pBdr", namespaces=NS) # no rule

def md_paper_bibliography_title_sits_where_an_authors_would(tmp_path):
  # The title a paper adds is written as an author's `## Literatura` is, to the last attribute
  from lxml import etree
  bodies = []
  for name, heading in (("auto", ""), ("authored", "## Literatura\n\n")):
    path = str(tmp_path / f"{name}.docx")
    md_to_docx(f"Body[^1].\n\n{heading}[^1]: footnote text.", path, style=lang_style("pl"))
    bodies.append(etree.tostring(docx_xml(path)))
  assert bodies[0] == bodies[1]

def md_only_a_paper_titles_the_bibliography_unasked():
  # The bare engine and an act keep the thin rule over their footnotes
  from docmarq.md import MarkdownStyle
  from docmarq.legal import LegalStyle
  from docmarq.paper import PaperStyle
  assert MarkdownStyle().footnote_label is None
  assert LegalStyle().footnote_label is None
  assert PaperStyle().footnote_label is True

def md_bibliography_title_is_a_heading_like_any_other(tmp_path):
  # In the headings' font, with an anchor a link can reach
  path = str(tmp_path / "fn.docx")
  md_to_docx("## Section\n\nBody[^1].\n\n[^1]: footnote text.", path,
    style=lang_style("pl", font_head="Georgia"))
  title = docx_xml(path, "word/document.xml").xpath(
    "//w:p[w:pPr/w:pStyle/@w:val='Heading2'][.//w:t='Literatura']", namespaces=NS)[0]
  assert title.xpath(".//w:rFonts/@w:ascii", namespaces=NS) == ["Georgia"]
  assert title.xpath(".//w:bookmarkStart/@w:name", namespaces=NS)

def md_table_takes_a_face_of_its_own(tmp_path):
  # A journal sets its tables in a narrower face than its text
  path = str(tmp_path / "face.docx")
  md_to_docx("Words before.\n\n| Name | Value |\n|---|---|\n| one | 1 |\n", path,
    style=lang_style("en", font_table="Arial Narrow"))
  body = docx_xml(path, "word/document.xml")
  faces = body.xpath("//w:tc//w:r/w:rPr/w:rFonts/@w:ascii", namespaces=NS)
  assert faces == ["Arial Narrow"] * 4 # the header's two cells and the row's
  assert not body.xpath("//w:p[not(ancestor::w:tc)]//w:rFonts[@w:ascii='Arial Narrow']",
    namespaces=NS)

def md_paragraph_going_on_under_a_formula_keeps_flush(tmp_path):
  # `where ...` goes on with the sentence the formula stands in, as books and journals set it
  path = str(tmp_path / "flush.docx")
  md_to_docx("Text above it.\n\n$$E = I R$$\n\nwhere I is the current.\n\nNew paragraph.\n",
    path, style=lang_style("en", first_indent=5))
  paras = docx_xml(path, "word/document.xml").xpath("//w:body/w:p", namespaces=NS)
  def indent(start:str) -> str:
    para = next(p for p in paras if "".join(p.itertext()).startswith(start))
    return para.xpath("string(w:pPr/w:ind/@w:firstLine)", namespaces=NS)
  assert indent("where") == "" and indent("New") == indent("Text") != ""
