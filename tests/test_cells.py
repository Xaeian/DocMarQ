# tests/test_cells.py

"""
Text of more than one look in a table cell and in a heading:
the emphasis, links, code, formulas and pictures of a paragraph, and columns sized by them.
"""

import pytest
from docx import Document
from docx.oxml.ns import qn
from PIL import Image
from docmarq.md import MarkdownStyle
from docmarq.metrics import text_width_mm
from docmarq.paper import md_to_docx, PaperStyle
from conftest import docx_cell, docx_grid_mm, docx_link, docx_runs

STYLE = MarkdownStyle()
URL = "https://example.com/page"

@pytest.fixture
def render(tmp_path):
  """The document `md` renders to, `blue.png` beside it."""
  Image.new("RGB", (300, 100), "blue").save(tmp_path / "blue.png")
  def made(md:str, **style):
    path = str(tmp_path / "a.docx")
    md_to_docx(md, path, style=PaperStyle(**style), base_dir=str(tmp_path))
    return Document(path)
  return made

#-------------------------------------------------------------------------------------------- Cells

def a_cell_keeps_its_emphasis(render):
  md = "| a |\n|---|\n| **bold** *it* ~~old~~ `code` <b>tag</b> plain |\n"
  found = docx_runs(docx_cell(render(md)))
  assert found["bold"].bold and found["tag"].bold and found["it"].italic
  assert found["old"].font.strike
  assert found["code"].font.name == PaperStyle().font_mono
  assert not found[" plain"].bold

def a_link_in_a_cell_leads_where_it_says(render):
  md = f"# Head\n\n| a |\n|---|\n| [out]({URL}) [**in**](#head) [`code`]({URL}) [no](#none) |\n"
  line = docx_cell(render(md))
  assert docx_link(line, "out") == docx_link(line, "code") == URL
  assert docx_link(line, "in") == "#head" and docx_runs(line)["in"].bold
  assert docx_runs(line)["no"]._r.getparent() is line._p

def a_formula_in_a_cell_is_an_equation(render):
  line = docx_cell(render("| a |\n|---|\n| for $x^2$ |\n"))
  assert len(line._p.findall(qn("m:oMath"))) == 1
  assert line.text == "for "

def a_picture_among_words_of_a_cell_stays_among_them(render):
  line = docx_cell(render("| a |\n|---|\n| see ![Alt](blue.png) here |\n"))
  assert line.text == "see  here"
  assert len(line._p.findall(f".//{qn('wp:inline')}")) == 1

def cells_of_a_header_and_of_a_body_look_alike_formatted_or_not(render):
  document = render("| plain | *it* |\n|---|---|\n| plain | *it* |\n")
  for row in (0, 1):
    plain, styled = (docx_cell(document, row, k) for k in (0, 1))
    a, b = docx_runs(plain)["plain"], docx_runs(styled)["it"]
    assert (a.font.size, a.font.name, bool(a.bold)) == (b.font.size, b.font.name, bool(b.bold))
    for name in ("space_before", "space_after", "line_spacing", "alignment"):
      assert getattr(plain.paragraph_format, name) == getattr(styled.paragraph_format, name)

def a_line_broken_in_a_cell_is_as_tall_as_its_text(render):
  # The break counts to the height of its line, so it takes the size of the text
  line = docx_cell(render("| a |\n|---|\n| one<br>**two** |\n"))
  assert line.text == "one\ntwo"
  assert len({run.font.size for run in line.runs}) == 1

def a_table_leaves_the_text_after_it_as_it_was(render):
  document = render("Before.\n\n| a |\n|---|\n| **b** |\n\nAfter.\n")
  before, after = (docx_runs(p) for p in document.paragraphs if p.text)
  assert before["Before."].font.size == after["After."].font.size
  assert not after["After."].bold

#------------------------------------------------------------------------------------------ Columns

@pytest.mark.parametrize("written, family, ratio, bold", (
  ("`LongIdentifierInCode`", STYLE.font_mono, 0.9, False),
  ("**LongWordInBoldLetters**", "Calibri", 1, True),
  ("**L**ongWordOfTwoLooks", "Calibri", 1, False),
))
def a_column_holds_its_longest_word_as_written(render, tmp_path, written, family, ratio, bold):
  words = "a description long enough to wrap inside its table cell " * 20
  render(f"| a | b |\n|---|---|\n| {written} | {words} |\n", table_size=10)
  text = written.strip("`").replace("*", "")
  width = docx_grid_mm(str(tmp_path / "a.docx"))[0][0] - 2 * STYLE.table_h_pad
  assert width >= text_width_mm(text, family, 10 * ratio, bold)

def a_column_leaves_room_around_operators(render, tmp_path):
  words = "a description long enough to wrap inside its table cell " * 9
  render(f"| a | b |\n|---|---|\n| $a + b - c = 0$ | {words} |\n", table_size=10)
  width = docx_grid_mm(str(tmp_path / "a.docx"))[0][0] - 2 * STYLE.table_h_pad
  signs = text_width_mm("a+b\u2212c=0", "Cambria", 10)
  assert width >= signs + 3 * 10 / 2 * 25.4 / 72 # half an em around each of the three

#----------------------------------------------------------------------------------------- Headings

def a_heading_keeps_its_link_picture_and_note(render):
  md = f"# Head [out]({URL}) ![Alt](blue.png) end[^1]\n\n[^1]: Note.\n"
  heading = render(md).paragraphs[0]
  assert docx_link(heading, "out") == URL
  assert len(heading._p.findall(f".//{qn('wp:inline')}")) == 1
  assert docx_runs(heading)["[1]"].font.superscript

def code_in_a_heading_changes_its_face_alone(render):
  code = docx_runs(render("# Head `code`\n").paragraphs[0])["code"]
  assert code.font.name == PaperStyle().font_mono
  assert [child.tag for child in code._r.rPr] == [qn("w:rFonts")]
