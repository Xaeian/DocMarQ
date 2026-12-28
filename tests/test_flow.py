# tests/test_flow.py

"""Engine options: justified, hyphenated and kept text, heading looks, list delimiters, parts."""

import pytest
from lxml import etree
from docmarq import DOCX
from docmarq.md import MarkdownRenderer, MarkdownStyle, top_blocks, bind_letters
from docmarq.emoji import EMOJI_FONT
from conftest import NS, docx_xml

TEXT = "# Title\n\n## Section\n\nA paragraph.\n\n- one\n- two\n\n> quoted\n\n1) first\n2) second\n"

@pytest.fixture
def render(tmp_path):
  """Write `md` with `MarkdownStyle(**style)` into a fresh document, return its body."""
  def run(md:str, **style):
    doc = DOCX(str(tmp_path / "flow.docx"))
    MarkdownRenderer(doc, MarkdownStyle(**style)).render(md)
    doc.save()
    return docx_xml(doc.path)
  return run

@pytest.fixture
def para_of():
  """`w:pPr` of the paragraph holding `text`."""
  def of(root, text:str):
    return root.xpath(f"//w:p[.//w:t='{text}']/w:pPr", namespaces=NS)[0]
  return of

#---------------------------------------------------------------------------------------- Text flow

def defaults_leave_text_ragged_and_free_to_break(render):
  root = render(TEXT)
  assert not root.xpath("//w:jc[@w:val='both']|//w:keepLines", namespaces=NS)

def justify_sets_body_text_flush(render, para_of):
  root = render(TEXT, justify=True)
  for text in ("A paragraph.", "one", "quoted", "first"):
    assert para_of(root, text).xpath("string(w:jc/@w:val)", namespaces=NS) == "both", text
  assert not root.xpath("//w:p[w:pPr/w:pStyle[starts-with(@w:val, 'Heading')]]/w:pPr/w:jc",
    namespaces=NS)

def keep_together_keeps_paragraphs_and_lists_whole(render, para_of):
  root = render(TEXT, keep_together=True)
  assert para_of(root, "A paragraph.").xpath("w:keepLines", namespaces=NS)
  assert para_of(root, "one").xpath("w:keepNext", namespaces=NS)
  assert not para_of(root, "two").xpath("w:keepNext", namespaces=NS) # the list ends there

def hyphenate_turns_word_hyphenation_on(tmp_path):
  doc = DOCX(str(tmp_path / "h.docx"))
  MarkdownRenderer(doc, MarkdownStyle(hyphenate="de")).render("Text.")
  doc.save()
  assert docx_xml(doc.path, "word/settings.xml").xpath("w:autoHyphenation", namespaces=NS)
  styles = docx_xml(doc.path, "word/styles.xml")
  assert styles.xpath("string(w:docDefaults//w:lang/@w:val)", namespaces=NS) == "de-DE"

def every_preset_language_has_a_word_tag():
  # Word spell-checks and hyphenates by a tag with its region, as `pt-PT`
  from docmarq.core import _lang_tag
  from docmarq.md import LANG_PRESETS
  assert all("-" in _lang_tag(lang) for lang in LANG_PRESETS)

#----------------------------------------------------------------------------------------- Headings

def heading_options_restyle_the_levels(tmp_path):
  doc = DOCX(str(tmp_path / "h.docx"))
  MarkdownRenderer(doc, MarkdownStyle(h1_size=13, h2_size=None, h1_underline=False,
    h2_underline=False, head_mode="Regular"))
  doc.save()
  styles = docx_xml(doc.path, "word/styles.xml")
  def style(level:int):
    return styles.xpath(f"w:style[@w:styleId='Heading{level}']", namespaces=NS)[0]
  assert style(1).xpath("string(w:rPr/w:sz/@w:val)", namespaces=NS) == "26"
  assert style(2).xpath("string(w:rPr/w:sz/@w:val)", namespaces=NS) == "22" # body size
  assert not style(1).xpath("w:pPr/w:pBdr", namespaces=NS)
  assert style(2).xpath("string(w:rPr/w:b/@w:val)", namespaces=NS) == "0"

def head_gaps_add_to_the_paragraph_gap(render):
  root = render("Text.\n\n## Section\n\nMore.", para_gap=2, head_gap_top=2, head_gap_bot=1)
  spacing = root.xpath("//w:p[w:pPr/w:pStyle/@w:val='Heading2']/w:pPr/w:spacing", namespaces=NS)[0]
  before, after = (int(spacing.get(f"{{{NS['w']}}}{k}")) for k in ("before", "after"))
  # 4mm declared above, less the 2mm the paragraph leaves under it, and 1mm below
  assert before == pytest.approx(2 / 25.4 * 1440, abs=2)
  assert after == pytest.approx(1 / 25.4 * 1440, abs=2)

@pytest.mark.parametrize("line, rules", [("---", 1), ("===", 0)])
def image_over_a_line_stays_a_figure(tmp_path, line, rules):
  # CommonMark reads it as a setext heading holding the picture.
  # Only `---` is a rule.
  from PIL import Image
  Image.new("RGB", (40, 20)).save(tmp_path / "pic.png")
  doc = DOCX(str(tmp_path / "s.docx"))
  renderer = MarkdownRenderer(doc, MarkdownStyle(), base_dir=str(tmp_path))
  renderer.render(f"![diagram](pic.png)\n{line}\n")
  doc.save()
  root = docx_xml(doc.path)
  assert root.xpath("//wp:inline", namespaces=NS)
  assert len(root.xpath("//w:pBdr/w:bottom", namespaces=NS)) == rules
  assert not root.xpath("//w:pStyle[starts-with(@w:val, 'Heading')]", namespaces=NS)

#-------------------------------------------------------------------------------------------- Lists

def ordered_list_keeps_the_authors_delimiter(tmp_path):
  doc = DOCX(str(tmp_path / "l.docx"))
  MarkdownRenderer(doc, MarkdownStyle()).render("1) one\n2) two\n\n5. five\n")
  doc.save()
  numbering = docx_xml(doc.path, "word/numbering.xml")
  ids = docx_xml(doc.path).xpath("//w:numPr/w:numId/@w:val", namespaces=NS)
  def delim(num_id:str) -> str:
    return numbering.xpath(f"string(w:num[@w:numId='{num_id}']//w:lvlText/@w:val)",
      namespaces=NS)
  assert (delim(ids[0]), delim(ids[2])) == ("%1)", "") # `.` stays the style's own level

#-------------------------------------------------------------------------------------------- Parts

def parts_render_in_a_look_of_their_own(tmp_path):
  doc = DOCX(str(tmp_path / "p.docx"))
  base = MarkdownStyle()
  renderer = MarkdownRenderer(doc, base)
  tokens = renderer.parse("First.\n\nSecond.\n")
  renderer.index(tokens)
  (a, b), (c, d) = top_blocks(tokens)
  renderer.render_tokens(tokens[a:b], MarkdownStyle(font_body="Cambria", body_size=14))
  renderer.render_tokens(tokens[c:d])
  doc.save()
  root = docx_xml(doc.path)
  def font(text:str) -> tuple:
    rpr = root.xpath(f"//w:r[w:t='{text}']/w:rPr", namespaces=NS)[0]
    return (rpr.xpath("string(w:rFonts/@w:ascii)", namespaces=NS),
      rpr.xpath("string(w:sz/@w:val)", namespaces=NS))
  assert font("First.") == ("Cambria", "28")
  assert font("Second.") == ("Calibri", "22")
  assert renderer.style is base

def top_blocks_tile_the_document(tmp_path):
  renderer = MarkdownRenderer(DOCX(str(tmp_path / "t.docx")))
  tokens = renderer.parse(
    "# Head\n\nText.\n\n- a\n- b\n\n<!-- group -->\n\nOne.\n\nTwo.\n\n<!-- /group -->\n\n---\n")
  blocks = top_blocks(tokens)
  assert blocks[0][0] == 0 and blocks[-1][1] == len(tokens)
  assert all(end == start for (_, end), (start, _) in zip(blocks, blocks[1:]))
  assert [tokens[s].type for s, _ in blocks] \
    == ["heading_open", "paragraph_open", "bullet_list_open", "html_block", "hr"]

def parse_drops_frontmatter(tmp_path):
  renderer = MarkdownRenderer(DOCX(str(tmp_path / "f.docx")))
  tokens = renderer.parse("---\ntitle: Kept out\n---\n\n# Body\n")
  assert tokens[1].content == "Body"

def head_color_and_rule_thickness_reach_word(tmp_path):
  doc = DOCX(str(tmp_path / "c.docx"))
  MarkdownRenderer(doc, MarkdownStyle(head_color=(1, 0, 0), hr_thick=1)).render("# A\n\n---\n")
  doc.save()
  styles = docx_xml(doc.path, "word/styles.xml")
  assert styles.xpath("string(w:style[@w:styleId='Heading1']/w:rPr/w:color/@w:val)",
    namespaces=NS) == "FF0000"
  sizes = docx_xml(doc.path).xpath("//w:p[not(w:pPr/w:pStyle)]/w:pPr/w:pBdr/w:bottom/@w:sz",
    namespaces=NS)
  assert sizes == ["8"] # eighths of a point

def template_headings_stay_without_the_neutral_style(tmp_path):
  def heading1(neutral:bool, md:str|None) -> bytes:
    doc = DOCX(str(tmp_path / f"t{neutral}{md is None}.docx"), neutral_style=neutral)
    if md is not None: MarkdownRenderer(doc, MarkdownStyle(h1_size=30)).render(md)
    doc.save()
    styles = docx_xml(doc.path, "word/styles.xml")
    return etree.tostring(styles.xpath("w:style[@w:styleId='Heading1']", namespaces=NS)[0])
  assert heading1(False, "# Title\n") == heading1(False, None)
  assert heading1(True, "# Title\n") != heading1(True, None)

def repeated_headings_get_numbered_bookmarks(render):
  root = render("## Setup\n\nOne.\n\n## Setup\n\nSee [the second](#setup-1).\n")
  assert root.xpath("//w:bookmarkStart/@w:name", namespaces=NS) == ["setup", "setup-1"]
  assert root.xpath("//w:hyperlink/@w:anchor", namespaces=NS) == ["setup-1"]

#----------------------------------------------------------------------------------------- Up front

def engine_refuses_a_docx_in_another_unit(tmp_path):
  with pytest.raises(ValueError, match="unit"):
    MarkdownRenderer(DOCX(str(tmp_path / "u.docx"), unit="cm"))

def table_rules_fail_before_anything_is_written(tmp_path):
  with pytest.raises(ValueError, match="table rules"):
    MarkdownRenderer(DOCX(str(tmp_path / "t.docx")), MarkdownStyle(table_rules="box"))

#------------------------------------------------------------------------------ Journal typesetting

def first_indent_sets_body_paragraphs_in_but_not_list_items(render, para_of):
  root = render(TEXT, first_indent=3.6)
  assert para_of(root, "A paragraph.").xpath("string(w:ind/@w:firstLine)", namespaces=NS) == "204"
  assert not para_of(root, "one").xpath("w:ind/@w:firstLine", namespaces=NS)

def head_rules_rule_the_ends_and_the_header_only(render):
  root = render("| a | b |\n| - | - |\n| 1 | 2 |\n| 3 | 4 |\n", table_rules="head",
    table_double=True, table_header_bg=None, table_zebra=False)
  borders = root.xpath("//w:tblBorders/*", namespaces=NS)
  # The other sides none, so a template's table style draws no rule of its own
  assert {etree.QName(b).localname: b.get(f"{{{NS['w']}}}val") for b in borders} == {
    "top": "double", "bottom": "double", "left": "none", "right": "none", "insideH": "none",
    "insideV": "none"}
  assert root.xpath("count(//w:tr[1]/w:tc/w:tcPr/w:tcBorders/w:bottom)", namespaces=NS) == 2
  assert root.xpath("count(//w:tbl//w:shd)", namespaces=NS) == 0

def code_block_size_sets_the_listing(render):
  root = render("```\nlisting\n```\n", code_block_size=7)
  assert root.xpath("//w:r[w:t='listing']/w:rPr/w:sz/@w:val", namespaces=NS) == ["14"]

def one_letter_words_keep_to_the_next_by_a_no_break_space(render):
  nbsp = "\u00a0"
  # A letter of the language binds, a capital only where a sentence starts, a unit to its number
  bound = bind_letters("Power 5 V z port, 50 W at a table I shows. W home", "aiouwz")
  assert bound == f"Power 5{nbsp}V z{nbsp}port, 50{nbsp}W at a{nbsp}table I shows. W{nbsp}home"
  assert bind_letters("a cat, 5 V", "") == "a cat, 5 V"
  opened = bind_letters("in (w case) and „w time”", "aiouwz")
  assert opened == f"in (w{nbsp}case) and „w{nbsp}time”"
  def text(md:str, **style) -> str:
    return "".join(render(md, **style).xpath("//w:t/text()", namespaces=NS))
  # Across a soft break and emphasis, with the code left as written
  paragraph = "I saw a\ncat, **a** bird and `a b` code.\n"
  assert text(paragraph, bind_single_letters="a") == f"I saw a{nbsp}cat, a{nbsp}bird and a b code."
  assert nbsp not in text(paragraph)
  assert text("# A plan of a house\n", bind_single_letters="a") == f"A{nbsp}plan of a{nbsp}house"
  cells = render("| A |\n|---|\n| a cat and `a b` |\n", bind_single_letters="a")
  assert cells.xpath("string(//w:tr[2]/w:tc)", namespaces=NS) == f"a{nbsp}cat and a b"

def a_bound_heading_keeps_its_anchor(render):
  body = render("# Plan of a house\n\nSee [it](#plan-of-a-house).\n", bind_single_letters="a")
  anchors = body.xpath("//w:hyperlink/@w:anchor", namespaces=NS)
  assert anchors and set(anchors) <= set(body.xpath("//w:bookmarkStart/@w:name", namespaces=NS))

def binding_takes_letters_not_a_switch(render):
  with pytest.raises(TypeError, match="aiouwz"):
    render("Text.\n", bind_single_letters=True)

def line_height_none_leaves_the_leading_to_the_style(render, para_of):
  line = "w:spacing/@w:line"
  assert para_of(render(TEXT), "A paragraph.").xpath(line, namespaces=NS)
  body = render(TEXT, line_height=None)
  assert not para_of(body, "A paragraph.").xpath(line, namespaces=NS)
  assert not para_of(body, "one").xpath(line, namespaces=NS) # a list item as well

def code_inline_bg_none_leaves_inline_code_unshaded(render):
  shaded = "//w:r[w:t='x']/w:rPr/w:shd"
  assert render("Use `x` here.\n").xpath(shaded, namespaces=NS)
  assert not render("Use `x` here.\n", code_inline_bg=None).xpath(shaded, namespaces=NS)

def the_engine_sets_emoji_in_an_emoji_face(render):
  root = render("Status 🟢 done\n")
  assert root.xpath("//w:r[w:t='🟢']/w:rPr/w:rFonts/@w:ascii", namespaces=NS) == [EMOJI_FONT]

def emoji_font_none_leaves_emoji_as_written(render):
  root = render("Status 🟢 done\n", emoji_font=None)
  assert not root.xpath("//w:rFonts[@w:ascii='Segoe UI Emoji']", namespaces=NS)

def emoji_dots_are_off_unless_asked(render):
  dots = "//w:t[.='●']"
  assert not render("Status 🟢 done\n").xpath(dots, namespaces=NS)
  assert render("Status 🟢 done\n", emoji_dots=True).xpath(dots, namespaces=NS)
  assert render("Status 🟢 done\n", emoji_dots=True, emoji_font=None).xpath(dots, namespaces=NS)

def a_group_with_options_is_one_block(tmp_path):
  renderer = MarkdownRenderer(DOCX(str(tmp_path / "g.docx")))
  tokens = renderer.parse("<!-- group wide -->\n\nOne.\n\nTwo.\n\n<!-- /group -->\n\nThree.\n")
  assert len(top_blocks(tokens)) == 2
