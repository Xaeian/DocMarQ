# docmarq/emoji.py

"""
Emoji set in a face that has them, for `DOCX.emoji()`.

Word draws a character its run's font lacks as an empty box, and text faces hold no emoji.
`font_emoji` gives each stretch of emoji a run of its own in an emoji face, before saving.
A symbol of the text block, as a tick or a star, stays in the text face,
which Word fills in from a symbol face, unless `U+FE0F` after it asks for an emoji.
`dot_emoji` writes colored discs as text, for programs that draw an emoji face in black alone.
"""
import copy, re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor
from docx.text.run import Run
from .utils import text_element

EMOJI_FONT = "Segoe UI Emoji" # on macOS Word puts Apple Color Emoji in its place
# One emoji: a pictograph, or a symbol `U+FE0F` asks to show as one, as a heart, `©` or a keycap
_ONE = r"(?:[\U0001F000-\U0001FAFF]|[#*0-9\u00A9\u00AE\u203C-\u2BFF]\uFE0F\u20E3?)"
# Emoji side by side, a selector after one and a joiner between two kept inside, never alone
_EMOJI = re.compile(rf"{_ONE}(?:\uFE0F|\u200D?{_ONE})*")
_FONT_SLOTS = ("ascii", "hAnsi", "eastAsia", "cs")

_DOT_FONT = "Segoe UI Symbol" # its `●` is large, text faces draw a small one
# Colored disc → color of its dot, dark enough for white paper
_DOTS = {
  "🔴": "D22F27",
  "🟠": "E27022",
  "🟡": "F1B31C",
  "🟢": "5C9E31",
  "🔵": "1E50A0",
  "🟣": "8967AA",
  "🟤": "6A462F",
}
_DOT = re.compile(f"[{''.join(_DOTS)}]")

def font_emoji(root, font:str=EMOJI_FONT) -> None:
  """Every stretch of emoji in the text under `root` set in `font`."""
  for run in _cut(root, _EMOJI): _font(run, font)

def dot_emoji(root) -> None:
  """Every colored disc in the text under `root`, as 🟢, turned into `●` in its color."""
  for element in _cut(root, _DOT):
    run = Run(element, None)
    run.font.color.rgb = RGBColor.from_string(_DOTS[run.text])
    run.text = "●"
    _font(element, _DOT_FONT)

def _cut(root, pattern:re.Pattern) -> list:
  """
  Every run under `root` whose text matches `pattern` cut where matches start and end, in order,
  and every other child, as a tab or a break, put in a run of its own.
  Returns the runs of the matches.
  """
  found = []
  for run in list(root.iter(qn("w:r"))):
    if not any(t.text and pattern.search(t.text) for t in run.findall(qn("w:t"))): continue
    rpr = run.find(qn("w:rPr"))
    for child in [c for c in run if c is not rpr]:
      pieces = _pieces(child.text, pattern) if child.tag == qn("w:t") and child.text else [None]
      for piece in pieces:
        part = run.makeelement(run.tag, run.attrib)
        if rpr is not None: part.append(copy.deepcopy(rpr))
        part.append(child if piece is None else text_element(piece))
        run.addprevious(part)
        if piece is not None and pattern.fullmatch(piece): found.append(part)
    run.getparent().remove(run)
  return found

def _pieces(text:str, pattern:re.Pattern) -> list[str]:
  """`text` cut where matches of `pattern` start and end."""
  out, start = [], 0
  for m in pattern.finditer(text):
    if m.start() > start: out.append(text[start:m.start()])
    out.append(m.group())
    start = m.end()
  if start < len(text): out.append(text[start:])
  return out

def _font(run, font:str):
  """`run` set in `font` for every script, its theme fonts dropped."""
  rpr = run.find(qn("w:rPr"))
  if rpr is None:
    rpr = OxmlElement("w:rPr")
    run.insert(0, rpr)
  fonts = rpr.find(qn("w:rFonts"))
  if fonts is None:
    fonts = OxmlElement("w:rFonts")
    style = rpr.find(qn("w:rStyle"))
    rpr.insert(0 if style is None else 1, fonts) # schema order: `w:rStyle`, then `w:rFonts`
  for name in list(fonts.attrib):
    if name.lower().endswith("theme"): del fonts.attrib[name]
  for slot in _FONT_SLOTS:
    fonts.set(qn(f"w:{slot}"), font)
