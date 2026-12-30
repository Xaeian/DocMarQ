# tests/conftest.py

"""
Collect only functions defined in the test module, since `python_functions = ["*"]`.
Carries the shared DOCX validator too.
"""

import inspect
from pathlib import Path
from PIL import Image

def pytest_pycollect_makeitem(collector, name, obj):
  if inspect.isfunction(obj) and obj.__module__ != collector.obj.__name__:
    return [] # ignore library functions imported into the test file

# The page the tests' positions and breaks were measured on, whatever margin the library
# takes by default: a test of the default reads `Defaults.MARGIN` instead
MARGIN = 20

#--------------------------------------------------------------------------------------- Assertions

def assert_valid_docx(path:str|Path, min_size:int=2000):
  """Validate that `path` points to a real-looking DOCX file (ZIP magic `PK\\x03\\x04`)."""
  p = Path(path)
  assert p.exists(), f"DOCX not created: {p}"
  size = p.stat().st_size
  assert size >= min_size, f"DOCX suspiciously small ({size} bytes): {p}"
  with p.open("rb") as f:
    head = f.read(4)
  assert head == b"PK\x03\x04", f"Not a DOCX/ZIP (header={head!r}): {p}"

#--------------------------------------------------------------------------------------- Inspection

def docx_text(path:str) -> str:
  """Every string in the document, table cells included."""
  import docx
  d = docx.Document(path)
  parts = [p.text for p in d.paragraphs]
  for table in d.tables:
    for row in table.rows:
      parts += [c.text for c in row.cells]
  return "\n".join(parts)

def docx_runs(paragraph) -> dict:
  """The runs of `paragraph` by their text, those of its links too."""
  from docx.oxml.ns import qn
  from docx.text.run import Run
  found = [Run(r, paragraph) for r in paragraph._p.iter(qn("w:r"))]
  return {run.text: run for run in found if run.text}

def docx_link(paragraph, text:str) -> str:
  """Where the link on `text` leads: an address, or `#` and a bookmark."""
  from docx.oxml.ns import qn
  link = docx_runs(paragraph)[text]._r.getparent()
  rid = link.get(qn("r:id"))
  return paragraph.part.rels[rid].target_ref if rid else "#" + link.get(qn("w:anchor"))

def docx_cell(document, row:int=1, column:int=0):
  """The paragraph of a cell in the first table, by default the first under the header."""
  return document.tables[0].cell(row, column).paragraphs[0]

def docx_numbered_paras(path:str) -> list:
  """`(text, style, numId)` for every non-empty paragraph."""
  import docx
  from docx.oxml.ns import qn
  out = []
  for p in docx.Document(path).paragraphs:
    if not p.text: continue
    num_id = None
    pPr = p._p.find(qn("w:pPr"))
    if pPr is not None:
      numPr = pPr.find(qn("w:numPr"))
      if numPr is not None:
        el = numPr.find(qn("w:numId"))
        num_id = el.get(qn("w:val")) if el is not None else None
    out.append((p.text, p.style.name, num_id))
  return out

def docx_start_overrides(path:str) -> dict:
  """`numId → startOverride` for every numbering instance that declares one."""
  import docx
  from docx.oxml.ns import qn
  found = {}
  numbering = docx.Document(path).part.numbering_part.element
  for num in numbering.findall(qn("w:num")):
    override = num.find(qn("w:lvlOverride"))
    if override is None: continue
    start = override.find(qn("w:startOverride"))
    if start is not None:
      found[num.get(qn("w:numId"))] = start.get(qn("w:val"))
  return found

def docx_ppr_children(path:str) -> list:
  """Child-tag lists of every `pPr` that carries a border or shading."""
  import docx
  from docx.oxml.ns import qn
  out = []
  for p in docx.Document(path).paragraphs:
    pPr = p._p.find(qn("w:pPr"))
    if pPr is None: continue
    kids = [c.tag.split("}")[1] for c in pPr]
    if "pBdr" in kids or "shd" in kids:
      out.append(kids)
  return out

def docx_grid_mm(path:str) -> list[list[float]]:
  """Grid column widths of every table, in mm."""
  import docx
  return [[col.w.mm for col in t._tbl.tblGrid.gridCol_lst] for t in docx.Document(path).tables]

# Namespaces of the XML parts the tests read.
NS = {
  "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
}

def docx_xml(path:str, part:str="word/document.xml"):
  """Root element of one XML part of the `.docx` at `path`, for `xpath(..., namespaces=NS)`."""
  import zipfile
  from lxml import etree
  with zipfile.ZipFile(path) as z:
    return etree.fromstring(z.read(part))

def field_codes(part) -> list[str]:
  """The instructions of the fields in XML `part`, as Word reads them."""
  return [code.strip() for code in part.xpath("//w:instrText/text()", namespaces=NS)]

def twips(mm:float) -> str:
  """`mm` in Word's twentieths of a point, as its XML writes a length."""
  return str(round(mm * 1440 / 25.4))

def attrs(element, *names:str) -> list:
  """The values of the `w:` attributes `names` of `element`, `None` where one is missing."""
  return [element.get(f"{{{NS['w']}}}{name}") for name in names]

#----------------------------------------------------------------------------------------- Pictures

# How a camera held each way keeps an upright picture, by the EXIF turn it writes down
_KEPT = {
  2: Image.Transpose.FLIP_LEFT_RIGHT,
  3: Image.Transpose.ROTATE_180,
  4: Image.Transpose.FLIP_TOP_BOTTOM,
  5: Image.Transpose.TRANSPOSE,
  6: Image.Transpose.ROTATE_90,
  7: Image.Transpose.TRANSVERSE,
  8: Image.Transpose.ROTATE_270,
}

def photo(path:Path, turn:int):
  """A picture blue at its top and red at its left, as a camera held `turn` keeps it."""
  im = Image.new("RGB", (400, 200), "white")
  im.paste("red", (0, 0, 80, 200))
  im.paste("blue", (0, 0, 400, 50))
  if turn > 1: im = im.transpose(_KEPT[turn])
  exif = Image.Exif()
  exif[0x0112] = turn
  im.save(path, exif=exif)

def upright(color_at) -> bool:
  """True for a `photo` standing upright, `color_at(x, y)` telling its color there, in shares."""
  seen = ["".join("01"[v > 127] for v in color_at(x, y)[:3])
    for x, y in ((.5, .1), (.1, .6), (.9, .6), (.5, .9))]
  return seen == ["001", "100", "111", "111"] # blue on top, red on the left, white elsewhere

def docx_media(path:str|Path) -> list[tuple[str, Image.Image]]:
  """Name and picture of each image in the DOCX at `path`."""
  import zipfile
  with zipfile.ZipFile(path) as kept:
    return [(name, Image.open(kept.open(name)).convert("RGB")) for name in kept.namelist()
      if name.startswith("word/media/")]
