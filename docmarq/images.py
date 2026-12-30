# docmarq/images.py

"""
Pictures for Word: an image as a PNG or JPEG Word takes, an SVG drawing carried beside its PNG,
and the offsets python-docx leaves out.
The markdown engine embeds its figures through these, the paper banner its logo.
"""
import io, os
from pathlib import Path
from PIL import Image, ImageOps
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from .svg import svg_to_png_buffer, is_svg, drawn_only

_SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}" # the extension Word 2016 keeps an SVG in
_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

#------------------------------------------------------------------------------------------ Upright

def exif_turn(im) -> int:
  """
  How EXIF says to turn the picture `im`, just opened, to see it upright:
  `1` for not at all, `2` to `8` as in its table, the sides swapping from `5` on.
  """
  try:
    turn = im.getexif().get(0x0112) if "exif" in im.info else 1 # a TIFF Pillow turns itself
  except Exception: return 1 # EXIF that does not read turns nothing
  return turn if turn in range(2, 9) else 1

def seen_size(im) -> tuple[int, int]:
  """Pixels across and down of the picture `im`, just opened, once a photo is turned upright."""
  return im.size if exif_turn(im) < 5 else im.size[::-1]

def open_upright(source) -> Image.Image:
  """The picture at `source`, a photo turned as its EXIF says, which Word does not read."""
  im = Image.open(source)
  if exif_turn(im) > 1: ImageOps.exif_transpose(im, in_place=True)
  return im

def upright(path:str):
  """A buffer of the photo at `path` turned upright, `path` itself for any other picture."""
  try:
    with Image.open(path) as im: turned = exif_turn(im) > 1
  except Exception: return path # python-docx tells what is wrong with it
  if not turned: return path
  return preprocess_to_buffer(path) or path

#--------------------------------------------------------------------------------------- Preprocess

def preprocess_to_buffer(path:str):
  """
  Open `path`, crop alpha-transparent borders, re-save into a `BytesIO`,
  a JPEG as a JPEG and the rest as PNG.
  Returns the buffer, or `None` for a file that is no picture or does not read to its end.

  SVG inputs route through `svg_to_png_buffer` first
  since neither Pillow nor python-docx can read them natively.

  Word honors the declared bounding box including transparent margins,
  so uncropped images appear smaller or misaligned.
  Cropping to the opaque content removes that bias.

  Also normalizes format:
  python-docx rejects a JPEG that opens with a non-standard APP segment (e.g. APP2 ICC profile),
  and one saved by Pillow opens with a standard one.
  """
  if not os.path.isfile(path): return None
  if is_svg(path): return svg_to_png_buffer(path)
  buf = io.BytesIO()
  try:
    with open_upright(path) as im:
      if im.format in ("JPEG", "MPO") and im.mode != "CMYK":
        im.format = "JPEG" # `keep` refuses an MPO, a JPEG with more pictures behind it
        im.save(buf, "JPEG", quality="keep", icc_profile=im.info.get("icc_profile"))
      else: _cropped(im).save(buf, "PNG")
  except Exception: return None # a broken file raises whatever its format does
  buf.seek(0)
  return buf

def _cropped(im:Image.Image) -> Image.Image:
  """`im` without its transparent margins, in a mode Word takes."""
  if im.mode == "P": im = im.convert("RGBA") # so that `getbbox` sees alpha
  if im.mode.startswith("I"): im = im.convert("I").point(lambda v: v / 256) # else clipped to white
  if im.mode in ("RGBA", "LA"): return im.crop(im.getbbox()) # the whole of an empty one
  return im if im.mode == "RGB" else im.convert("RGB")

#------------------------------------------------------------------------------------------ Picture

def add_picture(run, source, **size):
  """
  `source` as a picture of `run`, `size` as python-docx takes it.
  The PNG of an SVG drawing carries the drawing too, as Word 2016 keeps one: Word and LibreOffice
  draw its vectors, sharp at any size, an older reader the PNG.
  An SVG holding text stays a PNG alone, its text set here in faces a reader may lack.
  """
  shape = run.add_picture(source, **size)
  svg = getattr(source, "svg", "")
  if svg and drawn_only(svg): _carry_svg(run, svg)
  return shape

def _carry_svg(run, path:str):
  """The SVG at `path` beside the PNG of the last picture of `run`, one part for each drawing."""
  part, data = run.part, Path(path).read_bytes()
  svg = next((p for p in part.package.iter_parts()
    if p.content_type == "image/svg+xml" and p.blob == data), None)
  if svg is None:
    svg = Part(part.package.next_partname("/word/media/image%d.svg"), "image/svg+xml", data,
      part.package)
  ext_list, ext = OxmlElement("a:extLst"), OxmlElement("a:ext")
  ext.set("uri", _SVG_EXT)
  blip = ext.makeelement(f"{{{_ASVG}}}svgBlip", nsmap={"asvg": _ASVG})
  blip.set(qn("r:embed"), part.relate_to(svg, RT.IMAGE))
  ext.append(blip)
  ext_list.append(ext)
  run._r.xpath(".//a:blip")[-1].append(ext_list)

#---------------------------------------------------------------------------------- Picture offsets

_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

def pin_offsets(run):
  """
  Set `distT/B/L/R="0"` and inject a zero `<wp:effectExtent>` on every `<wp:inline>` in this run.
  python-docx omits these;
  LibreOffice and some Word versions render a small horizontal offset when they are absent.
  """
  def wp(tag):
    return f"{{{_WP_NS}}}{tag}"
  for inline in run._element.findall(f".//{wp('inline')}"):
    for attr in ("distT", "distB", "distL", "distR"):
      inline.set(attr, "0")
    eff = inline.find(wp("effectExtent"))
    if eff is None:
      eff = OxmlElement("wp:effectExtent")
      for attr in ("l", "t", "r", "b"):
        eff.set(attr, "0")
      # OOXML schema order: `extent` → `effectExtent` → `docPr` → ...
      extent = inline.find(wp("extent"))
      if extent is not None:
        idx = list(inline).index(extent) + 1
        inline.insert(idx, eff)
      else:
        inline.insert(0, eff)
