# tests/test_drawings.py

"""
Diagrams, formulas and images: each is drawn or told about, once,
and what is drawn is kept where the environment says.
`mmdc` and the network are stood in for, so nothing here waits for them.
"""

import os, subprocess, zipfile
from unittest import mock
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier
from types import SimpleNamespace
import pytest
from docx import Document
from PIL import Image
from conftest import docx_media, docx_text, photo, upright
from reportlab.graphics import renderPM
from docmarq import DOCX, legal, svg
from docmarq.md import mermaid
from docmarq.md.cache import keep
from docmarq.md.math import render_math_png
from docmarq.paper import md_to_docx, PaperStyle
from docmarq.warn import measuring, warn_user

DIAGRAM = "flowchart LR\n  A --> B"
WRONG = "flowchart LR\n  A[ --> B"
SHAPES = ("![Alt]({})\n", "Words ![Alt]({}) end.\n", "| a |\n|---|\n| ![Alt]({}) |\n",
  "![Alt]({}) ![Alt]({})\n")

@pytest.fixture(autouse=True)
def fresh(monkeypatch, tmp_path):
  """Nothing drawn by another test, and nothing kept in the real home."""
  monkeypatch.setenv("MARQ_CACHE_DIR", str(tmp_path / "cache"))
  monkeypatch.setattr(Path, "home", lambda: tmp_path / "home")

@pytest.fixture
def mmdc(monkeypatch):
  """An installed `mmdc` drawing a blank picture, or refusing `WRONG`. `wait()` holds it back."""
  def run(cmd, **_):
    source = Path(cmd[cmd.index("-i") + 1]).read_text(encoding="utf-8")
    if source == WRONG:
      return SimpleNamespace(returncode=1, stderr="Error: Parse error on line 2:\n...A[ --> B")
    stand_in.wait()
    Image.new("RGB", (60, 30)).save(cmd[cmd.index("-o") + 1])
    return SimpleNamespace(returncode=0, stderr="")
  stand_in = SimpleNamespace(wait=lambda: None)
  monkeypatch.setattr(mermaid, "shutil", SimpleNamespace(which=lambda name: name))
  monkeypatch.setattr(mermaid, "subprocess",
    SimpleNamespace(run=run, TimeoutExpired=subprocess.TimeoutExpired))
  return stand_in

@pytest.fixture
def sent(monkeypatch):
  """Every address asked for, by a network that answers nothing."""
  asked = []
  def urlopen(request, timeout=None):
    asked.append(request.full_url)
    raise OSError("no network")
  monkeypatch.setattr(mermaid.urllib.request, "urlopen", urlopen)
  monkeypatch.setattr(mermaid, "_REMOTE_WARNED", False)
  return asked

#----------------------------------------------------------------------------------------- Diagrams

def a_refused_diagram_says_why_and_stays_here(mmdc, sent, tmp_path):
  path = str(tmp_path / "a.docx")
  with pytest.warns(RuntimeWarning, match=r"A\[ --> B` left as code: Parse error on line 2$"):
    md_to_docx(f"```mermaid\n{WRONG}\n```\n", path)
  assert not sent
  assert "A[ --> B" in docx_text(path)

def a_diagram_leaves_the_machine_only_without_mmdc_and_when_let(monkeypatch, sent):
  monkeypatch.setattr(mermaid, "shutil", SimpleNamespace(which=lambda name: None))
  with pytest.warns(RuntimeWarning, match="left as code: `mmdc` is not installed"):
    assert mermaid.compile_to_png(DIAGRAM, remote=False) is None
  assert not sent
  with pytest.warns(RuntimeWarning, match="left as code: mermaid.ink did not answer, no network"):
    assert mermaid.compile_to_png(DIAGRAM) is None
  assert len(sent) == 1

def one_diagram_drawn_twice_at_once_reaches_both(mmdc):
  mmdc.wait = Barrier(2, timeout=60).wait # each starts drawing before the other is done
  def drawn(source:str) -> tuple:
    path = mermaid.compile_to_png(source)
    with Image.open(path) as im: return path, im.size # read at once, as a document does
  with ThreadPoolExecutor(2) as pool:
    for k in range(20): # a file replaced under its reader fails now and then
      one, other = pool.map(drawn, [f"{DIAGRAM}{k}"] * 2)
      assert one == other

def a_drawing_kept_stays_where_a_file_cannot_be_replaced_under_its_reader(tmp_path):
  path = tmp_path / "a.png"
  for data in (b"first", b"second"): keep(path, data)
  assert path.read_bytes() == (b"first" if os.name == "nt" else b"second")
  assert os.listdir(tmp_path) == ["a.png"] # and nothing beside it

def the_second_to_draw_waits_until_the_first_can_be_opened(tmp_path, monkeypatch):
  # On Windows a file being moved in is there a moment before it opens
  path = tmp_path / "a.png"
  path.write_bytes(b"first")
  opened = mock.Mock(side_effect=[PermissionError, PermissionError, mock.DEFAULT])
  monkeypatch.setattr(os, "rename", mock.Mock(side_effect=FileExistsError))
  monkeypatch.setattr(Path, "open", opened)
  keep(path, b"second")
  assert opened.call_count == 3

def a_half_written_drawing_is_drawn_again(mmdc):
  path = Path(mermaid.compile_to_png(DIAGRAM))
  path.write_bytes(b"\x89PNG\r\n\x1a\n truncated")
  assert mermaid.compile_to_png(DIAGRAM) == str(path)
  assert Image.open(path).size == (60, 30)

def a_diagram_too_large_to_open_is_code(mmdc, monkeypatch):
  monkeypatch.setattr(Image, "MAX_IMAGE_PIXELS", 100) # raises over twice as many
  with pytest.warns(RuntimeWarning, match="left as code: Image size"):
    assert mermaid.compile_to_png(DIAGRAM) is None

def drawings_are_kept_where_the_environment_says(mmdc, monkeypatch, tmp_path):
  md = f"```mermaid\n{DIAGRAM}\n```\n"
  md_to_docx(md, str(tmp_path / "a.docx"))
  assert [p.relative_to(tmp_path).parts[:2] for p in tmp_path.rglob("*.png")] == [
    ("cache", "mermaid")]
  monkeypatch.delenv("MARQ_CACHE_DIR")
  md_to_docx(md, str(tmp_path / "a.docx"))
  assert len(list((tmp_path / "home").rglob("mermaid/*.png"))) == 1

#----------------------------------------------------------------------------------------- Pictures

@pytest.mark.parametrize("turn", range(1, 9))
def a_photo_stands_as_the_camera_was_held(tmp_path, turn):
  photo(tmp_path / "a.jpg", turn)
  path = str(tmp_path / "a.docx")
  def check():
    [(name, im)] = docx_media(path)
    assert name.endswith(".jpg") and im.size == (400, 200)
    assert upright(lambda x, y: im.getpixel((int(im.width * x), int(im.height * y))))
    box = Document(path).element.body.xpath(".//wp:extent")[0]
    assert box.cx / box.cy == pytest.approx(2, rel=.01)
  for shape in SHAPES:
    md_to_docx(shape.replace("{}", "a.jpg"), path, base_dir=str(tmp_path))
    check()
  with DOCX(path) as doc: doc.image(str(tmp_path / "a.jpg"), width=80)
  check()

@pytest.mark.parametrize("how", (dict(quality=95), dict(icc_profile=b"\0" * 132),
  dict(format="MPO", save_all=True, append_images=[Image.new("RGB", (8, 8))])))
def a_photo_stays_a_jpeg_of_its_size(tmp_path, how):
  noise = Image.effect_noise((900, 600), 60).convert("RGB")
  noise.save(tmp_path / "a.jpg", **how)
  md_to_docx("![Alt](a.jpg)\n", str(tmp_path / "a.docx"), base_dir=str(tmp_path))
  with zipfile.ZipFile(tmp_path / "a.docx") as kept:
    size = kept.getinfo("word/media/image1.jpg").file_size
  assert size == pytest.approx((tmp_path / "a.jpg").stat().st_size, rel=.1)

def a_gray_picture_of_16_bits_keeps_its_shades(tmp_path):
  Image.new("I;16", (60, 30), 128 * 256).save(tmp_path / "a.png")
  md_to_docx("![Alt](a.png)\n", str(tmp_path / "a.docx"), base_dir=str(tmp_path))
  [(_, im)] = docx_media(tmp_path / "a.docx")
  assert im.getpixel((30, 15)) == (128, 128, 128)

@pytest.mark.parametrize("name", ("a.png", "a.jpg", "a.gif", "a.bmp"))
def a_picture_cut_short_is_left_out_and_told(tmp_path, name):
  Image.effect_noise((300, 200), 60).convert("RGB").save(tmp_path / name)
  (tmp_path / name).write_bytes((tmp_path / name).read_bytes()[:-2000])
  for shape in SHAPES:
    with pytest.warns(RuntimeWarning, match=f"^image `{name}` left out: not an image that opens"):
      md_to_docx(shape.replace("{}", name), str(tmp_path / "a.docx"), base_dir=str(tmp_path))
    assert not docx_media(tmp_path / "a.docx")

def an_svg_with_nothing_to_draw_is_left_out_and_told(tmp_path):
  (tmp_path / "a.svg").write_text("<svg", encoding="utf-8")
  for shape in (*SHAPES, "---\ntitle: T\nlogo: {}\n---\n\nBody.\n"):
    with pytest.warns(RuntimeWarning, match="^image `a.svg` left out: not an image that opens"):
      md_to_docx(shape.replace("{}", "a.svg"), str(tmp_path / "a.docx"), base_dir=str(tmp_path))

def a_logo_that_does_not_open_is_told_and_leaves_no_room(tmp_path):
  (tmp_path / "logo.png").write_bytes(b"no picture")
  path = str(tmp_path / "a.docx")
  for to_docx in (md_to_docx, legal.md_to_docx):
    with pytest.warns(RuntimeWarning, match="^image `logo.png` left out: not an image that opens"):
      to_docx("---\ntitle: T\nlogo: logo.png\n---\n\nBody.\n", path, base_dir=str(tmp_path))
    found = Document(path).element.xml
    to_docx("---\ntitle: T\n---\n\nBody.\n", path)
    assert found == Document(path).element.xml # laid out as if it named none

def an_svg_is_read_from_cairo_at_once(tmp_path, monkeypatch):
  # `renderPM` reorders the bytes of every pixel in Python, seconds a drawing
  monkeypatch.setattr(renderPM.PMCanvas, "toPIL", lambda canvas: 1 / 0)
  (tmp_path / "a.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20">'
    '<rect width="40" height="20" fill="#ff0000"/><rect width="40" height="5" fill="#0000ff"/>'
    '</svg>', encoding="utf-8")
  im = Image.open(svg.svg_to_png_buffer(str(tmp_path / "a.svg")))
  assert im.size == (2400, 1200)
  assert [im.getpixel((1200, y)) for y in (100, 900)] == [(0, 0, 255), (255, 0, 0)]
  assert svg._pixels(SimpleNamespace(toPIL=lambda: "as it does")) == "as it does" # no surface

#----------------------------------------------------------------------------------------- Formulas

def a_formula_over_several_lines_is_drawn_as_on_one():
  # Mathtext takes an expression holding a newline for plain text and draws its source
  pytest.importorskip("matplotlib")
  _, *one = render_math_png(r"\overset{a}{b}")
  _, *block = render_math_png("\n\\overset{a}\n{b}\n")
  assert one == block
  assert render_math_png("\n\\nosuchcommand{x}\n") is None

def a_wrong_formula_in_a_heading_leaves_its_code(tmp_path):
  path = str(tmp_path / "a.docx")
  with pytest.warns(RuntimeWarning, match="left as code: unsupported command .nosuchcommand"):
    md_to_docx("# Head $\\nosuchcommand{x}$ end\n", path)
  heading = Document(path).paragraphs[0]
  assert heading.text == "Head \\nosuchcommand{x} end"
  assert {run.font.size for run in heading.runs} == {None} # the size of its style

def code_written_in_a_heading_keeps_its_size(tmp_path):
  path = str(tmp_path / "a.docx")
  with DOCX(path) as doc: doc.heading("Head ").text("code", code=True)
  assert Document(path).paragraphs[0].runs[-1].font.size is None

#------------------------------------------------------------------------------------------- Losses

@pytest.mark.parametrize("shape", ("Text {}.", "# Head {}", "- Item {}\n- Next", "> Quote {}.",
  "| a | b |\n|---|---|\n| {} | b |", "Text[^1].\n\n[^1]: Note {}."))
def a_loss_is_told_once(tmp_path, shape):
  lost = shape.replace("{}", r"$\nosuchcommand{x}$ ![Alt](no.png)")
  with pytest.warns(RuntimeWarning) as told:
    md_to_docx(lost, str(tmp_path / "a.docx"), style=PaperStyle(columns=2, floats=True))
  assert sorted(str(w.message) for w in told) == [
    "formula `\\nosuchcommand{x}` left as code: unsupported command \\nosuchcommand",
    f"image `no.png` left out: no file {Path('no.png').absolute()}"]

def measuring_quiets_its_own_thread_alone():
  with pytest.warns(RuntimeWarning) as told, measuring():
    warn_user("measured here")
    with ThreadPoolExecutor(1) as pool: pool.submit(warn_user, "drawn there").result()
  assert [str(w.message) for w in told] == ["drawn there"]
