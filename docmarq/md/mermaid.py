# docmarq/md/mermaid.py

"""
Mermaid diagrams, drawn by the first backend at hand:

  1. `mmdc` of mermaid-cli, a local program: best quality, fully offline.
     It needs Node.js and `npm install -g @mermaid-js/mermaid-cli`.
     `DOCMARQ_MMDC_PUPPETEER_CONFIG` may name a JSON file with `executablePath`,
     for a Chrome outside the default puppeteer cache.
  2. `mermaid.ink`, a public HTTP service, only where `mmdc` is not installed.
     **It sends the diagram source to a third party**, and warns once per process.
     `MarkdownStyle(mermaid_remote=False)` or `compile_to_png(remote=False)` turns it off.

A diagram that cannot be drawn warns with the reason and gives `None`:
the caller falls back to a plain code block.

Output is always PNG since python-docx can't embed SVG.
Drawings are kept in `MARQ_CACHE_DIR`, `~/.cache/marq` by default, as `mermaid/{hash}.png`,
keyed on everything that affects the pixels, so a diagram is rendered once per distinct look:
pdfmarq builds the same key and both packages read each other's entries.
A cached PNG that fails to decode is re-rendered.
"""
import base64, hashlib, io, json, os, shutil, subprocess, tempfile, zlib
import urllib.error, urllib.parse, urllib.request
from pathlib import Path
from PIL import Image
from ..fonts import resolve_ttf
from ..warn import warn_user
from .cache import cache_file, keep, png_size

#-------------------------------------------------------------------------------------------- Cache

def _cache_key(
  code:str, theme:str, background:str, scale:float,
  ttf:Path|None, cli:str,
) -> str:
  """
  SHA-1 over every input that affects rendering.
  Different theme, bg, scale, font file or cli must produce a different cache file.

  pdfmarq builds this payload identically so both packages share entries;
  the field order is part of that contract.
  """
  payload = f"{code}\x00{theme}\x00{background}\x00{scale}\x00{ttf or ''}\x00{cli}"
  return hashlib.sha1(payload.encode("utf-8")).hexdigest()[:16]

#----------------------------------------------------------------------------------------- Font CSS

def _mmdc_css_with_font(ttf_path:Path, family:str) -> str:
  """CSS for `mmdc`: `@font-face` from local TTF + apply to all SVG text."""
  return (
    f"@font-face {{\n"
    f"  font-family: '{family}';\n"
    f"  src: url('file:///{ttf_path.as_posix()}');\n"
    f"}}\n"
    f"* {{ font-family: '{family}', sans-serif !important; }}\n"
  )

#----------------------------------------------------------------------------- Backend: mermaid-cli

def _draw_mmdc(
  code:str, *, cli:str, theme:str,
  background:str, scale:float, timeout:float,
  font_family:str|None, ttf:Path|None,
) -> tuple[bytes, float]:
  """
  The PNG local mermaid-cli draws and its scale, or `RuntimeError` with its complaint.
  `ttf`, the file of `font_family`, reaches it as `@font-face` in a temp CSS file.
  """
  with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
    source, png, css = (Path(folder, f"diagram.{kind}") for kind in ("mmd", "png", "css"))
    source.write_text(code, encoding="utf-8")
    cmd = [shutil.which(cli), "-i", str(source), "-o", str(png),
      "-t", theme, "-b", background, "-s", str(scale)]
    # Puppeteer config: a custom Chrome path, sandbox flags and the like.
    pp_config = os.environ.get("DOCMARQ_MMDC_PUPPETEER_CONFIG")
    if pp_config and Path(pp_config).is_file():
      cmd += ["-p", pp_config]
    if ttf is not None:
      css.write_text(_mmdc_css_with_font(ttf, font_family), encoding="utf-8")
      cmd += ["--cssFile", str(css)]
    try:
      result = subprocess.run(cmd, capture_output=True, timeout=timeout,
        encoding="utf-8", errors="replace")
    except subprocess.TimeoutExpired:
      raise RuntimeError(f"`{cli}` took over {timeout}s") from None
    if result.returncode == 0 and png.exists(): return png.read_bytes(), scale
    # `Error: Parse error on line 2:` opens what it says, the rest shows the place and its code
    said = result.stderr.strip().split("\n")[0] or f"`{cli}` gave no reason"
    raise RuntimeError(said.strip().removeprefix("Error: ").rstrip(":"))

#----------------------------------------------------------------------------- Backend: mermaid.ink

_INK_SCALE = 3 # the factor `mermaid.ink` is asked for, whatever `scale` the caller wants

_REMOTE_WARNED = False

def _warn_remote_once() -> None:
  """Warn once per process before any diagram source leaves the machine."""
  global _REMOTE_WARNED
  if _REMOTE_WARNED: return
  _REMOTE_WARNED = True
  warn_user("mermaid: `mmdc` is not installed, so the diagram source is sent "
    "to mermaid.ink, a public HTTP service; install mermaid-cli "
    "(npm i -g @mermaid-js/mermaid-cli) to draw here, or pass mermaid_remote=False to stay local")

def _draw_ink(code:str, *, theme:str, background:str) -> tuple[bytes, float]:
  """
  The PNG the mermaid.ink HTTP service draws and its scale, or `RuntimeError`.
  Internal `scale` is capped at 3 by the API regardless of `mmdc` setting.
  """
  _warn_remote_once()
  payload = json.dumps({"code": code, "mermaid": {"theme": theme}})
  deflated = zlib.compress(payload.encode("utf-8"), 9)
  encoded = base64.urlsafe_b64encode(deflated).decode("ascii").rstrip("=")
  bg = background.lstrip("#")
  if bg.lower() == "transparent": bg_param = "!FFFFFF00"
  elif all(c in "0123456789abcdefABCDEF" for c in bg):
    bg_param = f"!{bg}"
  else:
    bg_param = bg
  # A named color is the user's own text, quoted before it enters the URL
  bg_param = urllib.parse.quote(bg_param, safe="!")
  url = (f"https://mermaid.ink/img/pako:{encoded}"
    f"?type=png&width=800&scale={_INK_SCALE}&bgColor={bg_param}")
  req = urllib.request.Request(url, headers={"User-Agent": "docmarq"})
  try:
    with urllib.request.urlopen(req, timeout=15) as resp:
      data = resp.read()
  except urllib.error.HTTPError as e:
    e.close() # an error holds its answer open
    raise RuntimeError(f"mermaid.ink refused it, {e.code} {e.reason}") from None
  except OSError as e:
    raise RuntimeError(f"mermaid.ink did not answer, {e}") from None
  if not data.startswith(b"\x89PNG"): raise RuntimeError("mermaid.ink sent no picture")
  return data, _INK_SCALE

#---------------------------------------------------------------------------------------------- API

def compile_to_png(
  source:str, cli:str = "mmdc", theme:str = "default",
  background:str = "transparent", scale:float = 3,
  timeout:float = 60,
  font_family:str|None = None, font_dir:str|None = None,
  remote:bool = True,
) -> str|None:
  """
  Render mermaid `source` to a PNG file.
  Returns a path the caller can embed, the cached one when it was drawn before,
  or `None` with a warning when it cannot be drawn.

  When `font_family`+`font_dir` are set and a matching TTF is found,
  the diagram text uses that font via `mmdc`'s `--cssFile` (`@font-face` CSS).
  Ignored by mermaid.ink (no custom-font support).

  `remote=False` blocks the mermaid.ink fallback, keeping the diagram source on this machine;
  rendering then fails without `mmdc` and the caller emits a code block.

  The drawing is kept for the next document, so the caller never deletes the returned path.
  """
  code = source.strip()
  if not code: return None
  ttf = resolve_ttf(font_dir, font_family) if font_family and font_dir else None
  key = _cache_key(code, theme, background, scale, ttf, cli)
  try:
    path = cache_file("mermaid", f"{key}.png")
    if png_size(path) is None:
      if shutil.which(cli):
        png, drawn_at = _draw_mmdc(code, cli=cli, theme=theme, background=background,
          scale=scale, timeout=timeout, font_family=font_family, ttf=ttf)
      elif remote:
        png, drawn_at = _draw_ink(code, theme=theme, background=background)
      else:
        raise RuntimeError(f"`{cli}` is not installed")
      Image.open(io.BytesIO(png)).close() # one too large to open fails here, not in the document
      keep(path.with_suffix(".scale"), str(drawn_at).encode()) # pdfmarq sizes it by this
      keep(path, png)
  except (OSError, RuntimeError, Image.DecompressionBombError) as e:
    warn_user(f"mermaid diagram `{' '.join(code.split())[:60]}` left as code: {e}")
    return None
  return str(path)
