# docmarq/md/cache.py

"""Drawn diagrams and formulas, kept on disk for the next document."""
import os, tempfile, time
from contextlib import suppress
from pathlib import Path
from PIL import Image

def cache_file(kind:str, name:str) -> Path:
  """
  File of the drawing `name` of a `kind`, in the folder `MARQ_CACHE_DIR` names or `~/.cache/marq`.
  pdfmarq and docmarq read each other's there.
  """
  folder = os.environ.get("MARQ_CACHE_DIR") or Path.home() / ".cache" / "marq"
  return Path(folder) / kind / name

def keep(path:Path, data:bytes) -> None:
  """
  Write `data` as the cache file `path`, moved in whole.
  Another thread or process may have drawn the same meanwhile, and be reading it:
  Windows, where a file cannot be replaced under a reader, keeps the first one.
  """
  path.parent.mkdir(parents=True, exist_ok=True)
  with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as part: part.write(data)
  try:
    os.rename(part.name, path)
  except OSError:
    os.unlink(part.name)
    if not path.exists(): raise
    for _ in range(100): # there, but not to be opened until the one moving it in lets go
      with suppress(PermissionError): return path.open("rb").close()
      time.sleep(0.01)

def png_size(path:Path) -> tuple[int, int]|None:
  """
  Pixels of the PNG kept at `path`, `None` where there is none.
  A damaged one is deleted, its scale with it, to be drawn again rather than served for good.
  """
  try:
    with Image.open(path) as im:
      im.verify()
      return im.size
  except (FileNotFoundError, PermissionError): pass # none yet, or just being moved in
  except Exception:
    for file in (path, path.with_suffix(".scale")):
      with suppress(OSError): file.unlink()
  return None
