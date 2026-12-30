# docmarq/warn.py

"""Warnings of the library, pointing at the user's line however deep the library called."""
import sys, warnings
from contextlib import contextmanager
from contextvars import ContextVar

_LIBRARY = ("docmarq", "contextlib") # modules whose frames a warning looks past
_measuring = ContextVar("measuring", default=False)

def warn_user(message:str, category:type[Warning]=RuntimeWarning) -> None:
  """Warn `message`, unless a layout is only being measured, see `measuring`."""
  if not _measuring.get(): warnings.warn(message, category, stacklevel=caller_level())

@contextmanager
def measuring():
  """
  Quiet inside the `with` block: the page warns itself of what is measured there.
  In this thread alone: `warnings.catch_warnings` silences every thread,
  and for good when two of them leave it out of order.
  """
  token = _measuring.set(True)
  try:
    yield
  finally:
    _measuring.reset(token)

def caller_level() -> int:
  """
  `stacklevel` of the first frame outside `docmarq`, seen from the function that warns,
  so the warning points at the user's line however deep the library called.
  `contextlib` counts as the library: a `with` block it closes warns at the user's `with`.
  """
  frame, level = sys._getframe(2), 2
  while frame is not None and frame.f_globals.get("__name__", "").split(".")[0] in _LIBRARY:
    frame, level = frame.f_back, level + 1
  return level
