"""
explorer_sort.py
================
Windows File Explorer-style natural sort.

File Explorer uses ``StrCmpLogicalW`` (from shlwapi.dll) to sort filenames.
This treats embedded numbers numerically, so ``file2.lua`` comes before
``file10.lua`` (lexicographic sort would put ``file10`` first because
``'1' < '2'``).

On non-Windows, falls back to a regex-based natural sort that approximates
the same behaviour.
"""

from __future__ import annotations

import re
import sys
from functools import cmp_to_key

_cached_key = None


def _make_key():
    """Build and cache the sort-key function."""
    global _cached_key
    if _cached_key is not None:
        return _cached_key

    if sys.platform == "win32":
        try:
            import ctypes

            shlwapi = ctypes.windll.shlwapi
            shlwapi.StrCmpLogicalW.argtypes = [ctypes.c_wchar_p,
                                                ctypes.c_wchar_p]
            shlwapi.StrCmpLogicalW.restype = ctypes.c_int

            def _explorer_cmp(a: str, b: str) -> int:
                return shlwapi.StrCmpLogicalW(a, b)

            _cached_key = cmp_to_key(_explorer_cmp)
            return _cached_key
        except Exception:
            pass  # fall through to regex fallback

    # Fallback: natural sort via regex (split into digit / non-digit chunks)
    def _natural_key(s: str):
        return [int(t) if t.isdigit() else t.lower()
                for t in re.split(r'(\d+)', s)]

    _cached_key = _natural_key
    return _cached_key


def explorer_sorted(items):
    """Sort a list of strings the same way Windows File Explorer would."""
    return sorted(items, key=_make_key())
