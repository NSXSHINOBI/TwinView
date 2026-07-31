"""
memory_cache.py
===============
LRU memory cache for file contents, so navigating between large .lua files
is instant after the first load.

Keeps a dict of {path: (text, encoding, byte_size)} and evicts the
least-recently-used entries when the total byte size exceeds the limit.

Thread-safe (a QMutex guards the dict) so the background FileLoader can
preload files without racing the UI thread.
"""

from __future__ import annotations

import os
import threading
from collections import OrderedDict


class MemoryCache:
    """LRU cache of decoded file contents, bounded by total bytes.

    get(path) -> (text, encoding) | None
    put(path, text, encoding)     — inserts/updates; evicts oldest if over limit
    preload(path)                 — async: reads + decodes off-thread (best-effort)
    invalidate(path)              — remove a stale entry (e.g. after external edit)
    clear()
    """

    def __init__(self, max_megabytes: int = 50) -> None:
        self._max_bytes = max_megabytes * 1024 * 1024
        self._items: OrderedDict[str, tuple[str, str, int]] = OrderedDict()
        self._lock = threading.Lock()
        self._preloader = None  # set by main.py (a QThread factory)

    @property
    def max_megabytes(self) -> int:
        return self._max_bytes // (1024 * 1024)

    def set_max_megabytes(self, mb: int) -> None:
        with self._lock:
            self._max_bytes = max(1, mb) * 1024 * 1024
            self._evict_locked()

    def get(self, path: str) -> tuple[str, str] | None:
        """Return (text, encoding) if cached, else None. Marks as MRU."""
        path = os.path.normpath(os.path.abspath(path))
        with self._lock:
            entry = self._items.get(path)
            if entry is None:
                return None
            self._items.move_to_end(path)  # mark as most-recently-used
            return entry[0], entry[1]

    def put(self, path: str, text: str, encoding: str) -> None:
        """Insert/update a cached entry. Evicts oldest if over limit."""
        path = os.path.normpath(os.path.abspath(path))
        size = len(text.encode("utf-8", errors="replace"))
        with self._lock:
            if path in self._items:
                self._items.move_to_end(path)
            self._items[path] = (text, encoding, size)
            self._evict_locked()

    def _evict_locked(self) -> None:
        """Evict oldest entries until total <= max_bytes. Caller holds lock."""
        total = sum(e[2] for e in self._items.values())
        while total > self._max_bytes and self._items:
            _path, entry = self._items.popitem(last=False)  # FIFO = oldest
            total -= entry[2]

    def invalidate(self, path: str) -> None:
        path = os.path.normpath(os.path.abspath(path))
        with self._lock:
            self._items.pop(path, None)

    def clear(self) -> None:
        with self._lock:
            self._items.clear()

    def stats(self) -> tuple[int, int, int]:
        """Return (count, total_mb, max_mb)."""
        with self._lock:
            total = sum(e[2] for e in self._items.values())
            return len(self._items), total // (1024 * 1024), self._max_bytes // (1024 * 1024)

    def preload(self, path: str) -> None:
        """Best-effort background preload. No-op if already cached or no
        preloader thread factory is set (set by main.py via set_preloader)."""
        if self.get(path) is not None:
            return
        if self._preloader is not None:
            self._preloader(path)

    def preload_folder(self, folder: str, file_filter: str = ".lua") -> int:
        """Preload ALL matching files in `folder` into the cache using a SINGLE
        background FolderPreloader thread (sequential — one file at a time, so
        500 files don't spawn 500 threads).

        Returns the number of files queued for preload.

        Files already cached are skipped. The cache's LRU eviction still
        applies — if the total exceeds max_bytes, the oldest get evicted as
        new ones load. So if your folder has 200 .lua files totalling 300 MB
        and your cache is 100 MB, you'll always have the ~100 MB most-recently
        touched files ready in memory.
        """
        if not os.path.isdir(folder):
            return 0
        from explorer_sort import explorer_sorted
        try:
            files = explorer_sorted(
                e.name for e in os.scandir(folder)
                if e.is_file()
                and (not file_filter or e.name.lower().endswith(file_filter))
            )
        except OSError:
            return 0
        # Build full paths, skipping files already cached
        to_load = []
        for name in files:
            full = os.path.join(folder, name)
            if self.get(full) is None:
                to_load.append(full)
        if not to_load:
            return 0
        # Cancel any previous folder preloader still running
        if getattr(self, "_folder_preloader", None) is not None:
            try:
                self._folder_preloader.cancel()
                self._folder_preloader.quit()
                self._folder_preloader.wait(500)
            except Exception:
                pass
        # Launch a single sequential FolderPreloader (kept alive via
        # self._folder_preloader to prevent QThread GC segfaults)
        from file_loader import FolderPreloader
        self._folder_preloader = FolderPreloader(to_load, self)
        self._folder_preloader.start()
        return len(to_load)

    def set_preloader(self, fn) -> None:
        """Set the background-preload function (main.py provides this)."""
        self._preloader = fn
