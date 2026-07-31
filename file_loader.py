"""
file_loader.py
==============
Background file loader for TwinView.

Reads + decodes a file on a QThread (off the UI thread) so the UI stays
responsive while loading large files (25MB+). Emits the decoded text + the
detected encoding when done, or an error message on failure.

Usage:
    loader = FileLoader(path)
    loader.finished.connect(on_loaded)  # on_loaded(text, encoding) or on_error(msg)
    loader.start()

The QThread reads the file in binary mode, then tries UTF-8-sig → UTF-8 →
CP1252 (single-pass, no 4-scan overhead). For a 25MB file this takes ~25ms
— not the bottleneck, but doing it off the UI thread means the wait cursor
stays smooth and the window doesn't get marked "Not Responding".
"""

from __future__ import annotations

import os

from PyQt6.QtCore import QThread, pyqtSignal


def _read_and_decode(path: str) -> tuple[str, str]:
    """Read a file and decode it. Returns (text, encoding_name).

    Single-pass UTF-8 first (covers 99% of .lua files), falls back to
    CP1252 (always succeeds — 1-byte encoding) only if UTF-8 fails.
    """
    with open(path, "rb") as f:
        raw = f.read()
    try:
        return raw.decode("utf-8-sig"), "UTF-8"
    except UnicodeDecodeError:
        try:
            return raw.decode("utf-8"), "UTF-8"
        except UnicodeDecodeError:
            return raw.decode("cp1252"), "CP1252"


class FileLoader(QThread):
    """Background thread that reads + decodes a single file.

    Signals:
        finished(str, str)  — (text, encoding) on success
        error(str)          — error message on failure
    """

    finished = pyqtSignal(str, str)  # text, encoding
    error = pyqtSignal(str)

    def __init__(self, path: str) -> None:
        super().__init__()
        self._path = os.path.abspath(path)

    def run(self) -> None:
        try:
            text, enc = _read_and_decode(self._path)
            self.finished.emit(text, enc)
        except Exception as e:
            self.error.emit(str(e))


class FolderPreloader(QThread):
    """Sequentially preloads multiple files into a MemoryCache on ONE thread.

    Spawning one QThread per file for a folder of 500 .lua files would exhaust
    resources. Instead this thread iterates the list, reading + decoding each
    file one at a time and putting the result in the cache. The UI thread is
    never blocked, and only one background thread runs at a time.

    Signals:
        file_loaded(str)   — emitted after each file is cached (path)
        done(int)          — emitted when all files processed (count loaded)
    """

    file_loaded = pyqtSignal(str)
    done = pyqtSignal(int)

    def __init__(self, paths: list[str], cache) -> None:
        super().__init__()
        self._paths = [os.path.abspath(p) for p in paths]
        self._cache = cache
        self._cancel = False

    def cancel(self) -> None:
        self._cancel = True

    def run(self) -> None:
        count = 0
        for path in self._paths:
            if self._cancel:
                break
            # Skip if already cached (another path may have added it)
            if self._cache.get(path) is not None:
                continue
            try:
                text, enc = _read_and_decode(path)
                self._cache.put(path, text, enc)
                self.file_loaded.emit(path)
                count += 1
            except Exception:
                pass  # skip unreadable files
        self.done.emit(count)
