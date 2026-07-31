"""
main.py
=======
Entry point for TwinView.

Usage:
    python main.py <path-to-file>      :: open that file in HEAD + TAIL
    python main.py <path-to-folder>    :: show folder browser for that folder
    python main.py                     :: show folder browser (last folder)
    python main.py --debug <file>      :: keep console, verbose logging

Launches TWO always-on-top, Notepad-style windows:
    - HEAD -- scrolled to the top of the file
    - TAIL -- scrolled to the bottom of the file
Both windows share the same file; saving in one reloads the other.

CRITICAL FIX #1 -- sys.path bootstrap
-------------------------------------
When Windows launches TwinView via Open-with, it runs:
    pythonw.exe  C:\\...\\main.py  "%1"
The working directory is wrong (System32 or the file's folder), and some
Python distributions don't add the script's directory to sys.path. So
``from theme_manager import ...`` raised ModuleNotFoundError. We insert our
own directory at sys.path[0] BEFORE any local import.

CRITICAL FIX #2 -- stdout/stderr + excepthook (THE 1ms-crash fix)
-----------------------------------------------------------------
When launched via pythonw.exe, ``sys.stdout`` and ``sys.stderr`` are BOTH
``None``. If anything in the Qt event loop triggers a warning, a print(),
or an unhandled exception in a Qt slot, Python tries to write to ``None``
-> AttributeError. The default ``sys.excepthook`` then tries to print the
traceback to ``None`` again -> secondary crash -> the app dies instantly
with NO visible error. This is the "window flashes for 1ms then closes"
bug.

We fix it by:
  1. Redirecting stdout/stderr to ``twinview.log`` in the app folder when
     they are None (pythonw) -- so nothing ever writes to None.
  2. Installing a custom ``sys.excepthook`` that (a) writes the traceback
     to the log file AND (b) shows a native Win32 MessageBox. PyQt6 calls
     ``sys.excepthook`` for unhandled exceptions in slots, so this covers
     both the main thread and Qt callbacks.
"""

from __future__ import annotations

import os
import sys
import traceback
from datetime import datetime

# ---------------------------------------------------------------------------
# CRITICAL FIX #1: ensure our own directory is on sys.path BEFORE any local
# import. When launched via Open-with, the CWD is wrong and some Python
# distributions don't add the script dir to sys.path.
# ---------------------------------------------------------------------------
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

_LOG_PATH = os.path.join(_SCRIPT_DIR, "twinview.log")

_DEBUG = "--debug" in sys.argv
if _DEBUG:
    sys.argv.remove("--debug")


def _is_pythonw() -> bool:
    """True if running under pythonw.exe (no console)."""
    exe = os.path.basename(sys.executable).lower()
    return exe == "pythonw.exe"


def _setup_logging() -> None:
    """Redirect stdout/stderr to a log file when they are None (pythonw).

    This is THE fix for the 1ms-crash: under pythonw.exe, sys.stdout and
    sys.stderr are None, and ANY write to them (warnings, prints, exception
    tracebacks from the default excepthook) raises AttributeError, killing
    the app instantly with no visible error.
    """
    if _is_pythonw() or sys.stdout is None or sys.stderr is None:
        try:
            log = open(_LOG_PATH, "a", encoding="utf-8", buffering=1)
            log.write(f"\n{'=' * 60}\n"
                      f"TwinView started {datetime.now().isoformat()}\n"
                      f"python={sys.executable}\n"
                      f"argv={sys.argv}\n"
                      f"cwd={os.getcwd()}\n"
                      f"{'=' * 60}\n")
            if sys.stdout is None:
                sys.stdout = log
            if sys.stderr is None:
                sys.stderr = log
        except Exception:
            # If we can't even open the log, fall back to /dev/null style
            # so writes don't crash. We still want to continue.
            class _Null:
                def write(self, *_): pass
                def flush(self): pass
            if sys.stdout is None:
                sys.stdout = _Null()  # type: ignore
            if sys.stderr is None:
                sys.stderr = _Null()  # type: ignore
    elif _DEBUG:
        # Even with a console, mirror to the log for debugging.
        try:
            log = open(_LOG_PATH, "a", encoding="utf-8", buffering=1)
            real_stdout, real_stderr = sys.stdout, sys.stderr

            class _Tee:
                def __init__(self, *streams): self.streams = streams
                def write(self, s):
                    for st in self.streams:
                        try: st.write(s)
                        except Exception: pass
                def flush(self):
                    for st in self.streams:
                        try: st.flush()
                        except Exception: pass

            sys.stdout = _Tee(real_stdout, log)  # type: ignore
            sys.stderr = _Tee(real_stderr, log)  # type: ignore
        except Exception:
            pass


def _show_error(title: str, message: str) -> None:
    """Show a modal error dialog using the Win32 API (no Qt needed)."""
    full = f"{title}\n\n{message}"
    # Also write to the log
    try:
        with open(_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(full + "\n")
    except Exception:
        pass
    try:
        import ctypes
        # MB_ICONERROR (0x10) | MB_OK (0x0) | MB_TOPMOST (0x40000)
        ctypes.windll.user32.MessageBoxW(0, full, "TwinView", 0x10 | 0x40000)
    except Exception:
        print(full, file=sys.stderr)


def _install_excepthook() -> None:
    """Install a sys.excepthook that logs + shows a MessageBox.

    PyQt6 calls sys.excepthook for unhandled exceptions in Qt slots, so
    this covers both the main thread and event-loop callbacks.
    """
    def hook(exc_type, exc_value, exc_tb):
        tb = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        _show_error("TwinView crashed", tb)
        # Don't call sys.exit here -- let the app die naturally if it must,
        # but the MessageBox gives the user a chance to read the error.
        sys.exit(1)

    sys.excepthook = hook


def _log(msg: str) -> None:
    """Append a timestamped line to the log file."""
    try:
        with open(_LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now().isoformat(timespec='seconds')}] {msg}\n")
    except Exception:
        pass


def _check_pyqt6() -> None:
    """Friendly, visible error if PyQt6 is not installed."""
    try:
        import PyQt6  # noqa: F401
        _log("PyQt6 import OK")
    except ImportError as e:
        _log(f"PyQt6 import FAILED: {e}")
        _show_error(
            "PyQt6 is not installed",
            "TwinView needs the PyQt6 package, but it could not be imported.\n\n"
            "Fix: open a terminal in the TwinView folder and run:\n"
            "    pip install -r requirements.txt\n\n"
            "Then open your file again.",
        )
        raise


def _sibling_navigate_factory(folder: str, current: list,
                              file_filter: str = ""):
    """Return a callback(direction, filter="") that picks the next/previous
    file in the same folder as ``current[0]``.

    PERFORMANCE: caches the sorted file list keyed by (folder, filter),
    invalidated when the folder's modification time changes. Uses
    os.scandir (file type in one syscall — no per-file stat) and a dict
    for O(1) filename→index lookup. First Prev/Next in a folder costs
    ~1 scandir + 1 stat; subsequent presses are O(1) dict lookups.
    """
    from explorer_sort import explorer_sorted

    # cache: (folder, filter) -> (folder_mtime, [files], {name: index})
    _cache: dict[tuple[str, str], tuple[float, list[str], dict[str, int]]] = {}

    def _get_files(folder_path: str, flt: str):
        """Return (sorted_files, index_dict). Cached + mtime-invalidated."""
        key = (folder_path, flt)
        try:
            folder_mtime = os.stat(folder_path).st_mtime
        except OSError:
            return [], {}
        cached = _cache.get(key)
        if cached is not None and cached[0] == folder_mtime:
            return cached[1], cached[2]
        # Cache miss — rebuild. os.scandir gets file type in the SAME syscall
        # as listing, so e.is_file() is free (no extra stat per file).
        try:
            names = [
                e.name for e in os.scandir(folder_path)
                if e.is_file()
                and (not flt or e.name.lower().endswith(flt))
            ]
        except OSError:
            names = []
        files = explorer_sorted(names)
        index = {f: i for i, f in enumerate(files)}
        _cache[key] = (folder_mtime, files, index)
        return files, index

    def _invalidate_cache(folder_path: str = "", flt: str = "") -> None:
        if folder_path:
            _cache.pop((folder_path, flt), None)
        else:
            _cache.clear()

    def _nav(direction: int, live_filter: str = ""):
        flt = live_filter if live_filter is not None else file_filter
        if not current[0]:
            return None
        folder_path = os.path.dirname(current[0])
        files, index = _get_files(folder_path, flt)
        if not files:
            return None
        basename = os.path.basename(current[0])
        idx = index.get(basename)
        if idx is None:
            # File may have been added/removed since cache was built
            _invalidate_cache(folder_path, flt)
            files, index = _get_files(folder_path, flt)
            idx = index.get(basename)
            if idx is None:
                return None
        new_idx = idx + direction
        if 0 <= new_idx < len(files):
            new_path = os.path.join(folder_path, files[new_idx])
            current[0] = new_path
            return new_path
        return None

    # Expose cache invalidation so load_file can call it when the file changes
    _nav.invalidate = _invalidate_cache  # type: ignore
    return _nav


def _pick_file_via_folder_browser(parent, initial_path: str | None = None):
    """Show the FolderBrowserDialog and return (file_path, folder, filter)."""
    from folder_browser import FolderBrowserDialog
    dlg = FolderBrowserDialog(parent=parent, initial_path=initial_path)
    if dlg.exec() == dlg.DialogCode.Accepted and dlg.selected_file:
        return dlg.selected_file, dlg.selected_folder, dlg.file_filter()
    return None, None, ""


# ---------------------------------------------------------------------------
# SINGLE INSTANCE — prevents duplicate window pairs.
# Two mechanisms:
#   1. QSharedMemory lock — guarantees only ONE instance ever proceeds to build
#      windows. Any second launch exits immediately (before ANY Qt UI is built).
#   2. QLocalServer handoff — the second launch sends its file path to the
#      running instance via a local socket so the existing windows navigate
#      to it (no new windows).
# The QSharedMemory is the bulletproof guard; the QLocalServer is the "nice
# to have" that makes the second launch switch the existing windows.
# ---------------------------------------------------------------------------
def _try_send_to_running(name: str, path: str | None) -> bool:
    """If a TwinView instance is already running, send it `path` and return
    True. Otherwise return False (caller should start the server + UI).

    Retries the connection a few times with a longer timeout — covers the
    race where the first instance has created the QSharedMemory lock but
    hasn't started listening on the QLocalServer yet.
    """
    from PyQt6.QtNetwork import QLocalSocket
    sock = QLocalSocket()
    # Retry: the first instance may have just acquired the lock and not yet
    # called server.listen(). Give it up to ~1.5s to come up.
    for attempt in range(5):
        sock.connectToServer(name)
        if sock.waitForConnected(300):
            _log(f"Connected to running instance (attempt {attempt+1}); "
                 f"sending path={path!r}")
            sock.write((path or "").encode("utf-8"))
            sock.waitForBytesWritten(1000)
            sock.disconnectFromServer()
            return True
        # Brief pause before retrying
        import time as _t
        _t.sleep(0.3)
    _log("No running instance found after retries; this is the first instance")
    return False


def _acquire_instance_lock(name: str):
    """Acquire a QSharedMemory lock. Returns the QSharedMemory on success,
    or None if another instance already holds it.

    This is the BULLETPROOF single-instance guard: it doesn't depend on a
    socket server being up yet. The first instance to call this wins; all
    subsequent launches get None and exit immediately.
    """
    from PyQt6.QtCore import QSharedMemory
    # 1 byte is enough — we only care about the lock, not the data.
    shm = QSharedMemory(name)
    # attach() returns True if another process already created it
    if shm.attach():
        shm.detach()
        return None  # another instance owns it
    # Create it (1 byte)
    shm.create(1)
    return shm


def _start_instance_server(name: str, on_received):
    """Start a QLocalServer that listens for file-path handoffs from later
    TwinView launches. Returns the server (must be kept alive)."""
    from PyQt6.QtNetwork import QLocalServer
    QLocalServer.removeServer(name)  # clear stale socket from a crashed run
    server = QLocalServer()
    server.listen(name)

    def _handle():
        sock = server.nextPendingConnection()
        if sock is None:
            return
        sock.waitForReadyRead(1000)
        path = bytes(sock.readAll()).decode("utf-8", errors="replace").strip()
        sock.disconnectFromServer()
        _log(f"Received path from second instance: {path!r}")
        if path:
            on_received(path)

    server.newConnection.connect(_handle)
    return server


def main() -> int:
    # ---- CRITICAL: do these BEFORE anything else ----
    _setup_logging()
    _install_excepthook()
    _log(f"main() start; argv={sys.argv}")

    try:
        _check_pyqt6()

        # ---- GPU ACCELERATION ----
        # Set Qt rendering backend env vars BEFORE QApplication is created.
        # These enable hardware-accelerated widget rendering via Direct3D 11
        # (the native Windows RHI backend), offloading text/layout/scroll
        # from the CPU to the GPU. Especially beneficial on laptops with a
        # dedicated GPU like the AMD RX 6800S.
        #
        # QT_WIDGETS_RHI=1           — render QWidgets through the RHI (Qt 6.5+)
        # QSG_RHI_BACKEND=d3d11      — use Direct3D 11 (default on Win; stable)
        # QT_ENABLE_HIGHDPI_SCALING=1 — crisp rendering on high-DPI displays
        #
        # Graceful fallback: if the user sets TV_NO_GPU=1 we skip this (in
        # case a broken driver causes a black screen). The app still works,
        # just on the CPU raster paint engine.
        if os.environ.get("TV_NO_GPU") != "1":
            os.environ.setdefault("QT_WIDGETS_RHI", "1")
            os.environ.setdefault("QSG_RHI_BACKEND", "d3d11")
            os.environ.setdefault("QT_ENABLE_HIGHDPI_SCALING", "1")
            _log("GPU acceleration enabled (QT_WIDGETS_RHI=1, QSG_RHI_BACKEND=d3d11)")
        else:
            _log("GPU acceleration disabled by TV_NO_GPU=1")

        from PyQt6.QtCore import Qt, QSettings
        from PyQt6.QtWidgets import QApplication
        from PyQt6.QtNetwork import QLocalServer, QLocalSocket

        from theme_manager import ThemeManager
        from notepad_editor import NotepadEditor

        _log("Creating QApplication")
        app = QApplication(sys.argv)
        app.setApplicationName("TwinView")
        app.setOrganizationName("TwinView")
        app.setQuitOnLastWindowClosed(True)

        # Log the actual rendering backend Qt chose (for diagnostics)
        try:
            from PyQt6.QtGui import QPlatformIntegration
            rhi = app.styleName()
            _log(f"QApplication style: {rhi}")
        except Exception:
            pass

        _log("Creating ThemeManager")
        theme = ThemeManager(app)

        arg = sys.argv[1] if len(sys.argv) > 1 else None

        # ---- SINGLE INSTANCE (bulletproof) ----
        # Step 1: acquire the QSharedMemory lock. If another instance already
        # holds it, _acquire_instance_lock returns None — meaning WE are a
        # secondary launch. We then hand our file path to the primary via
        # QLocalSocket and exit. This eliminates the race where two launches
        # both think they're first.
        _INSTANCE_NAME = "TwinView"
        _lock = _acquire_instance_lock(_INSTANCE_NAME)
        if _lock is None:
            # We're a secondary launch — hand our path to the primary + exit.
            _log("Another instance owns the lock; handing off path + exiting.")
            _try_send_to_running(_INSTANCE_NAME, arg)
            return 0
        _log("Acquired instance lock; this is the primary instance.")

        # Step 2: start the QLocalServer NOW (before building windows) so any
        # secondary launch's handoff connects immediately. The server is kept
        # alive for the lifetime of the app via the `_server` variable below.
        # We use a placeholder callback that queues the path until go_to_file
        # is ready (after windows are built).
        _pending_paths: list[str] = []
        def _on_received_early(path: str) -> None:
            _pending_paths.append(path)
        _server = _start_instance_server(_INSTANCE_NAME, _on_received_early)
        _log("Single-instance server listening (early).")

        file_path: str | None = None
        file_filter = ""

        if arg:
            _log(f"Arg provided: {arg!r}; isdir={os.path.isdir(arg)} isfile={os.path.isfile(arg)}")
            if os.path.isdir(arg):
                file_path, _folder, file_filter = _pick_file_via_folder_browser(
                    None, initial_path=arg,
                )
                if not file_path:
                    _log("User cancelled folder browser")
                    return 0
            elif os.path.isfile(arg):
                file_path = arg
                file_filter = ".lua" if arg.lower().endswith(".lua") else ""
            else:
                _log(f"Arg is neither file nor folder: {arg!r}")
                file_path, _folder, file_filter = _pick_file_via_folder_browser(None)
                if not file_path:
                    return 0
        else:
            _log("No arg; showing folder browser")
            file_path, _folder, file_filter = _pick_file_via_folder_browser(None)
            if not file_path:
                _log("User cancelled folder browser (no arg)")
                return 0

        _log(f"Opening file: {file_path} (filter={file_filter!r})")

        current = [file_path]
        nav_cb = _sibling_navigate_factory(
            os.path.dirname(file_path), current, file_filter,
        )

        # go_to_file: called by single-instance handoff AND follow-selection.
        # Updates current[0] so Prev/Next continues from the new file (point 1),
        # then loads both windows (shared doc → TAIL gets metadata only).
        def go_to_file(path: str) -> None:
            if not path or not os.path.isfile(path):
                return
            # Early return if already on this file — avoids redundant reload
            # when follow-tick observes the file WE just navigated to via
            # Prev/Next (select-in-Explorer succeeded, follow sees the new
            # file, calls go_to_file, but we're already on it).
            cur = current[0]
            if cur and os.path.normpath(cur).lower() == os.path.normpath(path).lower():
                return
            _log(f"go_to_file: {path}")
            current[0] = path
            new_filter = ".lua" if path.lower().endswith(".lua") else ""
            if new_filter != file_filter:
                _apply_filter(new_filter)
            head.load_file(path)
            head._sync_sibling(path)

        def _apply_filter(flt: str) -> None:
            nonlocal file_filter
            file_filter = flt
            for w in (head, tail):
                w.file_filter = flt
                w.act_filter_lua.setChecked(flt == ".lua")
                w._invalidate_nav_cache()

        _log("Building HEAD window")
        # ---- Shared LRU memory cache for file contents ----
        # Reads the size from QSettings (default 50 MB). When you navigate
        # between large .lua files, previously-opened ones are served from
        # memory instantly — no file I/O or decode. Oldest entries are
        # evicted when the cache exceeds the limit.
        from memory_cache import MemoryCache
        cache_mb = int(QSettings("TwinView", "TwinView").value(
            "memoryCacheMB", 50, type=int))
        mem_cache = MemoryCache(max_megabytes=cache_mb)

        # Background preloader: reads + decodes a file off-thread so the
        # NEXT Prev/Next press is instant. Set on the cache so load_file
        # can trigger preloads without a direct dependency on main.py.
        #
        # CRITICAL: keep a reference to every active FileLoader in
        # _active_loaders. If a running QThread is garbage-collected (which
        # happens ~500ms after _preload returns, when Python's GC kicks in),
        # PyQt6 segfaults and BOTH windows close with no traceback. The
        # set holds the loader alive until its `finished` signal fires,
        # then discards it.
        _active_loaders = set()

        def _preload(path: str) -> None:
            if mem_cache.get(path) is not None:
                return
            try:
                from file_loader import FileLoader
                loader = FileLoader(path)
                _active_loaders.add(loader)  # prevent GC while running

                def _on_done(text, enc):
                    mem_cache.put(path, text, enc)
                    _active_loaders.discard(loader)

                loader.finished.connect(_on_done)
                loader.start()
            except Exception:
                pass
        mem_cache.set_preloader(_preload)

        head = NotepadEditor(file_path=file_path, role="head",
                             on_navigate=nav_cb, file_filter=file_filter,
                             on_go_to_file=go_to_file,
                             memory_cache=mem_cache)
        _log("Building TAIL window (shared document — no duplicate file I/O)")
        tail = NotepadEditor(file_path=None, role="tail",
                             on_navigate=nav_cb, file_filter=file_filter,
                             memory_cache=mem_cache)
        tail.editor.setDocument(head.editor.document())
        tail._document_shared = True
        head._document_shared = True
        if file_path:
            tail._on_shared_load(file_path, head._last_mtime, head.encoding)

        head.sibling = tail
        tail.sibling = head

        # ---- Rewire the early QLocalServer to the real go_to_file callback ----
        # The server was started early (before windows existed) so secondary
        # launches could connect immediately. Now that go_to_file exists,
        # disconnect the placeholder and connect the real one. Any paths that
        # arrived during window construction are flushed to go_to_file now.
        try:
            _server.newConnection.disconnect()
        except Exception:
            pass

        def _handle_real():
            sock = _server.nextPendingConnection()
            if sock is None:
                return
            sock.waitForReadyRead(1000)
            path = bytes(sock.readAll()).decode("utf-8", errors="replace").strip()
            sock.disconnectFromServer()
            _log(f"Received path from second instance: {path!r}")
            if path:
                go_to_file(path)
        _server.newConnection.connect(_handle_real)
        _log("Single-instance server rewired to go_to_file.")

        # Flush any paths that arrived during window construction
        for p in _pending_paths:
            go_to_file(p)
        _pending_paths.clear()

        for w in (head, tail):
            w.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)

        screen = app.primaryScreen().availableGeometry()
        margin = 24
        width = min(640, screen.width() - 2 * margin)
        gap = 12
        height = (screen.height() - 2 * margin - gap - 80) // 2

        head.setGeometry(margin, margin + 8, width, height)
        tail.setGeometry(margin, margin + 8 + height + gap, width, height)

        # Read saved window mode and apply (shows/hides windows accordingly)
        mode = QSettings("TwinView", "TwinView").value(
            "windowMode", "both", type=str)
        _log(f"Window mode: {mode}")
        head._apply_mode(mode)
        tail._apply_mode(mode)

        # Restore follow-selection setting from last launch
        follow = QSettings("TwinView", "TwinView").value(
            "followExplorer", False, type=bool)
        if follow:
            head._set_follow_explorer(True)

        # ---- Preload ALL .lua files in the folder into the memory cache ----
        # Deferred 500ms so the windows appear first, then background loading
        # kicks in. One FolderPreloader thread reads files sequentially so
        # 500 files don't spawn 500 threads. LRU eviction keeps only the
        # most-recently-touched files within your MB limit.
        from PyQt6.QtCore import QTimer
        def _kickoff_preload():
            folder = os.path.dirname(file_path)
            queued = mem_cache.preload_folder(folder, file_filter)
            _log(f"Preloading {queued} file(s) from {folder} into memory cache "
                 f"({cache_mb} MB limit)")
        QTimer.singleShot(500, _kickoff_preload)

        _log("Entering event loop")

        ret = app.exec()
        _log(f"Event loop exited with code {ret}")
        return ret
    except SystemExit:
        raise
    except Exception:
        tb = traceback.format_exc()
        _log(f"EXCEPTION in main:\n{tb}")
        _show_error("TwinView failed to start", tb)
        return 1


if __name__ == "__main__":
    sys.exit(main())
