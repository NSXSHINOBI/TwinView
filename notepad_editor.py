"""
notepad_editor.py
=================
A Windows 11 Notepad-style editor window built on PyQt6.

Implements the same menu structure & features as the Windows 11 IoT LTSC
Notepad:
    File   - New, Open, Save, Save As, Exit
    Edit   - Undo, Redo, Cut, Copy, Paste, Delete, Find, Find Next,
             Find Previous, Replace, Go To, Select All, Time/Date
    Format - Word Wrap, Font
    View   - Zoom In, Zoom Out, Restore Default Zoom, Status Bar
    Help   - View Help, About

Plus a small toolbar with "Previous file / Next file" navigation so the user
can fly through a folder of files quickly (matches the "go through files
really quickly" requirement).
"""

from __future__ import annotations

import os
import sys
import time
import datetime
from pathlib import Path

from PyQt6.QtCore import Qt, QTimer, QSettings
from PyQt6.QtGui import (
    QAction,
    QActionGroup,
    QFont,
    QKeySequence,
    QTextCursor,
    QTextCharFormat,
)
from PyQt6.QtWidgets import (
    QCheckBox,
    QFileDialog,
    QFontDialog,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSlider,
    QStatusBar,
    QToolBar,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from explorer_sort import explorer_sorted

# Files larger than this are loaded via the background FileLoader thread
# (so the UI stays responsive) and with word wrap temporarily toggled off
# during setPlainText (Qt only re-wraps visible lines on the toggle — far
# cheaper than wrapping during the bulk insert).
LARGE_FILE_THRESHOLD = 1_000_000  # 1 MB
MAX_FILE_BYTES = 100 * 1024 * 1024  # 100 MB hard cap


def _log_load_time(path: str, size: int, t_read: float, t_decode: float,
                   t_settext: float, t_ui: float) -> None:
    """Log load timing for diagnostics (visible in twinview.log)."""
    name = os.path.basename(path)
    mb = size / 1024 / 1024
    print(f"[TwinView] Loaded {name} ({mb:.1f} MB): "
          f"read={t_read*1000:.0f}ms decode={t_decode*1000:.0f}ms "
          f"settext={t_settext*1000:.0f}ms ui={t_ui*1000:.0f}ms "
          f"total={1000*(t_read+t_decode+t_settext+t_ui):.0f}ms",
          file=sys.stderr)


def _get_explorer_selected_lua(folder: str) -> str | None:
    """Return the path of the selected .lua file in an Explorer window
    showing ``folder``, or None if none / not on Windows / no pywin32.

    Used by the Follow-Explorer-Selection feature. Wrapped in try/except so
    a COM hiccup never crashes the app.
    """
    if sys.platform != "win32":
        return None
    try:
        from win32com.client import Dispatch
        import pythoncom
        pythoncom.CoInitialize()
    except ImportError:
        return None
    except Exception:
        return None
    target = os.path.normpath(folder).lower()
    try:
        shell = Dispatch("Shell.Application")
        for window in shell.Windows():
            try:
                doc = window.Document
                try:
                    win_folder = os.path.normpath(str(doc.Folder.Self.Path))
                except Exception:
                    try:
                        win_folder = os.path.normpath(str(doc.Self.Path))
                    except Exception:
                        continue
                if win_folder.lower() != target:
                    continue
                items = doc.SelectedItems()
                count = items.Count
                for i in range(count):
                    item = items.Item(i)
                    p = str(item.Path)
                    if p.lower().endswith(".lua"):
                        return p
            except Exception:
                continue
    except Exception:
        pass
    return None


class FindReplaceDialog(QMainWindow):
    """A small docked-style find/replace bar. Built as a separate window so
    it stays on top next to the editor (Notepad-like behaviour)."""

    def __init__(self, editor: "NotepadEditor") -> None:
        super().__init__(editor)
        self.editor = editor
        self.setWindowTitle("Find / Replace")
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.WindowStaysOnTopHint)
        self.resize(440, 160)

        layout = QVBoxLayout(self)
        self._widget = QWidget()
        self.setCentralWidget(self._widget)
        self._widget.setLayout(layout)

        row1 = QHBoxLayout()
        self.find_edit = QLineEdit()
        self.find_edit.setPlaceholderText("Find what")
        row1.addWidget(self.find_edit)
        self.btn_find_next = QPushButton("Find Next")
        self.btn_find_next.clicked.connect(self._find_next)
        row1.addWidget(self.btn_find_next)
        self.btn_find_prev = QPushButton("Find Previous")
        self.btn_find_prev.clicked.connect(self._find_prev)
        row1.addWidget(self.btn_find_prev)
        layout.addLayout(row1)

        row2 = QHBoxLayout()
        self.replace_edit = QLineEdit()
        self.replace_edit.setPlaceholderText("Replace with")
        row2.addWidget(self.replace_edit)
        self.btn_replace = QPushButton("Replace")
        self.btn_replace.clicked.connect(self._replace_one)
        row2.addWidget(self.btn_replace)
        self.btn_replace_all = QPushButton("Replace All")
        self.btn_replace_all.clicked.connect(self._replace_all)
        row2.addWidget(self.btn_replace_all)
        layout.addLayout(row2)

        row3 = QHBoxLayout()
        self.case_check = QCheckBox("Match case")
        self.word_check = QCheckBox("Match whole word")
        row3.addWidget(self.case_check)
        row3.addWidget(self.word_check)
        layout.addLayout(row3)

    def _flags(self):
        from PyQt6.QtGui import QTextDocument
        flags = QTextDocument.FindFlag(0)
        if self.case_check.isChecked():
            flags |= QTextDocument.FindFlag.FindCaseSensitively
        if self.word_check.isChecked():
            flags |= QTextDocument.FindFlag.FindWholeWords
        return flags

    def _find_next(self) -> None:
        text = self.find_edit.text()
        if not text:
            return
        doc = self.editor.editor.document()
        cursor = self.editor.editor.textCursor()
        result = doc.find(text, cursor, self._flags())
        if result.isNull():
            # wrap around
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            result = doc.find(text, cursor, self._flags())
        if not result.isNull():
            self.editor.editor.setTextCursor(result)

    def _find_prev(self) -> None:
        text = self.find_edit.text()
        if not text:
            return
        doc = self.editor.editor.document()
        cursor = self.editor.editor.textCursor()
        flags = self._flags() | (1 << 4)  # FindBackward
        from PyQt6.QtGui import QTextDocument
        flags = self._flags() | QTextDocument.FindFlag.FindBackward
        result = doc.find(text, cursor, flags)
        if result.isNull():
            cursor.movePosition(QTextCursor.MoveOperation.End)
            result = doc.find(text, cursor, flags)
        if not result.isNull():
            self.editor.editor.setTextCursor(result)

    def _replace_one(self) -> None:
        text = self.find_edit.text()
        repl = self.replace_edit.text()
        cursor = self.editor.editor.textCursor()
        if cursor.hasSelection() and cursor.selectedText() == text:
            cursor.insertText(repl)
        self._find_next()

    def _replace_all(self) -> None:
        text = self.find_edit.text()
        repl = self.replace_edit.text()
        if not text:
            return
        editor = self.editor.editor
        cursor = editor.textCursor()
        cursor.beginEditBlock()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        doc = editor.document()
        count = 0
        while True:
            res = doc.find(text, cursor, self._flags())
            if res.isNull():
                break
            cursor = res
            cursor.insertText(repl)
            count += 1
        cursor.endEditBlock()
        QMessageBox.information(self, "Replace", f"Replaced {count} occurrence(s).")


class NotepadEditor(QMainWindow):
    """Base Notepad-style editor window. Subclassed by Top/Bottom windows."""

    def __init__(self, file_path: str | None = None, role: str = "head",
                 sibling: "NotepadEditor | None" = None,
                 on_navigate=None,
                 file_filter: str = "",
                 on_go_to_file=None,
                 memory_cache=None) -> None:
        super().__init__()
        self.role = role  # "head" or "tail"
        self.sibling: NotepadEditor | None = sibling
        self.on_navigate = on_navigate  # callback(direction: int)
        self.on_go_to_file = on_go_to_file  # callback(path: str) for follow + handoff
        self.file_filter = file_filter  # e.g. ".lua" or "" for all files
        self.current_file: str | None = None
        self.encoding = "UTF-8"
        self.word_wrap = True
        self._base_font_size = 11
        self._zoom_level = 0  # 0 = 100%; each zoomIn(1) ≈ +10%, zoomOut(1) ≈ -10%
        self._document_shared = False  # True when sibling shares our QTextDocument
        self._nav_cache: tuple[str, str, list[str], float] | None = None  # (folder, filter, files, mtime)
        self._following_explorer = False  # True when follow-selection timer is active
        self._nav_grace_until = 0.0  # time.monotonic() deadline; follow-tick skips before this
        self._loading = False  # True during load_file — skips file-watcher + follow
        # The last selection we observed in Explorer. Follow only navigates
        # when this CHANGES — so after Prev/Next (where Explorer may still
        # show the old file briefly), follow sees no change and doesn't revert.
        self._last_explorer_selection: str | None = None
        self._memory_cache = memory_cache  # shared LRU file-content cache (or None)
        self._resizing = False  # True during active window resize/move (suppress layout)

        self.editor = QPlainTextEdit(self)
        self.editor.setLineWrapMode(
            QPlainTextEdit.LineWrapMode.WidgetWidth if self.word_wrap
            else QPlainTextEdit.LineWrapMode.NoWrap
        )
        self.setCentralWidget(self.editor)

        self._build_toolbar()
        self._build_menus()
        self._build_statusbar()

        self.editor.textChanged.connect(self._on_text_changed)
        self.editor.cursorPositionChanged.connect(self._update_status)
        self.editor.modificationChanged.connect(self._update_title)

        # External-change watcher — only HEAD polls when documents are shared
        self._file_watcher = QTimer(self)
        self._file_watcher.timeout.connect(self._check_external_change)
        if self.role == "head":
            self._file_watcher.start(1500)
        self._last_mtime: float | None = None

        # Debounced Explorer-highlight: 300 ms after load, so rapid Prev/Next
        # doesn't spam COM calls. Single-shot timer.
        self._explorer_select_timer = QTimer(self)
        self._explorer_select_timer.setSingleShot(True)
        self._explorer_select_timer.timeout.connect(self._do_explorer_select)
        self._pending_explorer_path: str | None = None

        # Follow-Explorer-selection timer (HEAD only): polls the focused
        # Explorer window every 400 ms. If the selected .lua file in the
        # current folder changes, navigate to it — giving single-click
        # behaviour without spawning new windows.
        self._follow_timer = QTimer(self)
        self._follow_timer.setInterval(400)
        self._follow_timer.timeout.connect(self._follow_explorer_tick)

        # Resize/move debounce: during active window drag, Qt recomputes
        # word-wrap layout for visible lines on every resize event — for a
        # 20MB file this is expensive and makes the window laggy. We
        # temporarily suppress updates + switch to NoWrap during the drag,
        # then re-enable + re-wrap 120 ms after the user stops. This gives
        # buttery 120Hz window movement even with huge files.
        self._resize_timer = QTimer(self)
        self._resize_timer.setSingleShot(True)
        self._resize_timer.setInterval(120)
        self._resize_timer.timeout.connect(self._on_resize_settled)

        if file_path:
            self.load_file(file_path)
        else:
            self._update_title()

        self.resize(560, 520)

    # ------------------------------------------------------------------ build
    def _build_toolbar(self) -> None:
        tb = QToolBar("Navigation")
        tb.setMovable(False)
        tb.setIconSize(tb.iconSize())
        self.addToolBar(tb)
        self.toolbar = tb

        self.act_prev = QAction("◀ Prev file", self)
        self.act_prev.setShortcut("Ctrl+Shift+Left")
        self.act_prev.triggered.connect(lambda: self._navigate(-1))
        tb.addAction(self.act_prev)

        self.act_next = QAction("Next file ▶", self)
        self.act_next.setShortcut("Ctrl+Shift+Right")
        self.act_next.triggered.connect(lambda: self._navigate(1))
        tb.addAction(self.act_next)

        tb.addSeparator()
        self.lbl_pos = QLabel("File —")
        self.lbl_pos.setStyleSheet("padding: 0 8px;")
        tb.addWidget(self.lbl_pos)

        tb.addSeparator()
        # Toggle: filter Prev/Next to .lua files only
        self.act_filter_lua = QAction("Only .lua", self, checkable=True)
        self.act_filter_lua.setChecked(self.file_filter == ".lua")
        self.act_filter_lua.setToolTip(
            "When checked, Prev/Next only jumps between .lua files in the folder."
        )
        self.act_filter_lua.triggered.connect(self._toggle_lua_filter)
        tb.addAction(self.act_filter_lua)

    def _build_menus(self) -> None:
        mb = self.menuBar()

        # ---- File ----
        m_file = mb.addMenu("&File")
        self._add_action(m_file, "&New", QKeySequence.StandardKey.New, self._new_file)
        self._add_action(m_file, "&Open…", QKeySequence.StandardKey.Open, self._open_file)
        self._add_action(m_file, "Open F&older…", QKeySequence("Ctrl+Shift+O"),
                         self._open_folder)
        m_file.addSeparator()
        self._add_action(m_file, "&Save", QKeySequence.StandardKey.Save, self.save_file)
        self._add_action(m_file, "Save &As…", QKeySequence.StandardKey.SaveAs, self._save_as)
        m_file.addSeparator()
        self._add_action(m_file, "E&xit", QKeySequence.StandardKey.Quit, self.close)

        # ---- Edit ----
        m_edit = mb.addMenu("&Edit")
        self.act_undo = self._add_action(m_edit, "&Undo", QKeySequence.StandardKey.Undo,
                                         self.editor.undo)
        self.act_redo = self._add_action(m_edit, "&Redo", QKeySequence.StandardKey.Redo,
                                         self.editor.redo)
        m_edit.addSeparator()
        self._add_action(m_edit, "Cu&t", QKeySequence.StandardKey.Cut, self.editor.cut)
        self._add_action(m_edit, "&Copy", QKeySequence.StandardKey.Copy, self.editor.copy)
        self._add_action(m_edit, "&Paste", QKeySequence.StandardKey.Paste, self.editor.paste)
        self._add_action(m_edit, "&Delete", QKeySequence.StandardKey.Delete,
                         lambda: self.editor.textCursor().removeSelectedText())
        m_edit.addSeparator()
        self._add_action(m_edit, "&Find…", QKeySequence.StandardKey.Find, self._open_find)
        self._add_action(m_edit, "Find Ne&xt", QKeySequence("F3"), self._find_next)
        self._add_action(m_edit, "Find Pre&vious", QKeySequence("Shift+F3"), self._find_prev)
        self._add_action(m_edit, "&Replace…", QKeySequence.StandardKey.Replace,
                         self._open_find)
        m_edit.addSeparator()
        self._add_action(m_edit, "&Go To…", QKeySequence("Ctrl+G"), self._goto_line)
        self._add_action(m_edit, "Select &All", QKeySequence.StandardKey.SelectAll,
                         self.editor.selectAll)
        self._add_action(m_edit, "Time/&Date", QKeySequence("F5"), self._insert_datetime)

        # ---- Format ----
        m_format = mb.addMenu("F&ormat")
        self.act_wrap = QAction("&Word Wrap", self, checkable=True)
        self.act_wrap.setChecked(self.word_wrap)
        self.act_wrap.triggered.connect(self._toggle_wrap)
        m_format.addAction(self.act_wrap)
        self._add_action(m_format, "&Font…", QKeySequence(), self._choose_font)

        # ---- View ----
        m_view = mb.addMenu("&View")
        self._add_action(m_view, "Zoom &In", QKeySequence.StandardKey.ZoomIn,
                         self._zoom_in)
        self._add_action(m_view, "Zoom &Out", QKeySequence.StandardKey.ZoomOut,
                         self._zoom_out)
        self._add_action(m_view, "&Restore Default Zoom", QKeySequence("Ctrl+0"),
                         self._zoom_reset)
        m_view.addSeparator()
        self.act_statusbar = QAction("&Status Bar", self, checkable=True)
        self.act_statusbar.setChecked(True)
        self.act_statusbar.triggered.connect(self._toggle_statusbar)
        m_view.addAction(self.act_statusbar)

        # ---- Mode ---- (window layout: both / head only / tail only)
        m_mode = mb.addMenu("&Mode")
        self._mode_group = QActionGroup(self)
        self._mode_group.setExclusive(True)
        current_mode = QSettings("TwinView", "TwinView").value(
            "windowMode", "both", type=str)
        self._mode_actions = []
        for label, value in (
            ("&Both windows (HEAD + TAIL)", "both"),
            ("&Head only (top of file)",   "head"),
            ("&Tail only (bottom of file)", "tail"),
        ):
            act = QAction(label, self, checkable=True)
            act.setData(value)
            act.setActionGroup(self._mode_group)
            act.setChecked(value == current_mode)
            act.triggered.connect(lambda checked, m=value: self._set_mode(m))
            m_mode.addAction(act)
            self._mode_actions.append(act)

        m_mode.addSeparator()
        # Follow Explorer selection: single-click a .lua file in Explorer
        # and TwinView switches to it (no new windows). HEAD only.
        self.act_follow = QAction("&Follow Explorer Selection", self, checkable=True)
        follow_saved = QSettings("TwinView", "TwinView").value(
            "followExplorer", False, type=bool)
        self.act_follow.setChecked(follow_saved)
        self.act_follow.setToolTip(
            "When on, single-clicking a .lua file in File Explorer switches\n"
            "TwinView to it automatically. No new windows open."
        )
        self.act_follow.triggered.connect(self._on_follow_toggled)
        m_mode.addAction(self.act_follow)

        # ---- Memory ---- (LRU file cache size, in MB)
        m_mem = mb.addMenu("Me&mory")
        mem_widget = QWidget()
        mem_layout = QVBoxLayout(mem_widget)
        mem_layout.setContentsMargins(12, 8, 12, 8)
        self._mem_label = QLabel()
        current_mb = int(QSettings("TwinView", "TwinView").value(
            "memoryCacheMB", 50, type=int))
        self._mem_slider = QSlider(Qt.Orientation.Horizontal)
        self._mem_slider.setMinimum(1)
        self._mem_slider.setMaximum(500)
        self._mem_slider.setValue(current_mb)
        self._mem_slider.valueChanged.connect(self._on_memory_slider)
        hint = QLabel(
            "ALL .lua files in the current folder are preloaded into memory\n"
            "(up to this size) on a background thread. When the cache is full,\n"
            "the oldest files are evicted — so navigating between large .lua\n"
            "files is instant. Set higher for folders with many big files."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: palette(mid); font-size: 11px;")
        mem_layout.addWidget(self._mem_label)
        mem_layout.addWidget(self._mem_slider)
        mem_layout.addWidget(hint)
        self._update_mem_label()
        # Embed the widget via a QWidgetAction (imported at top of file)
        wa = QWidgetAction(self)
        wa.setDefaultWidget(mem_widget)
        m_mem.addAction(wa)
        m_mem.addSeparator()
        self._add_action(m_mem, "&Clear cache now", QKeySequence(),
                         self._clear_memory_cache)
        self._mem_stats_action = self._add_action(
            m_mem, "", QKeySequence(), lambda: None)
        self._mem_stats_action.setEnabled(False)
        m_mem.aboutToShow.connect(self._refresh_mem_stats)

        # ---- Help ----
        m_help = mb.addMenu("&Help")
        self._add_action(m_help, "&View Help", QKeySequence("F1"), self._view_help)
        m_help.addSeparator()
        self._add_action(m_help, "&About", QKeySequence(), self._about)

    def _build_statusbar(self) -> None:
        self.status = QStatusBar(self)
        self.setStatusBar(self.status)
        self.lbl_line = QLabel("Ln 1, Col 1")
        self.lbl_zoom = QLabel("100%")
        self.lbl_enc = QLabel(self.encoding)
        self.lbl_count = QLabel("0 chars")
        self.status.addWidget(self.lbl_line)
        self.status.addPermanentWidget(self.lbl_count)
        self.status.addPermanentWidget(self.lbl_enc)
        self.status.addPermanentWidget(self.lbl_zoom)

    def _add_action(self, menu, text, shortcut, slot) -> QAction:
        act = QAction(text, self)
        if shortcut:
            act.setShortcut(shortcut)
        act.triggered.connect(slot)
        menu.addAction(act)
        return act

    # ------------------------------------------------------------- file ops
    def load_file(self, path: str) -> bool:
        """Load a file. Returns True on success.

        Checks the shared LRU memory cache first — if the file was opened
        recently (within the Memory menu's MB limit), it's served instantly
        with no file I/O or decode. Otherwise falls through to the normal
        background-thread load path.
        """
        path = os.path.abspath(path)
        # ---- Check memory cache first (instant load for previously-opened files) ----
        if self._memory_cache is not None:
            cached = self._memory_cache.get(path)
            if cached is not None:
                text, enc = cached
                self.encoding = enc
                try:
                    size = os.path.getsize(path)
                except OSError:
                    size = 0
                self._apply_text(path, text, size)
                # Preload the next file (in case the user navigates again)
                self._preload_next(1)
                return True
        try:
            size = os.path.getsize(path)
            if size > MAX_FILE_BYTES:
                QMessageBox.warning(self, "File too large",
                                    f"File is {size/1024/1024:.1f} MB. Cap is {MAX_FILE_BYTES/1024/1024:.0f} MB.")
                return False
        except Exception as e:
            QMessageBox.critical(self, "Open error", f"Cannot read file:\n{e}")
            return False

        # Small files: load synchronously (fast enough — <50ms)
        if size < LARGE_FILE_THRESHOLD:
            return self._load_file_sync(path, size)

        # Large files: read+decode on a background thread, then setPlainText
        # on the UI thread. Show wait cursor + "Loading…" in the title.
        self._loading = True
        self._pending_load_path = path
        self._pending_load_size = size
        from PyQt6.QtWidgets import QApplication
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        self.setWindowTitle(f"Loading {os.path.basename(path)} "
                            f"({size/1024/1024:.1f} MB)… — TwinView")

        # Cancel any previous loader still running
        if getattr(self, "_file_loader", None) is not None:
            try:
                self._file_loader.finished.disconnect()
                self._file_loader.error.disconnect()
                self._file_loader.quit()
                self._file_loader.wait(500)
            except Exception:
                pass

        from file_loader import FileLoader
        self._file_loader = FileLoader(path)
        self._file_loader.finished.connect(self._on_file_loaded)
        self._file_loader.error.connect(self._on_file_load_error)
        self._file_loader.start()
        return True

    def _load_file_sync(self, path: str, size: int) -> bool:
        """Synchronous load for small files (<1MB)."""
        _t0 = time.monotonic()
        try:
            from file_loader import _read_and_decode
            text, enc = _read_and_decode(path)
        except Exception as e:
            QMessageBox.critical(self, "Open error", f"Cannot read file:\n{e}")
            return False
        _t1 = time.monotonic()
        self.encoding = enc
        # Cache the decoded text for instant re-loading on Prev/Next
        if self._memory_cache is not None:
            self._memory_cache.put(path, text, enc)
        self._apply_text(path, text, size)
        _t2 = time.monotonic()
        if size >= LARGE_FILE_THRESHOLD:
            _log_load_time(path, size, _t1 - _t0, 0, _t2 - _t1, 0)
        # Preload the next file on a background thread
        self._preload_next(1)
        return True

    def _on_file_loaded(self, text: str, enc: str) -> None:
        """Called on the UI thread when the background FileLoader finishes."""
        path = getattr(self, "_pending_load_path", None)
        size = getattr(self, "_pending_load_size", 0)
        if not path:
            return
        self.encoding = enc
        # Cache the decoded text for instant re-loading on Prev/Next
        if self._memory_cache is not None:
            self._memory_cache.put(path, text, enc)
        self._apply_text(path, text, size)
        from PyQt6.QtWidgets import QApplication
        QApplication.restoreOverrideCursor()
        self._loading = False
        # Preload the next file on a background thread
        self._preload_next(1)

    def _on_file_load_error(self, msg: str) -> None:
        """Called on the UI thread when the background FileLoader fails."""
        from PyQt6.QtWidgets import QApplication
        QApplication.restoreOverrideCursor()
        self._loading = False
        QMessageBox.critical(self, "Open error", f"Cannot read file:\n{msg}")

    def _apply_text(self, path: str, text: str, size: int) -> None:
        """Set the text into the editor with optimizations, then update UI.

        WORD WRAP STAYS ON. The trick: temporarily switch to NoWrap during
        setPlainText (so the bulk insert doesn't trigger wrap layout for
        every line), then switch back to WidgetWidth. Qt only re-wraps the
        VISIBLE lines on the mode switch — far cheaper than wrapping during
        the insert (which wraps ALL lines).
        """
        _t2 = time.monotonic()
        is_large = size >= LARGE_FILE_THRESHOLD

        # Suppress repaints + signals on BOTH editors (shared document)
        editors = [self.editor]
        if self.sibling is not None:
            editors.append(self.sibling.editor)
        prev_update = [(e, e.updatesEnabled()) for e in editors]
        prev_signals = [(e, e.blockSignals(True)) for e in editors]
        for e, _ in prev_update:
            e.setUpdatesEnabled(False)

        # Temporarily disable word wrap during the bulk insert. This is the
        # key optimization: setPlainText with wrap ON triggers wrap layout
        # for EVERY line (O(n*chars)). With NoWrap, the insert is O(n).
        # We re-enable wrap afterward — Qt only re-wraps visible lines then.
        want_wrap = self.word_wrap
        if is_large and want_wrap:
            self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)

        self.editor.setPlainText(text)
        _t3 = time.monotonic()

        # Re-enable word wrap (if it was on). Qt re-wraps only visible lines.
        if is_large and want_wrap:
            self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)

        # Re-enable updates + signals
        for e, _ in prev_update:
            e.setUpdatesEnabled(True)
        for e, _ in prev_signals:
            e.blockSignals(False)
        _t4 = time.monotonic()

        # Update metadata + UI
        self.current_file = path
        try:
            self._last_mtime = os.path.getmtime(path)
        except OSError:
            self._last_mtime = None
        self.editor.document().setModified(False)
        self.lbl_enc.setText(self.encoding)
        self._invalidate_nav_cache()
        self._apply_role_scroll()
        self._update_title()
        self._update_nav_label()
        self._update_status()
        self._nav_grace_until = time.monotonic() + 0.6
        self._schedule_explorer_select(path)

        if is_large:
            _log_load_time(path, size, 0, _t2 - _t2, _t3 - _t2, _t4 - _t3)

    def save_file(self) -> bool:
        if not self.current_file:
            return self._save_as()
        try:
            text = self.editor.toPlainText()
            with open(self.current_file, "w", encoding="utf-8", newline="") as f:
                f.write(text)
            self._last_mtime = os.path.getmtime(self.current_file)
            self.editor.document().setModified(False)
            self.encoding = "UTF-8"
            self.lbl_enc.setText(self.encoding)
            # When documents are shared, the sibling already sees our edits
            # (same QTextDocument) — no reload needed. Just sync mtime.
            if self.sibling is not None and not self._document_shared:
                self.sibling.reload_from_disk(silent=True)
            elif self.sibling is not None:
                self.sibling._last_mtime = self._last_mtime
            self._update_title()
            return True
        except Exception as e:
            QMessageBox.critical(self, "Save error", f"Cannot save file:\n{e}")
            return False

    def _save_as(self) -> bool:
        path, _ = QFileDialog.getSaveFileName(self, "Save As", self.current_file or "")
        if not path:
            return False
        self.current_file = path
        return self.save_file()

    def _new_file(self) -> None:
        if self._confirm_discard():
            self.editor.clear()
            self.current_file = None
            self._last_mtime = None
            self._update_title()

    def _open_file(self) -> None:
        if not self._confirm_discard():
            return
        path, _ = QFileDialog.getOpenFileName(self, "Open")
        if path:
            self.load_file(path)
            self._sync_sibling(path)

    def _open_folder(self) -> None:
        """Open the Folder Browser dialog to pick a folder + .lua file."""
        if not self._confirm_discard():
            return
        # Lazy import to avoid circular dependency / startup cost
        from folder_browser import FolderBrowserDialog
        initial = os.path.dirname(self.current_file) if self.current_file else None
        dlg = FolderBrowserDialog(parent=self, initial_path=initial)
        if dlg.exec() == dlg.DialogCode.Accepted and dlg.selected_file:
            self.file_filter = dlg.file_filter()
            self.act_filter_lua.setChecked(self.file_filter == ".lua")
            # Update the sibling's filter too so nav stays in sync
            if self.sibling is not None:
                self.sibling.file_filter = self.file_filter
                self.sibling.act_filter_lua.setChecked(self.file_filter == ".lua")
            self.load_file(dlg.selected_file)
            self._sync_sibling(dlg.selected_file)

    def _toggle_lua_filter(self, on: bool) -> None:
        """Toggle the .lua-only filter for Prev/Next navigation."""
        self.file_filter = ".lua" if on else ""
        if self.sibling is not None:
            self.sibling.file_filter = self.file_filter
            self.sibling.act_filter_lua.setChecked(on)
            self.sibling._invalidate_nav_cache()
        self._invalidate_nav_cache()
        self._update_nav_label()

    def reload_from_disk(self, silent: bool = False) -> None:
        if not self.current_file:
            return
        try:
            with open(self.current_file, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            pos = self.editor.textCursor().position()
            self.editor.setPlainText(text)
            cursor = self.editor.textCursor()
            cursor.setPosition(min(pos, len(text)))
            self.editor.setTextCursor(cursor)
            self._last_mtime = os.path.getmtime(self.current_file)
            self.editor.document().setModified(False)
            self._apply_role_scroll()
            # When documents are shared, setPlainText reset the sibling's
            # cursor too — re-apply its scroll position.
            if self._document_shared and self.sibling is not None:
                self.sibling._last_mtime = self._last_mtime
                self.sibling._apply_role_scroll()
            if not silent:
                self._update_title()
        except Exception:
            pass

    def _check_external_change(self) -> None:
        if self._loading or not self.current_file or self.editor.document().isModified():
            return
        try:
            mtime = os.path.getmtime(self.current_file)
        except OSError:
            return
        if self._last_mtime is not None and mtime != self._last_mtime:
            self._last_mtime = mtime
            self.reload_from_disk(silent=True)

    def _confirm_discard(self) -> bool:
        if self.editor.document().isModified():
            res = QMessageBox.question(
                self, "Unsaved changes",
                "You have unsaved changes. Discard them?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            return res == QMessageBox.StandardButton.Yes
        return True

    # --------------------------------------------------------------- helpers
    def _apply_role_scroll(self) -> None:
        """Head window scrolls to the top; tail window scrolls to the bottom."""
        if self.role == "tail":
            # scroll to end
            cursor = self.editor.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.End)
            self.editor.setTextCursor(cursor)
            sb = self.editor.verticalScrollBar()
            sb.setValue(sb.maximum())
        else:
            cursor = self.editor.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(cursor)
            sb = self.editor.verticalScrollBar()
            sb.setValue(0)

    def _navigate(self, direction: int) -> None:
        if self.on_navigate is not None:
            # Pass the live file_filter so the toggle takes effect immediately
            new_path = self.on_navigate(direction, self.file_filter)
            if new_path:
                if self._confirm_discard():
                    self.load_file(new_path)
                    if self.sibling is not None:
                        self._sync_sibling(new_path)

    def _preload_next(self, direction: int) -> None:
        """Preload the next file in `direction` into the memory cache on a
        background thread, so the user's next Prev/Next press is instant."""
        if self._memory_cache is None or self.on_navigate is None:
            return
        try:
            next_path = self.on_navigate(direction, self.file_filter)
            if next_path:
                self._memory_cache.preload(next_path)
        except Exception:
            pass

    def _sync_sibling(self, path: str) -> None:
        """Tell the sibling about a newly-loaded file.

        When documents are shared, the sibling already has the content (same
        QTextDocument) — just update metadata + scroll. Otherwise, do a full
        load_file (re-reads from disk).
        """
        if self.sibling is None:
            return
        if self._document_shared:
            self.sibling._on_shared_load(path, self._last_mtime, self.encoding)
        else:
            self.sibling.load_file(path)

    def _get_nav_files(self) -> list[str]:
        """Return the sorted file list for the current folder, cached.

        PERFORMANCE: uses os.scandir (file type in one syscall — no per-file
        stat) and folder-mtime invalidation. First call in a folder costs
        ~1 scandir + 1 stat; subsequent calls are O(1) comparisons.
        """
        if not self.current_file:
            return []
        folder = os.path.dirname(self.current_file)
        cache_key = (folder, self.file_filter)
        # Check cache: must match folder+filter AND folder mtime must be unchanged
        try:
            folder_mtime = os.stat(folder).st_mtime
        except OSError:
            return []
        if (self._nav_cache is not None
                and (self._nav_cache[0], self._nav_cache[1]) == cache_key
                and self._nav_cache[3] == folder_mtime):
            return self._nav_cache[2]
        # Cache miss — rebuild using os.scandir (much faster than listdir+isfile)
        try:
            names = [
                e.name for e in os.scandir(folder)
                if e.is_file()
                and (not self.file_filter or e.name.lower().endswith(self.file_filter))
            ]
        except OSError:
            names = []
        files = explorer_sorted(names)
        # cache tuple: (folder, filter, files, folder_mtime)
        self._nav_cache = (folder, self.file_filter, files, folder_mtime)
        return files

    def _invalidate_nav_cache(self) -> None:
        self._nav_cache = None

    def _update_nav_label(self) -> None:
        if not self.current_file:
            self.lbl_pos.setText("No file")
            return
        files = self._get_nav_files()
        try:
            idx = files.index(os.path.basename(self.current_file)) + 1
            tag = f" [{self.file_filter}]" if self.file_filter else ""
            self.lbl_pos.setText(
                f"{os.path.basename(self.current_file)}  ({idx}/{len(files)}){tag}"
            )
        except ValueError:
            self.lbl_pos.setText(os.path.basename(self.current_file))

    def _on_text_changed(self) -> None:
        # O(1) — just update char count. characterCount() is a document
        # property, not a full-text copy like toPlainText().
        self.lbl_count.setText(f"{self.editor.document().characterCount() - 1} chars")

    def _update_status(self) -> None:
        cursor = self.editor.textCursor()
        block = cursor.blockNumber() + 1
        pos_in_block = cursor.positionInBlock() + 1
        self.lbl_line.setText(f"Ln {block}, Col {pos_in_block}")
        # O(1) char count — characterCount() includes a trailing null, so -1.
        self.lbl_count.setText(f"{self.editor.document().characterCount() - 1} chars")
        pct = 100 + self._zoom_level * 10
        self.lbl_zoom.setText(f"{pct}%")

    # ---------------------------------------------------- shared document
    def _on_shared_load(self, path: str, mtime: float | None = None,
                        encoding: str = "UTF-8") -> None:
        """Called on the sibling when documents are shared.

        Skips the file I/O (the document content is already set by the other
        window). Just updates metadata, scroll position, and UI.
        """
        self.current_file = path
        if mtime is None:
            try:
                mtime = os.path.getmtime(path)
            except OSError:
                mtime = None
        self._last_mtime = mtime
        self.encoding = encoding
        self.lbl_enc.setText(encoding)
        self._invalidate_nav_cache()
        self._apply_role_scroll()
        self._update_title()
        self._update_nav_label()
        self._update_status()
        self._nav_grace_until = time.monotonic() + 0.6
        self._schedule_explorer_select(path)

    # ---------------------------------------------------- explorer select
    def _schedule_explorer_select(self, file_path: str) -> None:
        """Debounce the Explorer-highlight COM call by 300 ms.

        Rapid Prev/Next navigation fires many load_file calls in quick
        succession — without debouncing, each one triggers a COM call that
        iterates all open Explorer windows, causing visible lag.

        Runs EVEN when Follow-Explorer-Selection is active: after a manual
        Prev/Next we must sync Explorer's selection to the new file, otherwise
        the follow-timer would see the stale selection and revert the
        navigation. The grace period (_nav_grace_until) keeps follow quiet
        long enough for this select to complete first.
        """
        self._pending_explorer_path = file_path
        self._explorer_select_timer.start(300)

    def _do_explorer_select(self) -> None:
        """Actually perform the COM call (fired by the debounce timer)."""
        if self._pending_explorer_path is None:
            return
        path = self._pending_explorer_path
        self._pending_explorer_path = None
        self._select_in_explorer(path)

    def _zoom_in(self) -> None:
        self.editor.zoomIn(1)
        self._zoom_level += 1
        self._update_status()

    def _zoom_out(self) -> None:
        self.editor.zoomOut(1)
        self._zoom_level -= 1
        self._update_status()

    def _zoom_reset(self) -> None:
        # QPlainTextEdit has no zoomTo() — undo the accumulated zoom.
        if self._zoom_level > 0:
            self.editor.zoomOut(self._zoom_level)
        elif self._zoom_level < 0:
            self.editor.zoomIn(-self._zoom_level)
        self._zoom_level = 0
        self._update_status()

    # ------------------------------------------------- follow explorer sel
    def _on_follow_toggled(self, on: bool) -> None:
        QSettings("TwinView", "TwinView").setValue("followExplorer", on)
        self._set_follow_explorer(on)
        if self.sibling is not None:
            self.sibling.act_follow.setChecked(on)

    def _set_follow_explorer(self, on: bool) -> None:
        """Start/stop the follow-Explorer-selection timer.

        Only HEAD runs the timer (TAIL shares the document, so navigating
        HEAD updates TAIL automatically).
        """
        self._following_explorer = on
        if on and self.role == "head":
            self._follow_timer.start()
        else:
            self._follow_timer.stop()

    def _follow_explorer_tick(self) -> None:
        """Poll Explorer for the selected .lua file.

        Only navigates when the selection CHANGES from what we last observed
        — NOT every time it differs from the current file. This is the key
        difference that prevents the revert bug:

        After Prev/Next, _select_in_explorer tries to sync Explorer. If it
        succeeds, follow sees the new file → different from last seen →
        go_to_file (which no-ops because we're already on it). If select
        FAILS, Explorer still shows the old file — but that's the SAME file
        we saw before the navigation → no change → no revert.

        Only when the user EXPLICITLY clicks a different file in Explorer does
        the selection differ from what we last saw → navigate.
        """
        if (self._loading or self.on_go_to_file is None
                or not self.current_file
                or not self._following_explorer):
            return
        if time.monotonic() < self._nav_grace_until:
            return  # let _select_in_explorer sync Explorer first
        folder = os.path.dirname(self.current_file)
        selected = _get_explorer_selected_lua(folder)
        if not selected:
            return
        sel_norm = os.path.normpath(selected).lower()
        # Only act when the selection CHANGES from what we last observed.
        # This is what prevents the revert: after Prev/Next, if select
        # failed, Explorer shows the same file as last tick → no change.
        if sel_norm == self._last_explorer_selection:
            return
        self._last_explorer_selection = sel_norm
        # Selection changed — if it's not our current file, navigate to it.
        cur_norm = os.path.normpath(self.current_file).lower()
        if sel_norm != cur_norm:
            self.on_go_to_file(selected)

    def _update_title(self) -> None:
        name = os.path.basename(self.current_file) if self.current_file else "Untitled"
        mod = " *" if self.editor.document().isModified() else ""
        tag = "HEAD" if self.role == "head" else "TAIL"
        self.setWindowTitle(f"[{tag}] {name}{mod} — TwinView")

    # --------------------------------------------------------------- dialogs
    def _toggle_wrap(self, on: bool) -> None:
        self.word_wrap = on
        self.editor.setLineWrapMode(
            QPlainTextEdit.LineWrapMode.WidgetWidth if on
            else QPlainTextEdit.LineWrapMode.NoWrap
        )

    def _choose_font(self) -> None:
        font, ok = QFontDialog.getFont(self.editor.font(), self, "Select Font")
        if ok:
            self.editor.setFont(font)
            self._base_font_size = font.pointSize()

    def _toggle_statusbar(self, on: bool) -> None:
        self.status.setVisible(on)

    # ------------------------------------------------------------- memory
    def _on_memory_slider(self, mb: int) -> None:
        QSettings("TwinView", "TwinView").setValue("memoryCacheMB", mb)
        self._update_mem_label()
        if self._memory_cache is not None:
            self._memory_cache.set_max_megabytes(mb)
            self._refresh_mem_stats()

    def _update_mem_label(self) -> None:
        mb = self._mem_slider.value()
        self._mem_label.setText(f"Memory cache: {mb} MB")

    def _clear_memory_cache(self) -> None:
        if self._memory_cache is not None:
            self._memory_cache.clear()
            self._refresh_mem_stats()

    def _refresh_mem_stats(self) -> None:
        if self._memory_cache is None:
            self._mem_stats_action.setText("Cache: disabled")
            return
        count, used_mb, max_mb = self._memory_cache.stats()
        self._mem_stats_action.setText(
            f"Cache: {count} file(s), {used_mb} / {max_mb} MB"
        )

    # --------------------------------------------------- resize / move
    def resizeEvent(self, event) -> None:
        """Debounce word-wrap re-layout during window resize for 120Hz movement.

        On every resize event Qt recomputes wrap positions for visible lines.
        For a 20MB file this is expensive → laggy dragging. We suppress updates
        + switch to NoWrap during the drag, then re-enable 120ms after the user
        stops. The window moves at full refresh rate; layout snaps when settled.
        """
        if not self._resizing and self.word_wrap and self.current_file:
            try:
                size = os.path.getsize(self.current_file)
            except OSError:
                size = 0
            if size >= 1_000_000:  # only debounce for large files
                self._resizing = True
                self.editor.setUpdatesEnabled(False)
                self.editor.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self._resize_timer.start()  # reset the 120ms settle timer
        super().resizeEvent(event)

    def moveEvent(self, event) -> None:
        """Treat move like resize — suppress repaints during move for smoothness."""
        self._resize_timer.start()
        super().moveEvent(event)

    def _on_resize_settled(self) -> None:
        """Re-enable updates + word wrap after the user stops resizing/moving."""
        if self._resizing:
            self._resizing = False
            if self.word_wrap:
                self.editor.setLineWrapMode(
                    QPlainTextEdit.LineWrapMode.WidgetWidth)
            self.editor.setUpdatesEnabled(True)
            self.editor.update()
        # Also refresh the sibling (shared document)
        if self.sibling is not None and self.sibling._resizing:
            self.sibling._on_resize_settled()

    # ------------------------------------------------------------- mode
    def _set_mode(self, mode: str) -> None:
        """Persist the window mode and apply it to self + sibling live."""
        QSettings("TwinView", "TwinView").setValue("windowMode", mode)
        self._apply_mode(mode)
        if self.sibling is not None:
            self.sibling._apply_mode(mode)
            for act in self.sibling._mode_actions:
                act.setChecked(act.data() == mode)

    def _apply_mode(self, mode: str) -> None:
        """Show or hide this window based on the selected mode."""
        if mode == "both":
            self.show()
        elif mode == "head":
            if self.role == "head":
                self.show()
            else:
                self.hide()
        elif mode == "tail":
            if self.role == "tail":
                self.show()
            else:
                self.hide()
        if self.isVisible():
            self.raise_()
            self.activateWindow()

    # ---------------------------------------------------- explorer select
    def _select_in_explorer(self, file_path: str) -> None:
        """Highlight the current file in any open File Explorer window.

        Uses COM automation via pywin32 (optional). Silently does nothing if
        pywin32 is not installed or no matching Explorer window is open.
        """
        if sys.platform != "win32":
            return
        try:
            from win32com.client import Dispatch
            import pythoncom
            pythoncom.CoInitialize()
        except ImportError:
            return  # pywin32 not installed — skip silently
        except Exception:
            return

        folder_path = os.path.normpath(os.path.dirname(file_path))
        filename = os.path.basename(file_path)
        try:
            shell = Dispatch("Shell.Application")
            for window in shell.Windows():
                try:
                    doc = window.Document
                    # Get the folder path of this Explorer window
                    try:
                        win_folder = doc.Folder.Self.Path
                    except Exception:
                        try:
                            win_folder = doc.Self.Path
                        except Exception:
                            continue
                    if os.path.normpath(str(win_folder)).lower() != folder_path.lower():
                        continue
                    # Found the matching folder — select the file
                    item = doc.ParseName(filename)
                    if item:
                        # SVSI_SELECT=0x1 | SVSI_DESELECTOTHERS=0x4 | SVSI_ENSUREVISIBLE=0x8
                        doc.SelectItem(item, 0x1 | 0x4 | 0x8)
                    break
                except Exception:
                    continue
        except Exception:
            pass

    def _open_find(self) -> None:
        if not hasattr(self, "_find_dialog") or self._find_dialog is None:
            self._find_dialog = FindReplaceDialog(self)
        self._find_dialog.show()
        self._find_dialog.raise_()
        self._find_dialog.find_edit.setFocus()

    def _find_next(self) -> None:
        if hasattr(self, "_find_dialog") and self._find_dialog and self._find_dialog.isVisible():
            self._find_dialog._find_next()
        else:
            self._open_find()

    def _find_prev(self) -> None:
        if hasattr(self, "_find_dialog") and self._find_dialog and self._find_dialog.isVisible():
            self._find_dialog._find_prev()
        else:
            self._open_find()

    def _goto_line(self) -> None:
        n, ok = QInputDialog.getInt(self, "Go To Line", "Line number:", 1, 1,
                                    max(1, self.editor.document().blockCount()))
        if ok:
            block = self.editor.document().findBlockByNumber(n - 1)
            if block.isValid():
                cursor = self.editor.textCursor()
                cursor.setPosition(block.position())
                self.editor.setTextCursor(cursor)
                self.editor.centerCursor()

    def _insert_datetime(self) -> None:
        now = datetime.datetime.now().strftime("%H:%M %d/%m/%Y")
        self.editor.insertPlainText(now)

    def _view_help(self) -> None:
        QMessageBox.information(
            self, "TwinView Help",
            "TwinView opens two pinned windows:\n"
            "  • HEAD shows the top of the file\n"
            "  • TAIL shows the bottom of the file\n\n"
            "Use ◀ Prev / Next ▶ (or Ctrl+Shift+←/→) to fly through files in\n"
            "the same folder. Both windows sync on save. The theme follows\n"
            "Windows 11 dark/light automatically.",
        )

    def _about(self) -> None:
        QMessageBox.about(
            self, "About TwinView",
            "<h3>TwinView</h3>"
            "<p>Top &amp; bottom file viewer for Windows 11.</p>"
            "<p>Two pinned Notepad-style windows — one for the head, one for\n"
            "the tail of a file. Auto dark/light theme, full Notepad menus,\n"
            "rapid folder navigation.</p>",
        )

    # --------------------------------------------------------------- close
    def closeEvent(self, event) -> None:
        if not self._confirm_discard():
            event.ignore()
            return
        super().closeEvent(event)
