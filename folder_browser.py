"""
folder_browser.py
=================
A startup dialog that lets the user **enter a folder path** and pick a
``.lua`` file from that folder, instead of relying on Windows Open-with.

Shown when TwinView is launched with no file argument, or via the
``File -> Open Folder...`` menu item.

Features
--------
- Paste / type a folder path, or click ``Browse...`` to pick one.
- A live list of ``.lua`` files (and a toggle to show all files).
- Double-click a file (or select + Open) to launch the two pinned windows.
- Remembers the last-used folder for next launch (stored in QSettings).
"""

from __future__ import annotations

import os

from PyQt6.QtCore import QSettings, Qt
from PyQt6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
)


class FolderBrowserDialog(QDialog):
    """Dialog for picking a folder + a .lua file inside it.

    On accept, ``self.selected_file`` holds the absolute path to open
    (or None if the user just wants to open the folder's first file),
    and ``self.selected_folder`` holds the folder.
    """

    def __init__(self, parent=None, initial_path: str | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("TwinView — Open Folder")
        self.setModal(True)
        self.resize(560, 460)
        self.selected_file: str | None = None
        self.selected_folder: str | None = None
        self.filter_lua_only = True

        # Remember last-used folder
        self._settings = QSettings("TwinView", "TwinView")
        last = self._settings.value("lastFolder", "", type=str)

        layout = QVBoxLayout(self)

        # --- Folder path row ---
        row = QHBoxLayout()
        row.addWidget(QLabel("Folder:"))
        self.path_edit = QLineEdit(initial_path or last)
        self.path_edit.setPlaceholderText("C:\\path\\to\\your\\lua\\folder")
        self.path_edit.textChanged.connect(self._refresh_list)
        row.addWidget(self.path_edit, 1)
        browse_btn = QPushButton("Browse…")
        browse_btn.clicked.connect(self._browse)
        row.addWidget(browse_btn)
        layout.addLayout(row)

        # --- Filter row ---
        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("Show:"))
        self.rb_lua = QRadioButton(".lua files")
        self.rb_lua.setChecked(True)
        self.rb_lua.toggled.connect(self._refresh_list)
        self.rb_all = QRadioButton("All files")
        self.rb_all.toggled.connect(self._refresh_list)
        filter_row.addWidget(self.rb_lua)
        filter_row.addWidget(self.rb_all)
        filter_row.addStretch(1)
        self.lbl_count = QLabel("")
        self.lbl_count.setStyleSheet("color: palette(mid);")
        filter_row.addWidget(self.lbl_count)
        layout.addLayout(filter_row)

        # --- File list ---
        self.list_widget = QListWidget()
        self.list_widget.itemDoubleClicked.connect(self._on_item_double_click)
        layout.addWidget(self.list_widget, 1)

        # --- Hint ---
        hint = QLabel(
            "Tip: pick a file and press Open (or double-click) to launch the "
            "two pinned windows. Use ◀ Prev / Next ▶ inside the windows to "
            "fly through the rest."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: palette(mid); font-size: 11px;")
        layout.addWidget(hint)

        # --- Buttons ---
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Open
            | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Open).setEnabled(False)
        buttons.accepted.connect(self._on_open)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self._open_button = buttons.button(QDialogButtonBox.StandardButton.Open)

        # Initial list refresh
        if initial_path or last:
            self._refresh_list()
        else:
            self.path_edit.setFocus()

    # ------------------------------------------------------------- handlers
    def _browse(self) -> None:
        start = self.path_edit.text().strip() or ""
        folder = QFileDialog.getExistingDirectory(self, "Select Folder", start)
        if folder:
            self.path_edit.setText(folder)

    def _refresh_list(self, *_) -> None:
        self.list_widget.clear()
        folder = self.path_edit.text().strip()
        if not folder or not os.path.isdir(folder):
            self.lbl_count.setText("")
            self._open_button.setEnabled(False)
            return
        self.selected_folder = folder
        lua_only = self.rb_lua.isChecked()
        try:
            from explorer_sort import explorer_sorted
            # os.scandir gets file type in the same syscall as listing —
            # much faster than os.listdir + os.path.isfile (one stat per file).
            names = [
                e.name for e in os.scandir(folder)
                if e.is_file()
                and (not lua_only or e.name.lower().endswith(".lua"))
            ]
            files = explorer_sorted(names)
        except OSError:
            self.lbl_count.setText("Cannot read folder")
            self._open_button.setEnabled(False)
            return
        for f in files:
            item = QListWidgetItem(f)
            item.setData(Qt.ItemDataRole.UserRole, os.path.join(folder, f))
            self.list_widget.addItem(item)
        self.lbl_count.setText(f"{len(files)} file(s)")
        self._open_button.setEnabled(len(files) > 0)
        if files:
            self.list_widget.setCurrentRow(0)

    def _on_item_double_click(self, _item: QListWidgetItem) -> None:
        self._on_open()

    def _on_open(self) -> None:
        folder = self.path_edit.text().strip()
        if not os.path.isdir(folder):
            return
        self.selected_folder = folder
        # Remember for next time
        self._settings.setValue("lastFolder", folder)
        current = self.list_widget.currentItem()
        if current:
            self.selected_file = current.data(Qt.ItemDataRole.UserRole)
        elif self.list_widget.count() > 0:
            self.selected_file = self.list_widget.item(0).data(
                Qt.ItemDataRole.UserRole
            )
        else:
            self.selected_file = None
        if self.selected_file:
            self.accept()

    # ------------------------------------------------------------- accessors
    def file_filter(self) -> str:
        """Return '.lua' if lua-only is checked, else '' for all files."""
        return ".lua" if self.rb_lua.isChecked() else ""
