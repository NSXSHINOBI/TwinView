# TwinView

A Python desktop app for **Windows 11** that opens **two pinned, Notepad-style
windows** for any file — one showing the **top (head)** of the file and one
showing the **bottom (tail)**. Built for rapidly inspecting & editing code,
config and log files (`.lua`, `.py`, `.json`, `.txt`, …).

![TwinView layout](https://img.shields.io/badge/Windows-11-0078D4) ![Python](https://img.shields.io/badge/Python-3.10+-3776AB) ![PyQt6](https://img.shields.io/badge/PyQt6-6.6+-41CD52)

---

## Features

- **Single instance** — opening another `.lua` file while TwinView is running
  switches the existing windows to it (no duplicate GUIs). Uses a local-socket
  handoff so the second launch exits cleanly.
- **Follow Explorer selection** — toggle **Mode → Follow Explorer Selection**
  and single-clicking a `.lua` file in File Explorer switches TwinView to it
  automatically (no double-click, no new windows). Saved across launches.
- **Two pinned windows** — HEAD (top of file) + TAIL (bottom of file), both
  always-on-top so they float above File Explorer while you browse.
- **Full Windows 11 Notepad menus** (matching IoT LTSC Notepad):
  - **File** — New, Open, Open Folder, Save, Save As, Exit
  - **Edit** — Undo/Redo, Cut/Copy/Paste/Delete, Find, Find Next/Previous,
    Replace, Go To line, Select All, Insert Time/Date
  - **Format** — Word Wrap toggle, Font picker
  - **View** — Zoom In/Out/Reset, Status Bar toggle
  - **Mode** — Both / Head only / Tail only / Follow Explorer Selection
  - **Help** — View Help, About
- **Auto dark / light theme** — reads the live Windows 11 theme from the
  registry (`AppsUseLightTheme`) and re-applies every 2 s, so it flips the
  moment you toggle Windows dark mode.
- **Folder-path entry** — launch TwinView with no file (or via
  **File → Open Folder…**) and a dialog lets you **paste a folder path**
  and pick a `.lua` file from a list. Remembers the last folder. Toggle
  "Only .lua" to show all files instead.
- **Rapid folder navigation** — `◀ Prev file` / `Next file ▶` toolbar buttons
  (or `Ctrl+Shift+←/→`) jump to the previous/next file in the same folder,
  loading both windows at once. The "Only .lua" toggle restricts navigation
  to `.lua` files only.
- **Synced editing** — saving in one window reloads the other, so HEAD and
  TAIL always agree.
- **Status bar** — line/column, char count, encoding, zoom level.
- **Open with integration** — registers itself in the Windows 11 "Open with"
  dialog for **every** file type, and `register-ext .lua` makes it the
  default `.lua` handler.

---

## Quick start

```bat
cd file-viewer-app
pip install -r requirements.txt
python installer.py install
python installer.py register-ext .lua
```

Then **either**:
- Right-click any `.lua` file → **Open with → TwinView** (or just double-click
  if you ran `register-ext .lua`), **or**
- Run `python main.py` and **paste a folder path** in the dialog to browse
  `.lua` files in that folder.

Two pinned windows appear: HEAD at the top of the file, TAIL at the bottom.
**No cmd window appears** — the app launches via `pythonw.exe` directly.

---

## Diagnosing "it still doesn't open" / "window flashes 1ms then closes"

### The 1ms-flash crash (NOW FIXED)

Under `pythonw.exe`, `sys.stdout` and `sys.stderr` are **both `None`**. If
anything in the Qt event loop triggered a warning, a `print()`, or an
unhandled exception in a Qt slot, Python tried to write to `None` →
`AttributeError` → the default `sys.excepthook` tried to print the traceback
to `None` → secondary crash → the app died instantly with NO visible error.
This was the "window flashes for 1ms then closes" bug.

**Now fixed:** `main.py` redirects `sys.stdout`/`sys.stderr` to
`twinview.log` when they are `None`, and installs a custom `sys.excepthook`
that (a) writes the traceback to the log AND (b) shows a native Win32
MessageBox. PyQt6 calls `sys.excepthook` for unhandled exceptions in slots,
so this covers both the main thread and Qt callbacks.

### Step-by-step diagnosis

**Step 1 — see the real error with a console attached:**

```bat
cd file-viewer-app
python installer.py open-test C:\path\to\your\file.lua
```

This runs `main.py` with `python.exe` (NOT `pythonw`), so a console stays
open and every error is printed. This is the definitive way to see what's
wrong.

**Step 2 — read the crash log:**

```bat
python installer.py show-log
```

Prints the last 60 lines of `twinview.log` and opens it in Notepad. If the
app crashed under pythonw, the traceback is here.

**Step 3 — run the full diagnostic:**

```bat
python installer.py test
```

Checks: pythonw.exe found, main.py present, PyQt6 importable, local modules
importable, the Open-with registry command registered, and scans the log for
crash records. Each prints `[OK]` / `[FAIL]` with a fix hint.

**Step 4 — re-register + fix the .lua association:**

```bat
pip install -r requirements.txt
python installer.py uninstall
python installer.py install
python installer.py register-ext .lua
```

Common causes & fixes:

1. **PyQt6 not installed** → `pip install -r requirements.txt`
2. **Window flashes 1ms** → now fixed by the stdout/stderr redirect; if it
   still happens, run `open-test` to see the real error.
3. **TwinView not in the Open-with dropdown** → run
   `python installer.py register-ext .lua`. This writes to ALL the registry
   locations Windows 11 checks, including `Explorer\FileExts\.lua\OpenWithProgids`
   (the one the modern "Choose another app" flyout reads). If it still
   doesn't show, restart Explorer (Task Manager → Windows Explorer → Restart).
4. **.lua association stuck on "Python"** → **Settings → Apps → Default apps →**
   search `.lua` → **Reset**, then `register-ext .lua` and confirm via
   right-click → Open with → Always use this app.
5. **pythonw.exe missing** → reinstall Python from
   [python.org](https://python.org) (tick "Add to PATH").

The app also adds a direct **"Open with TwinView"** right-click context menu
entry for ALL files (via `register-ext`), as a reliable fallback that
doesn't depend on the Open-with dialog.

---

## Installer commands

```bat
python installer.py install            :: register in Open-with for all files
python installer.py uninstall          :: remove all registrations + context menu
python installer.py register-ext .lua  :: set TwinView as .lua handler (+ context menu)
python installer.py test               :: diagnose launch problems
python installer.py open-test <file>   :: run with console (see real error)
python installer.py show-log           :: read twinview.log
```

---

## Running directly (no install)

Open a single file:

```bat
python main.py C:\path\to\your\file.lua
```

Or open the **folder browser** to pick a `.lua` file from a folder:

```bat
python main.py
```

Or pass a folder path directly:

```bat
python main.py C:\path\to\your\lua\folder
```

Both windows open immediately, scrolled to head and tail respectively.

---

## Enabling true single-click-to-open

Windows opens files with a **double**-click by default. A single app cannot
override this for itself alone (that requires a shell extension). To enable
**single-click-to-open** system-wide (which then applies to TwinView when it
is the default handler):

1. Open **File Explorer**
2. Click the **`···`** menu → **Options**
3. **General** tab → under *Click items as follows*, choose
   **"Single-click to open an item (point to select)"**
4. Click **OK**

Now single-clicking a file whose default app is TwinView launches the two
windows instantly.

### Making TwinView the default for a file type

Right-click a `.lua` file → **Open with** → **Choose another app** → pick
**TwinView** → tick **"Always use this app"** → **OK**.

---

## File layout

```
file-viewer-app/
├── main.py              # entry point — opens HEAD + TAIL windows (sys.path bootstrap)
├── folder_browser.py    # folder-path entry + .lua file picker dialog
├── notepad_editor.py    # Notepad-style editor window (menus, status bar)
├── theme_manager.py     # live Windows 11 dark/light theme detection
├── installer.py         # Open-with registration + register-ext + diagnostics
├── requirements.txt
└── README.md
```

---

## How the dual-window sync works

Both `HEAD` and `TAIL` windows load the **whole file**; they only differ in
scroll position (`HEAD` → start, `TAIL` → end) and title tag. Each window
holds a reference to its **sibling**. When you **Save** in either window, the
sibling reloads from disk so both views stay consistent. A 1.5 s timer also
detects external edits (e.g. another program rewrote the file) and reloads
silently when the editor buffer is unmodified.

---

## Troubleshooting

- **"cmd window pops up and nothing happens"** — this was caused by an older
  `.bat`-based launcher. Run `python installer.py uninstall` then
  `python installer.py install` to switch to the direct-`pythonw.exe`
  registration (no cmd window). Also make sure `pip install -r requirements.txt`
  succeeded — if PyQt6 is missing, `main.py` now pops up a visible Win32
  MessageBox telling you so, instead of failing silently.
- **Double-clicking a `.lua` file opens Python / does nothing** — you set the
  file association to "Python" instead of "TwinView". Reset via
  *Settings → Apps → Default apps → `.lua` → Reset*, then re-associate with
  TwinView via right-click → Open with → Choose another app.
- **"TwinView doesn't appear in Open with"** — re-run
  `python installer.py install`. The registry entry lives under
  `HKCU\Software\Classes\Applications\TwinView.exe`.
- **`pythonw.exe` not found** — reinstall Python from
  [python.org](https://python.org) (tick "Add to PATH"). The Microsoft Store
  version also includes `pythonw.exe`.
- **Theme doesn't switch** — confirm you're on Windows 10/11 and toggling
  *Settings → Personalisation → Colours → Choose your mode*.

---

Built with PyQt6. Not affiliated with Microsoft; "Notepad" referenced only to
describe feature parity.
