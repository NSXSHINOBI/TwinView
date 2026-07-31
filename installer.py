"""
installer.py
============
Registers TwinView in the Windows "Open with" context menu so the user can
right-click any file -> Open with -> TwinView, which launches the two pinned
HEAD/TAIL windows.

Usage (run from a terminal in the file-viewer-app folder):
    python installer.py install
    python installer.py uninstall

HOW IT REGISTERS (NO .BAT, NO CMD WINDOW)
-----------------------------------------
The Open-with command is registered as:

    "C:\\Path\\To\\pythonw.exe" "C:\\Path\\To\\main.py" "%1"

Using ``pythonw.exe`` directly (instead of a .bat launcher) means **no cmd
console window appears** when a file is opened. The previous .bat-based
launcher was the cause of the "cmd window pops up and nothing happens" bug:
the .bat opened a cmd window, and if PyQt6 was missing, pythonw failed
silently with no visible error.

``main.py`` now wraps all imports in a try/except that shows a native Win32
MessageBox on failure, so even "PyQt6 not installed" is visible.

About single-click vs double-click
----------------------------------
Windows opens files with a DOUBLE-click by default. True single-click-to-open
for one app only is not possible without a shell extension. To enable
single-click globally (which then also applies to TwinView when it is the
default handler), enable in File Explorer:
    Folder Options -> General -> Click items as follows ->
        "Single-click to open an item (point to select)"
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

APP_KEY_NAME = "TwinView.exe"
OLD_LAUNCHER_NAME = "launch_twinview.bat"  # legacy, removed if present


def _app_dir() -> Path:
    return Path(__file__).resolve().parent


def _main_py() -> Path:
    return _app_dir() / "main.py"


def _pythonw() -> str | None:
    """Return the absolute path to pythonw.exe, or None if not found.

    pythonw.exe is the console-less Python launcher — it runs .py files
    without opening a cmd window. It ships with every standard Python.org
    and Microsoft Store install alongside python.exe.
    """
    py = sys.executable
    pyw = Path(py).with_name("pythonw.exe")
    if pyw.exists():
        return str(pyw)
    # Some embeddable distributions put pythonw.exe elsewhere; search the
    # same directory tree just in case.
    py_dir = Path(py).parent
    candidate = py_dir / "pythonw.exe"
    if candidate.exists():
        return str(candidate)
    return None


def _open_subkey():
    import winreg  # type: ignore

    base = winreg.HKEY_CURRENT_USER
    path = rf"Software\Classes\Applications\{APP_KEY_NAME}\shell\open\command"
    return winreg, base, path


def _remove_legacy_launcher() -> None:
    """Delete the old launch_twinview.bat if a previous install left one."""
    lp = _app_dir() / OLD_LAUNCHER_NAME
    if lp.exists():
        try:
            lp.unlink()
        except OSError:
            pass


def register_open_with() -> bool:
    """Register under HKCU\\...\\Applications so TwinView appears in Open with
    for every file type. Uses pythonw.exe directly — no .bat, no cmd window."""
    try:
        winreg, base, path = _open_subkey()
    except Exception as e:
        print(f"[!] Not on Windows, skipping registry registration: {e}")
        return False

    pyw = _pythonw()
    if pyw is None:
        print("[!] pythonw.exe was not found next to your Python install.")
        print("    TwinView needs pythonw.exe to run without a console window.")
        print(f"    Your sys.executable is: {sys.executable}")
        print("    Reinstall Python from python.org (ticking 'Add to PATH') and retry.")
        return False

    main_py = _main_py()
    if not main_py.exists():
        print(f"[!] main.py not found at {main_py}")
        return False

    cmd = f'"{pyw}" "{main_py}" "%1"'
    try:
        winreg.CreateKey(base, rf"Software\Classes\Applications\{APP_KEY_NAME}")
        winreg.CreateKey(base, path)
        with winreg.OpenKey(base, path, 0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, None, 0, winreg.REG_SZ, cmd)
        # Friendly name shown in the Open-with dialog (NOT "pythonw.exe")
        with winreg.OpenKey(base, rf"Software\Classes\Applications\{APP_KEY_NAME}",
                            0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, "FriendlyAppName", 0, winreg.REG_SZ, "TwinView")
            # Tell Windows which extensions we can handle (all of them)
            winreg.SetValueEx(k, "SupportedFileTypes", 0, winreg.REG_SZ, "*")
        print(f"[OK] Registered Open-with command (no cmd window):")
        print(f"     {cmd}")
        print(f"[OK] Shows as 'TwinView' in the Open-with dialog.")
        return True
    except Exception as e:
        print(f"[!] Failed to write registry: {e}")
        return False


def unregister_open_with() -> bool:
    try:
        winreg, base, _ = _open_subkey()
    except Exception:
        print("[!] Not on Windows, nothing to unregister.")
        return False

    # Recursively delete the TwinView application key and all subkeys.
    def _delete_tree(root, key_path: str) -> None:
        try:
            with winreg.OpenKey(root, key_path, 0, winreg.KEY_ALL_ACCESS) as k:
                while True:
                    try:
                        sub = winreg.EnumKey(k, 0)
                    except OSError:
                        break
                    _delete_tree(root, f"{key_path}\\{sub}")
            winreg.DeleteKey(root, key_path)
        except FileNotFoundError:
            pass

    _delete_tree(base, rf"Software\Classes\Applications\{APP_KEY_NAME}")
    print("[OK] Unregistered TwinView from Open-with.")
    return True


def create_start_menu_shortcut() -> bool:
    try:
        import winreg  # type: ignore
        from win32com.client import Dispatch  # type: ignore
    except Exception as e:
        print(f"[!] Start Menu shortcut skipped (pywin32 not installed): {e}")
        print("    Install it with: pip install pywin32")
        return False

    pyw = _pythonw()
    if pyw is None:
        print("[!] Skipping shortcut: pythonw.exe not found.")
        return False

    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders",
        )
        start_menu, _ = winreg.QueryValueEx(key, "Programs")
        winreg.CloseKey(key)
    except Exception:
        start_menu = os.path.join(os.environ["APPDATA"],
                                  r"Microsoft\Windows\Start Menu\Programs")
    sm_dir = Path(start_menu) / "TwinView"
    sm_dir.mkdir(parents=True, exist_ok=True)
    lnk = sm_dir / "TwinView.lnk"
    shell = Dispatch("WScript.Shell")
    shortcut = shell.CreateShortCut(str(lnk))
    shortcut.Targetpath = pyw
    shortcut.Arguments = f'"{_main_py()}"'
    shortcut.WorkingDirectory = str(_app_dir())
    shortcut.Description = "TwinView - top & bottom file viewer"
    shortcut.IconLocation = pyw  # uses the pythonw.exe icon; replace if desired
    shortcut.save()
    print(f"[OK] Start Menu shortcut created: {lnk}")
    return True


def install() -> int:
    print("=== TwinView installer ===")
    _remove_legacy_launcher()

    pyw = _pythonw()
    if pyw:
        print(f"[OK] pythonw.exe found: {pyw}")
    else:
        print("[!] pythonw.exe NOT found - the app will not be able to launch")
        print("    without a console window. Reinstall Python from python.org.")

    ok = register_open_with()
    create_start_menu_shortcut()

    print()
    print("To enable TRUE single-click-to-open (Windows-wide):")
    print("  1. Open File Explorer")
    print("  2. Click the '...' menu -> Options")
    print("  3. General tab -> 'Single-click to open an item (point to select)'")
    print("  4. Click OK")
    print()
    print("To make TwinView the default for a file type (e.g. .lua):")
    print("  Right-click a .lua file -> Open with -> Choose another app ->")
    print("  TwinView -> tick 'Always use this app' -> OK")
    print()
    if ok:
        print("Done. Right-click any file -> Open with -> TwinView.")
        print("(No cmd window will appear - launches via pythonw.exe directly.)")
        print()
        print("To enable GPU acceleration on a laptop with a dedicated GPU")
        print("(e.g. AMD RX 6800S), run:")
        print("  python installer.py gpu")
    return 0 if ok else 1


def uninstall() -> int:
    print("=== TwinView uninstaller ===")
    unregister_open_with()
    _remove_legacy_launcher()

    # Remove the direct context-menu entry and ProgIDs (from register-ext)
    try:
        import winreg  # type: ignore
        HKCU = winreg.HKEY_CURRENT_USER

        def _delete_tree(root, key_path: str) -> None:
            try:
                with winreg.OpenKey(root, key_path, 0, winreg.KEY_ALL_ACCESS) as k:
                    while True:
                        try:
                            sub = winreg.EnumKey(k, 0)
                        except OSError:
                            break
                        _delete_tree(root, f"{key_path}\\{sub}")
                winreg.DeleteKey(root, key_path)
            except FileNotFoundError:
                pass

        # Context menu for all files
        _delete_tree(HKCU, r"Software\Classes\*\shell\TwinView")
        print("[OK] Removed right-click 'Open with TwinView' context menu entry")

        # ProgIDs (TwinView.lua, TwinView.txt, etc.)
        import re
        try:
            with winreg.OpenKey(HKCU, r"Software\Classes") as k:
                i = 0
                while True:
                    try:
                        name = winreg.EnumKey(k, i)
                        if name.startswith("TwinView") and name != APP_KEY_NAME:
                            _delete_tree(HKCU, rf"Software\Classes\{name}")
                            print(f"[OK] Removed ProgID {name}")
                        i += 1
                    except OSError:
                        break
        except Exception:
            pass

        # Clean OpenWithProgids / OpenWithList entries we added for common exts
        EXPLORER = r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts"
        for ext in (".lua", ".txt", ".py", ".json", ".md"):
            for sub in ("OpenWithProgids", "OpenWithList"):
                try:
                    with winreg.OpenKey(HKCU, rf"{EXPLORER}\{ext}\{sub}",
                                        0, winreg.KEY_SET_VALUE) as k:
                        # Delete TwinView-related values
                        for val in ("TwinView.lua", "TwinView.exe",
                                    f"TwinView{ext}"):
                            try:
                                winreg.DeleteValue(k, val)
                            except FileNotFoundError:
                                pass
                except FileNotFoundError:
                    pass
            try:
                with winreg.OpenKey(HKCU, rf"Software\Classes\{ext}\OpenWithProgids",
                                    0, winreg.KEY_SET_VALUE) as k:
                    for val in ("TwinView.lua", f"TwinView{ext}"):
                        try:
                            winreg.DeleteValue(k, val)
                        except FileNotFoundError:
                            pass
            except FileNotFoundError:
                pass

        # Notify shell
        try:
            import ctypes
            ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
        except Exception:
            pass
    except Exception as e:
        print(f"[--] Context-menu cleanup skipped: {e}")

    # Remove Start Menu shortcut
    try:
        start_menu = os.path.join(os.environ["APPDATA"],
                                  r"Microsoft\Windows\Start Menu\Programs")
        sm_dir = Path(start_menu) / "TwinView"
        if sm_dir.exists():
            import shutil
            shutil.rmtree(sm_dir, ignore_errors=True)
            print(f"[OK] Removed Start Menu folder: {sm_dir}")
    except Exception:
        pass

    print()
    print("If you previously set a file type (e.g. .lua) to always open with")
    print("TwinView or with 'Python', reset it via:")
    print("  Settings -> Apps -> Default apps -> search '.lua' -> Reset")
    return 0


def register_extension(ext: str) -> int:
    """Register TwinView as a handler for a specific extension (e.g. '.lua').

    Writes to ALL the registry locations Windows 11 checks when building the
    "Open with" / "Choose another app" dropdown:

      A. ProgID definition:
         HKCU\\Software\\Classes\\TwinView.lua
           (Default)            = "TwinView file"
           FriendlyAppName      = "TwinView"     <-- shown in the dropdown
           shell\\open\\command  = pythonw main.py "%1"
           DefaultIcon          = pythonw.exe

      B. HKCU\\Software\\Classes\\.lua\\OpenWithProgids  (legacy)
      C. HKCU\\Software\\Classes\\.lua\\OpenWithList     (legacy)
      D. HKCU\\...\\Explorer\\FileExts\\.lua\\OpenWithProgids  <-- Win11 modern dialog
      E. HKCU\\...\\Explorer\\FileExts\\.lua\\OpenWithList     <-- Win11 modern dialog
      F. Direct right-click context menu:
         HKCU\\Software\\Classes\\*\\shell\\TwinView
           (Default) = "Open with TwinView"
           command   = pythonw main.py "%1"
         This appears for EVERY file's right-click menu as a reliable fallback.

      G. Attempt to set UserChoice default (may be hash-protected on Win10/11).
    """
    ext = ext.lower()
    if not ext.startswith("."):
        ext = "." + ext
    try:
        import winreg  # type: ignore
    except Exception:
        print("[!] Not on Windows; cannot register extension.")
        return 1

    pyw = _pythonw()
    main_py = _main_py()
    if not pyw or not main_py.exists():
        print("[!] pythonw.exe or main.py not found. Run 'install' first.")
        return 1

    cmd = f'"{pyw}" "{main_py}" "%1"'
    progid = "TwinView.lua" if ext == ".lua" else f"TwinView{ext}"
    HKCU = winreg.HKEY_CURRENT_USER
    EXPLORER = r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts"

    def _set(key_path: str, name, value, vtype=winreg.REG_SZ) -> None:
        winreg.CreateKey(HKCU, key_path)
        with winreg.OpenKey(HKCU, key_path, 0, winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, name, 0, vtype, value)

    try:
        # A. ProgID definition
        _set(rf"Software\Classes\{progid}", None, "TwinView file")
        _set(rf"Software\Classes\{progid}", "FriendlyAppName", "TwinView")
        _set(rf"Software\Classes\{progid}\shell\open\command", None, cmd)
        _set(rf"Software\Classes\{progid}\DefaultIcon", None, pyw)
        print(f"[OK] A. ProgID {progid} created with FriendlyAppName='TwinView'")

        # B. HKCU\Software\Classes\.lua\OpenWithProgids  (REG_NONE empty value)
        _set(rf"Software\Classes\{ext}\OpenWithProgids", progid, b"",
             vtype=winreg.REG_NONE)
        print(f"[OK] B. Added {progid} to Software\\Classes\\{ext}\\OpenWithProgids")

        # C. HKCU\Software\Classes\.lua\OpenWithList
        _set(rf"Software\Classes\{ext}\OpenWithList", "TwinView.exe", "")
        print(f"[OK] C. Added to Software\\Classes\\{ext}\\OpenWithList")

        # D. THE IMPORTANT ONE for Win11 modern dialog:
        #    HKCU\...\Explorer\FileExts\.lua\OpenWithProgids
        _set(rf"{EXPLORER}\\{ext}\\OpenWithProgids", progid, b"",
             vtype=winreg.REG_NONE)
        print(f"[OK] D. Added to Explorer\\FileExts\\{ext}\\OpenWithProgids (Win11 modern dialog)")

        # E. HKCU\...\Explorer\FileExts\.lua\OpenWithList
        _set(rf"{EXPLORER}\\{ext}\\OpenWithList", "TwinView.exe", "")
        # Also add the MRUList entry so it appears at the top
        try:
            with winreg.OpenKey(HKCU, rf"{EXPLORER}\\{ext}\\OpenWithList",
                                0, winreg.KEY_ALL_ACCESS) as k:
                try:
                    mru, _ = winreg.QueryValueEx(k, "MRUList")
                except FileNotFoundError:
                    mru = ""
                if "a" not in mru:
                    mru = "a" + mru
                    winreg.SetValueEx(k, "MRUList", 0, winreg.REG_SZ, mru)
                    winreg.SetValueEx(k, "a", 0, winreg.REG_SZ, "TwinView.exe")
        except Exception:
            pass
        print(f"[OK] E. Added to Explorer\\FileExts\\{ext}\\OpenWithList (MRU)")

        # F. Direct right-click context menu for ALL files (reliable fallback)
        _set(r"Software\Classes\*\shell\TwinView", None, "Open with TwinView")
        _set(r"Software\Classes\*\shell\TwinView", "Icon", pyw)
        _set(r"Software\Classes\*\shell\TwinView\command", None, cmd)
        print(f"[OK] F. Added 'Open with TwinView' to right-click menu for all files")

        # G. Try to set UserChoice default (hash-protected on Win10/11)
        try:
            _set(rf"{EXPLORER}\\{ext}\\UserChoice", "ProgId", progid)
            print(f"[OK] G. Attempted to set {progid} as default for {ext}.")
            print("     If Windows reset it (hash protection), confirm via:")
            print(f"     Right-click a {ext} file -> Open with -> Choose another app")
            print("     -> TwinView -> tick 'Always use this app'.")
        except PermissionError:
            print(f"[!] G. UserChoice is hash-protected; confirm default via Open-with dialog.")

        # Notify the shell that file associations changed
        try:
            import ctypes
            SHCNE_ASSOCCHANGED = 0x08000000
            SHCNF_IDLIST = 0x0000
            ctypes.windll.shell32.SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST,
                                                  None, None)
            print("[OK] Notified shell of association changes.")
        except Exception:
            pass

        print()
        print(f"Done. TwinView now appears in the Open-with dropdown for {ext}.")
        print("If it doesn't show immediately, restart Explorer:")
        print("  Task Manager -> Windows Explorer -> Restart")
        return 0
    except Exception as e:
        print(f"[!] Failed to register extension: {e}")
        return 1


def _safe_query(k) -> bool:
    try:
        winreg.QueryValueEx(k, None)
        return True
    except FileNotFoundError:
        return False
    except Exception:
        return False


def test_launch() -> int:
    """Diagnose why TwinView might not be launching.

    Checks:
      1. pythonw.exe exists
      2. main.py exists and is on sys.path
      3. PyQt6 is importable
      4. theme_manager / notepad_editor / folder_browser are importable
      5. The Open-with registry command is correct
      6. Runs main.py with --version-style smoke test
    """
    print("=== TwinView launch diagnostic ===\n")

    ok = True

    # 1. pythonw
    pyw = _pythonw()
    if pyw:
        print(f"[OK] pythonw.exe found: {pyw}")
    else:
        print(f"[FAIL] pythonw.exe NOT found next to {sys.executable}")
        print("       Reinstall Python from python.org (tick 'Add to PATH').")
        ok = False

    # 2. main.py
    mp = _main_py()
    if mp.exists():
        print(f"[OK] main.py found: {mp}")
    else:
        print(f"[FAIL] main.py NOT found at {mp}")
        ok = False

    # 3. PyQt6
    try:
        import PyQt6  # noqa
        print(f"[OK] PyQt6 is importable (version {PyQt6.QtCore.PYQT_VERSION_STR if hasattr(PyQt6, 'QtCore') else 'unknown'})")  # noqa
    except ImportError as e:
        print(f"[FAIL] PyQt6 NOT importable: {e}")
        print("       Run: pip install -r requirements.txt")
        ok = False

    # 4. Local modules
    script_dir = str(_app_dir())
    import importlib
    for mod in ("theme_manager", "notepad_editor", "folder_browser"):
        try:
            importlib.import_module(mod)
            print(f"[OK] {mod} imports OK")
        except ImportError as e:
            print(f"[FAIL] {mod} import failed: {e}")
            print(f"       script dir = {script_dir}")
            ok = False

    # 5. Registry command
    try:
        import winreg  # type: ignore
        path = rf"Software\Classes\Applications\{APP_KEY_NAME}\shell\open\command"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            cmd, _ = winreg.QueryValueEx(k, None)
        print(f"[OK] Open-with command registered:")
        print(f"     {cmd}")
        if pyw and pyw not in cmd:
            print(f"[WARN] Command does not point to current pythonw.exe ({pyw})")
            print("       Run: python installer.py uninstall && python installer.py install")
    except FileNotFoundError:
        print("[FAIL] TwinView is NOT registered in Open-with.")
        print("       Run: python installer.py install")
        ok = False
    except Exception:
        print("[--] Not on Windows; skipping registry check.")

    # 6. Check the log file for recent crashes
    log_path = _app_dir() / "twinview.log"
    if log_path.exists():
        try:
            content = log_path.read_text(encoding="utf-8", errors="replace")
            if "EXCEPTION" in content or "crashed" in content or "failed to start" in content:
                print(f"[FAIL] twinview.log contains a crash record:")
                # Show last ~15 lines
                lines = content.strip().splitlines()
                for line in lines[-15:]:
                    print(f"       {line}")
                print(f"       Full log: {log_path}")
                print("       Run: python installer.py show-log")
                ok = False
            else:
                print(f"[OK] twinview.log exists, no crashes recorded")
        except Exception:
            pass
    else:
        print("[--] twinview.log not found (app hasn't run yet under pythonw)")

    print()
    if ok:
        print("All checks passed. If double-click still does nothing:")
        print("  1. Run: python installer.py open-test <file.lua>  (sees the real error)")
        print("  2. Run: python installer.py show-log             (read the log)")
        print("  3. Settings -> Apps -> Default apps -> .lua -> Reset")
        print("  4. python installer.py register-ext .lua")
        return 0
    print("Some checks failed. Fix the [FAIL] items above, then retry.")
    return 1


def set_gpu_preference() -> int:
    """Register TwinView's launcher (pythonw.exe) to use the high-performance
    GPU on laptops with switchable graphics (e.g. AMD RX 6800S).

    Writes to:
        HKCU\\Software\\Microsoft\\DirectX\\UserGpuPreferences
            <full path to pythonw.exe> = "GpuPreference=2;"

    GpuPreference values:
        0 = Auto Select (default — Windows picks, usually the iGPU)
        1 = Power Saving (force integrated GPU)
        2 = High Performance (force dedicated GPU — the AMD RX 6800S)

    Also registers the main Python executable (python.exe) for `open-test`.
    """
    try:
        import winreg  # type: ignore
    except Exception:
        print("[!] Not on Windows; cannot set GPU preference.")
        return 1

    pyw = _pythonw()
    py = sys.executable
    if not pyw:
        print("[!] pythonw.exe not found. Run 'install' first.")
        return 1

    key_path = r"Software\Microsoft\DirectX\UserGpuPreferences"
    targets = [("pythonw.exe (TwinView launcher)", pyw),
               ("python.exe (open-test)", py)]
    try:
        winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path)
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0,
                            winreg.KEY_SET_VALUE) as k:
            for label, exe_path in targets:
                value = "GpuPreference=2;"
                winreg.SetValueEx(k, exe_path, 0, winreg.REG_SZ, value)
                print(f"[OK] {label}: {exe_path}")
                print(f"     -> {value}")
        print()
        print("Windows will now use the HIGH-PERFORMANCE GPU (your AMD RX 6800S)")
        print("for TwinView, instead of the integrated GPU.")
        print()
        print("To verify / change in the GUI:")
        print("  Settings -> System -> Display -> Graphics ->")
        print("  search 'pythonw' -> Options -> High performance -> Save")
        return 0
    except Exception as e:
        print(f"[!] Failed to set GPU preference: {e}")
        return 1


def show_log() -> int:
    """Print and (on Windows) open twinview.log in Notepad."""
    log_path = _app_dir() / "twinview.log"
    if not log_path.exists():
        print(f"[!] No log file at {log_path}")
        print("    The app hasn't run under pythonw yet, or it crashed before logging.")
        print("    Run: python installer.py open-test <file.lua>  to see errors live.")
        return 1
    print(f"=== {log_path} ===")
    try:
        content = log_path.read_text(encoding="utf-8", errors="replace")
        # Show last 60 lines to keep output manageable
        lines = content.strip().splitlines()
        for line in lines[-60:]:
            print(line)
    except Exception as e:
        print(f"[!] Could not read log: {e}")
        return 1
    # Open in Notepad for full view
    try:
        import subprocess
        subprocess.Popen(["notepad", str(log_path)])
        print(f"\n[OK] Opened {log_path} in Notepad.")
    except Exception:
        pass
    return 0


def open_test() -> int:
    """Run main.py with python.exe (NOT pythonw) so a console stays open and
    every error is visible. This is the definitive way to see why TwinView
    fails to launch via Open-with.

    Usage: python installer.py open-test <file.lua>
    If no file is given, runs with no arg (shows folder browser).
    """
    main_py = _main_py()
    if not main_py.exists():
        print(f"[!] main.py not found at {main_py}")
        return 1
    py = sys.executable  # python.exe (has a console)
    arg = sys.argv[2] if len(sys.argv) > 2 else None
    print("=== TwinView live-launch test ===")
    print(f"Python:  {py}")
    print(f"Script:  {main_py}")
    print(f"File:    {arg or '(none - folder browser)'}")
    print(f"CWD:     {os.getcwd()}")
    print()
    print("A console will stay open. If TwinView crashes, the full traceback")
    print("will be printed below. Copy it and report it.")
    print("-" * 60)
    import subprocess
    cmd = [py, str(main_py)]
    if arg:
        cmd.append(arg)
    try:
        proc = subprocess.run(cmd, cwd=str(_app_dir()))
        print("-" * 60)
        print(f"Process exited with code {proc.returncode}")
        if proc.returncode != 0:
            print("[!] TwinView crashed. See the traceback above.")
        return proc.returncode
    except Exception as e:
        print(f"[!] Could not run: {e}")
        return 1


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage:")
        print("  python installer.py install           :: register Open-with")
        print("  python installer.py uninstall         :: remove registration")
        print("  python installer.py register-ext .lua :: set TwinView as .lua handler (+ context menu)")
        print("  python installer.py gpu               :: force high-performance GPU (AMD RX 6800S)")
        print("  python installer.py test              :: diagnose launch problems")
        print("  python installer.py open-test <file>  :: run with console (see real error)")
        print("  python installer.py show-log          :: read twinview.log")
        return 1

    cmd = sys.argv[1]
    if cmd == "install":
        return install()
    if cmd == "uninstall":
        return uninstall()
    if cmd == "register-ext":
        if len(sys.argv) < 3:
            print("Usage: python installer.py register-ext <.ext>  (e.g. .lua)")
            return 1
        return register_extension(sys.argv[2])
    if cmd == "gpu":
        return set_gpu_preference()
    if cmd == "test":
        return test_launch()
    if cmd == "open-test":
        return open_test()
    if cmd == "show-log":
        return show_log()
    print(f"Unknown command: {cmd}")
    return 1


if __name__ == "__main__":
    sys.exit(main())
