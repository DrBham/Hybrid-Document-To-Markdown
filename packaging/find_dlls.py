"""Runs in the packaged app before everything else, also before PyInstaller loads Qt: which DLLs Windows takes."""
import os
import sys

ours = {name.lower(): os.path.join(folder, name) for folder, _, names in os.walk(sys._MEIPASS) for name in names if name.lower().endswith(".dll")}

if ";" in sys._MEIPASS:  # Windows takes it for the end of the folder and finds nothing there: load the DLLs by their full names
    import _imp
    from importlib.machinery import ModuleSpec

    for _ in range(6):  # one that needs another loads in a later turn
        for path in ours.values():
            try:
                _imp.create_dynamic(ModuleSpec("dll", None, origin=path))
            except ImportError:  # always: a DLL is no module, but it stays loaded
                pass

# The app needs none of these DLLs of Windows, and to load one stops it: it ends, hangs, or waits 10 s for DirectPlay.
# shortcut: found by loading all 3,602 of Windows 11 26200, load only what the app asks for if another Windows adds more
harmful = ("chxreadingstringime.", "dpn", "edgeangle.")
beside = [name for name in map(str.lower, os.listdir(os.path.dirname(sys.executable)))
          if name.endswith((".dll", ".drv")) and not name.startswith(harmful)]
if beside:  # none is of this app, but Windows looks here first: load the right ones before something asks for them
    import ctypes

    for folder in {os.path.dirname(path) for path in ours.values()}:
        os.add_dll_directory(folder)
    for name in beside:
        try:  # LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR, _USER_DIRS and _SYSTEM32: everywhere except beside the program
            ctypes.WinDLL(ours.get(name, name), winmode=0xD00 if name in ours else 0x800)
        except OSError:
            pass
