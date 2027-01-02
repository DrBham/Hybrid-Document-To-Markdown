"""Makes Windows load the DLLs of the app and no others of the same name.

Runs in the packaged app before everything else, also before PyInstaller loads Qt.
"""
import os
import sys

# Flags of LoadLibraryEx: the folder of the DLL itself, the folders added below, and System32.
SEARCH_DLL_LOAD_FOLDER, SEARCH_ADDED_FOLDERS, SEARCH_SYSTEM32 = 0x100, 0x400, 0x800

app_dlls = {name.lower(): os.path.join(folder, name) for folder, _, names in os.walk(sys._MEIPASS)
            for name in names if name.lower().endswith(".dll")}

# Windows takes a semicolon for the end of the folder and finds nothing there: load the DLLs by their full names.
if ";" in sys._MEIPASS:
    import _imp
    from importlib.machinery import ModuleSpec

    for _ in range(6):  # one that needs another loads in a later turn
        for path in app_dlls.values():
            try:
                _imp.create_dynamic(ModuleSpec("dll", None, origin=path))
            except ImportError:  # always: a DLL is no module, but it stays loaded
                pass

# The app needs none of these DLLs of Windows, and to load one stops it: it ends, hangs, or waits 10 s for DirectPlay.
# shortcut: found by loading all 3,602 of Windows 11 26200, load only what the app asks for if another Windows adds more
harmful_dlls = ("chxreadingstringime.", "dpn", "edgeangle.")
dlls_beside_program = [name for name in map(str.lower, os.listdir(os.path.dirname(sys.executable)))
                       if name.endswith((".dll", ".drv")) and not name.startswith(harmful_dlls)]
# None of them is of this app, but Windows looks beside the program first: load the right ones before something asks.
if dlls_beside_program:
    import ctypes

    for folder in {os.path.dirname(path) for path in app_dlls.values()}:
        os.add_dll_directory(folder)
    for name in dlls_beside_program:
        try:
            if name in app_dlls:
                ctypes.WinDLL(app_dlls[name],
                              winmode=SEARCH_DLL_LOAD_FOLDER | SEARCH_ADDED_FOLDERS | SEARCH_SYSTEM32)
            else:
                ctypes.WinDLL(name, winmode=SEARCH_SYSTEM32)
        except OSError:
            pass
