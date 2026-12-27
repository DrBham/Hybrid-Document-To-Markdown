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

beside = [name for name in os.listdir(os.path.dirname(sys.executable)) if name.lower().endswith((".dll", ".drv"))]
if beside:  # none is of this app, but Windows looks here first: load the right ones before something asks for them
    import ctypes

    for folder in {os.path.dirname(path) for path in ours.values()}:
        os.add_dll_directory(folder)
    for name in beside:
        try:  # LOAD_LIBRARY_SEARCH_DLL_LOAD_DIR, _USER_DIRS and _SYSTEM32: everywhere except beside the program
            ctypes.WinDLL(ours.get(name.lower(), name), winmode=0xD00 if name.lower() in ours else 0x800)
        except OSError:
            pass
