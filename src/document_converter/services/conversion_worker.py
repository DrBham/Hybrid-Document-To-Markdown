"""Private child entry point; no GUI imports, networking, or final export writes."""
from itertools import count
import json
import os
from pathlib import Path
import sys

from .offline import install_network_guard
from ..core import progress
from ..core.models import UnsupportedSource


def cap_memory(limit_bytes):
    """Put this process in a Windows job object that caps its committed memory.

    The worker caps itself: a venv's python.exe is a launcher that spawns the
    real interpreter, which a job assigned from the parent could miss.
    """
    if os.name != "nt":
        return
    import ctypes
    from ctypes import wintypes

    class Basic(ctypes.Structure):
        _fields_ = [("user_time", ctypes.c_int64), ("job_time", ctypes.c_int64),
                    ("flags", wintypes.DWORD), ("min_ws", ctypes.c_size_t), ("max_ws", ctypes.c_size_t),
                    ("processes", wintypes.DWORD), ("affinity", ctypes.c_size_t),
                    ("priority", wintypes.DWORD), ("scheduling", wintypes.DWORD)]

    class Extended(ctypes.Structure):
        _fields_ = [("basic", Basic), ("io", ctypes.c_uint64 * 6), ("process_limit", ctypes.c_size_t),
                    ("job_limit", ctypes.c_size_t), ("peak_process", ctypes.c_size_t),
                    ("peak_job", ctypes.c_size_t)]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateJobObjectW.restype = wintypes.HANDLE
    kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR]
    kernel.SetInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD]
    kernel.GetCurrentProcess.restype = wintypes.HANDLE
    kernel.AssignProcessToJobObject.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
    job = kernel.CreateJobObjectW(None, None)  # kept open for the life of the worker
    info = Extended()
    info.basic.flags = 0x100  # JOB_OBJECT_LIMIT_PROCESS_MEMORY
    info.process_limit = limit_bytes
    if not (job and kernel.SetInformationJobObject(job, 9, ctypes.byref(info), ctypes.sizeof(info))
            and kernel.AssignProcessToJobObject(job, kernel.GetCurrentProcess())):
        raise ctypes.WinError(ctypes.get_last_error())


def main(request_path):
    install_network_guard()
    request_path = Path(request_path)
    root = request_path.parent
    request = json.loads(request_path.read_text(encoding="utf-8"))
    if request.get("memory_limit_bytes"):
        cap_memory(request["memory_limit_bytes"])
    steps = count(1)
    progress.listen(lambda done, total: (root / "progress.txt").write_text(f"{done} {total} {next(steps)} .", encoding="ascii"))
    try:
        from ..core.options import ConversionOptions
        from ..core.router import ConverterRouter
        result = ConverterRouter(options=ConversionOptions(**request["options"])).convert(Path(request["source"]))
        (root / "document.md").write_bytes(result.markdown.encode("utf-8"))
        metadata = {"source_format": result.source_format, "warnings": result.warnings}
    except Exception as exc:
        # Parser exception strings may contain source text. Keep diagnostics generic.
        if isinstance(exc, ImportError):
            message = "Required parser dependency is unavailable; reinstall the project requirements."
        elif isinstance(exc, MemoryError):
            message = "Conversion needed more memory than the worker is allowed; the file is too large or too complex."
        elif isinstance(exc, UnsupportedSource):  # its message never quotes the document
            message = str(exc)
        else:
            message = "Conversion failed; check file integrity, encoding, and configured resource limits."
        metadata = {"error": f"{type(exc).__name__}: {message}"}
    finally:
        progress.listen(None)
    (root / "response.json").write_text(json.dumps(metadata, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main(sys.argv[1])
