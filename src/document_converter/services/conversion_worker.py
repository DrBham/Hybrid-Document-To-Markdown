"""Private child entry point; no GUI imports, networking, or final export writes."""
import gc
from itertools import count
import json
import os
from pathlib import Path
import sys
import tempfile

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


def _committed_memory():
    """Memory this process holds, in bytes."""
    if os.name != "nt":
        return 0
    import ctypes
    from ctypes import wintypes

    class Counters(ctypes.Structure):
        _fields_ = [("size", wintypes.DWORD), ("faults", wintypes.DWORD),
                    *((name, ctypes.c_size_t) for name in ("peak_set", "set", "peak_paged", "paged", "peak_nonpaged",
                                                           "nonpaged", "committed", "peak_committed"))]

    counters = Counters(size=ctypes.sizeof(Counters))
    read = ctypes.WinDLL("psapi").GetProcessMemoryInfo
    read.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD]
    read(wintypes.HANDLE(-1), ctypes.byref(counters), counters.size)
    return counters.committed


def main(first):
    """Convert the request file ``first``, then every further one named on the standard input.

    "-" stands for a first request that is still to come; {"load": ".pdf"} prepares for it.
    """
    install_network_guard()
    if first != "-" and not convert(Path(first)):
        return
    with open(0, "rb", closefd=False) as requests:
        for line in requests:
            message = json.loads(line)
            if "load" in message:
                from ..core.router import load
                load(message["load"])
            elif not convert(Path(message["request"])):
                return


_capped = False


def convert(request_path):
    """Convert one file into the folder of its request; True when this process can take another one."""
    global _capped
    root = request_path.parent
    request = json.loads(request_path.read_text(encoding="utf-8"))
    if request.get("memory_limit_bytes") and not _capped:
        cap_memory(request["memory_limit_bytes"])
        _capped = True
    # Temporary files of the parsers stay inside the folder that the parent removes.
    tempfile.tempdir = str(root)
    os.environ.update(TMP=str(root), TEMP=str(root), TMPDIR=str(root))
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
    result = None
    gc.collect()  # closes what a parser left open, or the parent could not remove the folder
    # A process that failed or grew large makes room for a fresh one.
    metadata["stays"] = bool(request.get("stay")) and "error" not in metadata and _committed_memory() < 300 * 1024 ** 2
    unfinished = root / "response.part"
    unfinished.write_text(json.dumps(metadata, ensure_ascii=False), encoding="utf-8")
    unfinished.replace(root / "response.json")
    return metadata["stays"]


if __name__ == "__main__":
    main(sys.argv[1])
