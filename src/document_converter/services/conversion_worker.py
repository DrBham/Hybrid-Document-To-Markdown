"""Private child entry point; no GUI imports, networking, or final export writes."""
from contextlib import suppress
import gc
from itertools import count
import json
import os
from pathlib import Path
import sys
import tempfile
from time import monotonic

from .offline import install_network_guard
from ..core import progress
from ..core.models import UnsupportedSource

DISK_FULL = "The disk is full. Free some space on the drive of your Windows user folder and convert again."


def cap_memory(limit_bytes):
    """Put this process in a Windows job object that caps its committed memory.

    The worker caps itself: a venv's python.exe is a launcher that spawns the
    real interpreter, which a job assigned from the parent could miss.
    """
    if os.name == "nt":
        from . import machine
        machine.put_in_job(machine.job(process_limit=limit_bytes), -1)  # -1 is this process


def _state(source):
    """Size and time of the source; when it cannot be read, what the user can do about it."""
    try:
        with open(source, "rb") as file:
            file.read(1)  # a file that is only in the cloud comes now, or fails now
            status = os.fstat(file.fileno())
    except FileNotFoundError as exc:
        raise UnsupportedSource("This file is not there any more: it was moved, renamed or deleted, or its drive is "
                                "not connected. Add it again.") from exc
    except PermissionError as exc:
        raise UnsupportedSource("This file cannot be opened. Close it in the program that uses it, check that you are "
                                "allowed to read it, and convert again.") from exc
    except OSError as exc:
        raise UnsupportedSource("Windows could not read this file. If it is in OneDrive, on a network or on a USB "
                                "drive, check the connection, or copy it to this computer and convert the copy.") from exc
    return status.st_size, status.st_mtime_ns


def _explain(exc, source):
    """What the user reads about a failure. The text of a parser's exception may quote the document: never use it."""
    if isinstance(exc, OSError) and exc.errno == 28:  # ENOSPC
        return DISK_FULL
    if isinstance(exc, OSError) and not isinstance(exc, UnsupportedSource):
        try:
            _state(source)  # the drive may be gone since the start
        except UnsupportedSource as problem:
            return str(problem)
    if isinstance(exc, ImportError):
        return "A part of this app is missing. Extract the downloaded zip again, or reinstall the project requirements."
    if isinstance(exc, MemoryError):
        return ("This file needs more memory than the app may use on this computer. Split it into smaller files, or "
                "remove large pictures, and convert again.")
    if isinstance(exc, UnsupportedSource):  # its message never quotes the document
        return str(exc)
    return ("This file could not be converted. It may be damaged, or larger than the resource limits of the app: open it "
            f"in its own app, save a new copy and convert that. ({type(exc).__name__})")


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
    password = request.pop("password", None)
    if password:
        request_path.unlink()  # it is on the disk no longer than it takes to read it
    if request.get("memory_limit_bytes") and not _capped:
        cap_memory(request["memory_limit_bytes"])
        _capped = True
    # Temporary files of the parsers stay inside the folder that the parent removes.
    tempfile.tempdir = str(root)
    os.environ.update(TMP=str(root), TEMP=str(root), TMPDIR=str(root))
    steps, latest = count(1), [None, 0.0]

    def tell(done, total):
        if latest[0] == (done, total) and monotonic() - latest[1] < 1:
            return  # only a sign of life, and each one costs a file
        latest[:] = (done, total), monotonic()
        with suppress(OSError):  # a virus scanner may hold the file; the next report gets through
            (root / "progress.txt").write_text(f"{done} {total} {next(steps)} .", encoding="ascii")

    progress.listen(tell)
    source, healthy = Path(request["source"]), True
    try:
        from ..core.options import ConversionOptions
        from ..core.router import ConverterRouter
        before = _state(source)
        result = ConverterRouter(options=ConversionOptions(**request["options"]), password=password).convert(source)
        (root / "document.md").write_bytes(result.markdown.encode("utf-8"))
        metadata = {"source_format": result.source_format, "warnings": list(result.warnings)}
        with suppress(OSError):
            if (after := source.stat()) and (after.st_size, after.st_mtime_ns) != before:
                metadata["warnings"].append("This file was changed while it was converted. Convert it again to get "
                                            "its latest content.")
    except Exception as exc:
        metadata, healthy = {"error": _explain(exc, source)}, isinstance(exc, UnsupportedSource)
        with suppress(OSError):  # half a document must not fill the disk that the answer needs
            (root / "document.md").unlink()
    finally:
        progress.listen(None)
    result = None
    gc.collect()  # closes what a parser left open, or the parent could not remove the folder
    # A process whose parser broke or that grew large makes room for a fresh one.
    metadata["stays"] = bool(request.get("stay")) and healthy and _committed_memory() < 300 * 1024 ** 2
    metadata["final"] = healthy  # another try would end the same way
    unfinished = root / "response.part"
    unfinished.write_text(json.dumps(metadata, ensure_ascii=False), encoding="utf-8")
    unfinished.replace(root / "response.json")
    return metadata["stays"]


if __name__ == "__main__":
    main(sys.argv[1])
