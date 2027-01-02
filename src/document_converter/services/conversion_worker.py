"""The program of a worker process: converts the files that the app names, one after the other.

It imports nothing of the window, has no access to the network, and writes only into the folder of each request.
See process_converter.py for the other side.
"""
from contextlib import suppress
import gc
from itertools import count
import json
import os
from pathlib import Path
import sys
import tempfile
from time import monotonic

from .network_guard import install_network_guard
from ..core import progress
from ..core.models import UnsupportedSource

DISK_FULL = "The disk is full. Free some space on the drive of your Windows user folder and convert again."
_NO_SPACE_LEFT = 28  # errno.ENOSPC
_MAX_IDLE_WORKER_BYTES = 300 * 1024 ** 2  # a larger worker ends, and the next file gets a fresh one


def cap_memory(limit_bytes):
    """Put this process in a Windows job object that caps its committed memory.

    The worker caps itself: a venv's python.exe is a launcher that spawns the
    real interpreter, which a job assigned from the parent could miss.
    """
    if os.name == "nt":
        from . import machine
        machine.assign_to_job_object(machine.create_job_object(process_limit=limit_bytes), -1)  # -1 is this process


def _read_size_and_time(source):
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
                                "drive, check the connection, or copy it to this computer and convert the "
                                "copy.") from exc
    return status.st_size, status.st_mtime_ns


def _error_message_for(exc, source):
    """What the user reads about a failure. The text of a parser's exception may quote the document: never use it."""
    if isinstance(exc, OSError) and exc.errno == _NO_SPACE_LEFT:
        return DISK_FULL
    if isinstance(exc, OSError) and not isinstance(exc, UnsupportedSource):
        try:
            _read_size_and_time(source)  # the drive may be gone since the start
        except UnsupportedSource as problem:
            return str(problem)
    if isinstance(exc, ImportError):
        return "A part of this app is missing. Extract the downloaded zip again, or reinstall the project requirements."
    if isinstance(exc, MemoryError):
        return ("This file needs more memory than the app may use on this computer. Split it into smaller files, or "
                "remove large pictures, and convert again.")
    if isinstance(exc, UnsupportedSource):  # its message never quotes the document
        return str(exc)
    return ("This file could not be converted. It may be damaged, or larger than the resource limits of the app: open "
            f"it in its own app, save a new copy and convert that. ({type(exc).__name__})")


def _committed_memory_bytes():
    """Memory this process holds, in bytes."""
    if os.name != "nt":
        return 0
    import ctypes
    from ctypes import wintypes

    class MemoryCounters(ctypes.Structure):  # PROCESS_MEMORY_COUNTERS_EX2
        _fields_ = [("size", wintypes.DWORD), ("faults", wintypes.DWORD),
                    *((name, ctypes.c_size_t) for name in ("peak_set", "set", "peak_paged", "paged", "peak_nonpaged",
                                                           "nonpaged", "committed", "peak_committed"))]

    counters = MemoryCounters(size=ctypes.sizeof(MemoryCounters))
    get_memory_info = ctypes.WinDLL("psapi").GetProcessMemoryInfo
    get_memory_info.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.DWORD]
    this_process = wintypes.HANDLE(-1)
    get_memory_info(this_process, ctypes.byref(counters), counters.size)
    return counters.committed


def run_worker(first_request):
    """Convert the request file ``first_request``, then every further one named on the standard input.

    "-" stands for a first request that is still to come; {"load": ".pdf"} prepares for it.
    """
    install_network_guard()
    if first_request != "-" and not convert_request(Path(first_request)):
        return
    with open(0, "rb", closefd=False) as requests:
        for line in requests:
            message = json.loads(line)
            if "load" in message:
                from ..core.router import preload_parser
                preload_parser(message["load"])
            elif not convert_request(Path(message["request"]), message.get("password")):
                return


_memory_is_capped = False


def _progress_writer(folder):
    """A function that writes each progress report into progress.txt, where the app reads it."""
    report_numbers, last_report, last_time = count(1), None, 0.0

    def write_progress(done, total):
        nonlocal last_report, last_time
        if last_report == (done, total) and monotonic() - last_time < 1:
            return  # it only says that the work goes on, and each report writes a file
        last_report, last_time = (done, total), monotonic()
        with suppress(OSError):  # a virus scanner may hold the file; the next report gets through
            (folder / "progress.txt").write_text(f"{done} {total} {next(report_numbers)} .", encoding="ascii")

    return write_progress


def _convert_to_file(source, request, password, markdown_file):
    """Convert ``source`` and write its Markdown; returns the format and the warnings for the answer."""
    from ..core.options import ConversionOptions
    from ..core.router import ConverterRouter
    size_and_time = _read_size_and_time(source)
    result = ConverterRouter(options=ConversionOptions(**request["options"]), password=password).convert(source)
    markdown_file.write_bytes(result.markdown.encode("utf-8"))
    warnings = list(result.warnings)
    with suppress(OSError):
        status = source.stat()
        if (status.st_size, status.st_mtime_ns) != size_and_time:
            warnings.append("This file was changed while it was converted. Convert it again to get its latest content.")
    return {"source_format": result.source_format, "warnings": warnings}


def convert_request(request_path, password=None):
    """Convert one file into the folder of its request; True when this process can take another one."""
    global _memory_is_capped
    folder = request_path.parent
    request = json.loads(request_path.read_text(encoding="utf-8"))
    if request.get("memory_limit_bytes") and not _memory_is_capped:
        cap_memory(request["memory_limit_bytes"])
        _memory_is_capped = True
    # Temporary files of the parsers stay inside the folder that the app deletes.
    tempfile.tempdir = str(folder)
    os.environ.update(TMP=str(folder), TEMP=str(folder), TMPDIR=str(folder))
    source, markdown_file = Path(request["source"]), folder / "document.md"
    parser_is_healthy = True
    progress.listen(_progress_writer(folder))
    try:
        answer = _convert_to_file(source, request, password, markdown_file)
    except Exception as exc:
        answer = {"error": _error_message_for(exc, source)}
        parser_is_healthy = isinstance(exc, UnsupportedSource)  # the parser refused the file, it did not break
        with suppress(OSError):  # half a document must not fill the disk that the answer needs
            markdown_file.unlink()
    finally:
        progress.listen(None)
    gc.collect()  # closes what a parser left open, or the app could not delete the folder
    # A process whose parser broke or that grew large makes room for a fresh one.
    answer["stays"] = (bool(request.get("stay")) and parser_is_healthy
                       and _committed_memory_bytes() < _MAX_IDLE_WORKER_BYTES)
    answer["final"] = parser_is_healthy  # another try would end the same way
    unfinished = folder / "response.part"
    unfinished.write_text(json.dumps(answer, ensure_ascii=False), encoding="utf-8")
    unfinished.replace(folder / "response.json")
    return answer["stays"]


if __name__ == "__main__":
    run_worker(sys.argv[1])
