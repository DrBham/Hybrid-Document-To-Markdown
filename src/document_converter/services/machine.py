"""What this computer can take: a conversion must not bring an old one to a halt."""
from functools import cache
import os
from pathlib import Path
from time import perf_counter

MIB = 1024 ** 2


def memory():
    """Installed and free memory in bytes."""
    if os.name != "nt":
        return 4096 * MIB, 2048 * MIB
    import ctypes

    class Status(ctypes.Structure):
        _fields_ = [("length", ctypes.c_uint32), ("load", ctypes.c_uint32), ("total", ctypes.c_uint64),
                    ("free", ctypes.c_uint64), ("page_total", ctypes.c_uint64), ("page_free", ctypes.c_uint64),
                    ("virtual_total", ctypes.c_uint64), ("virtual_free", ctypes.c_uint64), ("extended", ctypes.c_uint64)]

    status = Status(length=ctypes.sizeof(Status))
    if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
        return 4096 * MIB, 2048 * MIB
    return status.total, status.free


def worker_memory_limit():
    """Half of the installed memory, between 768 MB and 2 GB: 1 GB on a computer with 2 GB."""
    return min(2048 * MIB, max(768 * MIB, memory()[0] // 2))


def workers():
    """Files to convert side by side: a core or two and 700 MB of free memory for each."""
    return max(1, min((os.cpu_count() or 1) // 2, memory()[1] // (700 * MIB), 4))


def job(*, process_limit=0, end_together=False):
    """A Windows job object: caps the memory of each process in it, or ends them all with this process."""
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
    handle = kernel.CreateJobObjectW(None, None)  # never closed: Windows does that when this process ends
    info = Extended()
    # JOB_OBJECT_LIMIT_PROCESS_MEMORY and JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    info.basic.flags = (0x100 if process_limit else 0) | (0x2000 if end_together else 0)
    info.process_limit = process_limit
    if not handle or not kernel.SetInformationJobObject(handle, 9, ctypes.byref(info), ctypes.sizeof(info)):
        raise ctypes.WinError(ctypes.get_last_error())
    return handle


def put_in_job(handle, process):
    """Add a process, given by its handle, to a job; False when Windows refuses."""
    import ctypes
    from ctypes import wintypes
    assign = ctypes.WinDLL("kernel32").AssignProcessToJobObject
    assign.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
    return bool(assign(handle, process))


@cache
def _workers_job():
    return job(end_together=True)


def end_with_this_process(process):
    """Windows ends this child when the app ends, also when the Task Manager ends the app."""
    if os.name == "nt":
        put_in_job(_workers_job(), int(process._handle))


def is_running(pid):
    """Whether a process with this number exists."""
    if os.name != "nt":
        return True
    import ctypes
    from ctypes import wintypes
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    handle = kernel.OpenProcess(0x100000, False, pid)  # SYNCHRONIZE
    if not handle:
        return ctypes.get_last_error() != 87  # ERROR_INVALID_PARAMETER: no such process
    ended = kernel.WaitForSingleObject(handle, 0) == 0
    kernel.CloseHandle(handle)
    return not ended


def reachable(path):
    """The path in the form that Windows opens beyond 260 characters, whatever its settings are."""
    path = Path(os.path.abspath(path))
    text = str(path)
    if os.name != "nt" or len(text) < 240 or text.startswith("\\\\?\\"):
        return path
    return Path("\\\\?\\UNC\\" + text[2:] if text.startswith("\\\\") else "\\\\?\\" + text)


def only_one(name: str) -> bool:
    """Whether no other process has taken this name; Windows gives it back when this process ends."""
    if os.name != "nt":
        return True
    import ctypes

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
    kernel.CreateMutexW.restype = ctypes.c_void_p
    kernel.CreateMutexW(None, False, "Local\\" + name.replace("\\", "/")[-240:])  # never closed: it must stay taken
    return ctypes.get_last_error() != 183  # ERROR_ALREADY_EXISTS


@cache
def slowness():
    """How many times slower than a recent laptop this computer runs Python, from 1 to 10."""
    best = float("inf")
    for _ in range(3):
        start = perf_counter()
        sum(number * number for number in range(50_000))
        best = min(best, perf_counter() - start)
    return min(10.0, max(1.0, best / 0.003))
