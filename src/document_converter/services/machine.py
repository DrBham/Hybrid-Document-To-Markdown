"""What this computer can take: a conversion must not bring an old one to a halt."""
from functools import cache
import os
from pathlib import Path
from time import perf_counter

MEBIBYTE = 1024 ** 2
_MEMORY_PER_CONVERSION = 700 * MEBIBYTE
_MAX_PARALLEL_CONVERSIONS = 4
_SECONDS_ON_RECENT_LAPTOP = 0.003  # for the sum in slowness_factor()
# Constants of the Windows API
_JOB_OBJECT_LIMIT_PROCESS_MEMORY = 0x100
_JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000
_JOB_OBJECT_EXTENDED_LIMIT_INFORMATION = 9
_SYNCHRONIZE = 0x100000
_ERROR_INVALID_PARAMETER = 87
_ERROR_ALREADY_EXISTS = 183


def installed_and_free_memory():
    """Installed and free memory in bytes."""
    if os.name != "nt":
        return 4096 * MEBIBYTE, 2048 * MEBIBYTE
    import ctypes

    class MemoryStatus(ctypes.Structure):  # MEMORYSTATUSEX
        _fields_ = [("length", ctypes.c_uint32), ("load", ctypes.c_uint32), ("total", ctypes.c_uint64),
                    ("free", ctypes.c_uint64), ("page_total", ctypes.c_uint64), ("page_free", ctypes.c_uint64),
                    ("virtual_total", ctypes.c_uint64), ("virtual_free", ctypes.c_uint64),
                    ("extended", ctypes.c_uint64)]

    status = MemoryStatus(length=ctypes.sizeof(MemoryStatus))
    if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
        return 4096 * MEBIBYTE, 2048 * MEBIBYTE
    return status.total, status.free


def worker_memory_limit():
    """Half of the installed memory, between 768 MB and 2 GB: 1 GB on a computer with 2 GB."""
    return min(2048 * MEBIBYTE, max(768 * MEBIBYTE, installed_and_free_memory()[0] // 2))


def parallel_conversions():
    """How many files to convert side by side: each gets two processor threads and 700 MB of free memory."""
    _installed, free = installed_and_free_memory()
    return max(1, min((os.cpu_count() or 1) // 2, free // _MEMORY_PER_CONVERSION, _MAX_PARALLEL_CONVERSIONS))


def create_job_object(*, process_limit=0, end_together=False):
    """A Windows job object: caps the memory of each process in it, or ends them all with this process."""
    import ctypes
    from ctypes import wintypes

    class BasicLimits(ctypes.Structure):  # JOBOBJECT_BASIC_LIMIT_INFORMATION
        _fields_ = [("user_time", ctypes.c_int64), ("job_time", ctypes.c_int64),
                    ("flags", wintypes.DWORD), ("min_ws", ctypes.c_size_t), ("max_ws", ctypes.c_size_t),
                    ("processes", wintypes.DWORD), ("affinity", ctypes.c_size_t),
                    ("priority", wintypes.DWORD), ("scheduling", wintypes.DWORD)]

    class ExtendedLimits(ctypes.Structure):  # JOBOBJECT_EXTENDED_LIMIT_INFORMATION
        _fields_ = [("basic", BasicLimits), ("io", ctypes.c_uint64 * 6), ("process_limit", ctypes.c_size_t),
                    ("job_limit", ctypes.c_size_t), ("peak_process", ctypes.c_size_t),
                    ("peak_job", ctypes.c_size_t)]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateJobObjectW.restype = wintypes.HANDLE
    kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR]
    kernel.SetInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD]
    handle = kernel.CreateJobObjectW(None, None)  # never closed: Windows does that when this process ends
    limits = ExtendedLimits()
    limits.basic.flags = ((_JOB_OBJECT_LIMIT_PROCESS_MEMORY if process_limit else 0)
                          | (_JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE if end_together else 0))
    limits.process_limit = process_limit
    if not handle or not kernel.SetInformationJobObject(
            handle, _JOB_OBJECT_EXTENDED_LIMIT_INFORMATION, ctypes.byref(limits), ctypes.sizeof(limits)):
        raise ctypes.WinError(ctypes.get_last_error())
    return handle


def assign_to_job_object(handle, process):
    """Add a process, given by its handle, to a job; False when Windows refuses."""
    import ctypes
    from ctypes import wintypes
    assign = ctypes.WinDLL("kernel32").AssignProcessToJobObject
    assign.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
    return bool(assign(handle, process))


@cache
def _shared_worker_job():
    """The job of all worker processes of this app; Windows ends them when the app ends."""
    return create_job_object(end_together=True)


def end_with_this_process(process):
    """Windows ends this child when the app ends, also when the Task Manager ends the app."""
    if os.name == "nt":
        assign_to_job_object(_shared_worker_job(), int(process._handle))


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
    handle = kernel.OpenProcess(_SYNCHRONIZE, False, pid)
    if not handle:
        return ctypes.get_last_error() != _ERROR_INVALID_PARAMETER  # this error means that no such process exists
    ended = kernel.WaitForSingleObject(handle, 0) == 0
    kernel.CloseHandle(handle)
    return not ended


def long_path(path):
    """The path in the form that Windows opens beyond 260 characters, whatever its settings are."""
    path = Path(os.path.abspath(path))
    text = str(path)
    if os.name != "nt" or len(text) < 240 or text.startswith("\\\\?\\"):
        return path
    return Path("\\\\?\\UNC\\" + text[2:] if text.startswith("\\\\") else "\\\\?\\" + text)


def claim_single_instance(name: str) -> bool:
    """Whether no other process has taken this name; Windows gives it back when this process ends."""
    if os.name != "nt":
        return True
    import ctypes

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
    kernel.CreateMutexW.restype = ctypes.c_void_p
    # The handle is never closed: the name must stay taken.
    kernel.CreateMutexW(None, False, "Local\\" + name.replace("\\", "/")[-240:])
    return ctypes.get_last_error() != _ERROR_ALREADY_EXISTS


@cache
def slowness_factor():
    """How many times slower than a recent laptop this computer runs Python, from 1 to 10."""
    shortest_time = float("inf")
    for _ in range(3):
        start = perf_counter()
        sum(number * number for number in range(50_000))
        shortest_time = min(shortest_time, perf_counter() - start)
    return min(10.0, max(1.0, shortest_time / _SECONDS_ON_RECENT_LAPTOP))
