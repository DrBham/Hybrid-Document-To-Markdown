"""What this computer can take: a conversion must not bring an old one to a halt."""
from functools import cache
import os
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


@cache
def slowness():
    """How many times slower than a recent laptop this computer runs Python, from 1 to 10."""
    best = float("inf")
    for _ in range(3):
        start = perf_counter()
        sum(number * number for number in range(50_000))
        best = min(best, perf_counter() - start)
    return min(10.0, max(1.0, best / 0.003))
