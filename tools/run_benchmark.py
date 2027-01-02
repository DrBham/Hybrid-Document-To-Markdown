"""Convert made-up documents of ten formats, check their content, measure time and memory; exit code 1 on failure."""
import argparse
import ctypes
import json
import os
from pathlib import Path
import platform
import statistics
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "src"), str(ROOT)]

from tools.benchmark_files import FORMATS, build, check

_SECONDS_FOR_ONE_CASE = 120
CASES = (*FORMATS, "stress-txt", "stress-csv", "stress-xlsx", "stress-pdf")


def peak_memory():
    """The most memory that this process has used, in bytes."""
    if os.name != "nt":
        import resource
        return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss * (1 if sys.platform == "darwin" else 1024)
    from ctypes import wintypes
    class Counters(ctypes.Structure):
        _fields_ = [("cb", wintypes.DWORD), ("faults", wintypes.DWORD)] + [
            (name, ctypes.c_size_t) for name in ("peak", "working", "peak_pool", "pool", "peak_nonpool", "nonpool",
                                                 "pagefile", "peak_pagefile")]
    counters = Counters()
    counters.cb = ctypes.sizeof(counters)
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.GetCurrentProcess.restype = wintypes.HANDLE
    psapi = ctypes.WinDLL("psapi", use_last_error=True)
    psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(Counters), wintypes.DWORD]
    if not psapi.GetProcessMemoryInfo(kernel.GetCurrentProcess(), ctypes.byref(counters), counters.cb):
        raise ctypes.WinError(ctypes.get_last_error())
    return counters.peak


def evaluate(case):
    """Convert the document of one case in this process and report on it."""
    from document_converter.services.network_guard import install_network_guard
    attempts = install_network_guard()
    from document_converter.core.router import ConverterRouter
    with TemporaryDirectory(prefix="hybrid-benchmark-") as folder:
        root = Path(folder)
        source, options, expected = build(root, case)
        start = perf_counter()
        result = ConverterRouter(options=options).convert(source)
        seconds = perf_counter() - start
        checks = check(result, expected, root)
        # urllib3 probes IPv6 availability by binding ::1 during import. The
        # guard denies that too, but it is not an outbound request or DNS lookup.
        outbound_attempts = [event for event in attempts if event != "socket.bind"]
        checks["no_outbound_python_network_attempts"] = not outbound_attempts
        return {"case": case, "checks": checks, "seconds": round(seconds, 6),
                "input_bytes": source.stat().st_size, "output_bytes": len(result.markdown.encode("utf-8")),
                "process_peak_bytes": peak_memory(), "warning_count": len(result.warnings),
                "blocked_local_bind_probes": attempts.count("socket.bind")}


def evaluate_in_new_process(case):
    """Report on one case from a process of its own, so that no case uses memory or imports of another."""
    try:
        completed = subprocess.run([sys.executable, __file__, "--case", case],
                                   capture_output=True, text=True, timeout=_SECONDS_FOR_ONE_CASE)
        row = json.loads(completed.stdout)
        row["checks"]["child_exit_success"] = completed.returncode == 0
        return row
    except (subprocess.TimeoutExpired, json.JSONDecodeError):
        return {"case": case, "checks": {"child_completed_with_report": False}}


def summarize(rows):
    """The middle time and the highest memory of every case."""
    summaries = []
    for case in CASES:
        measured = [row for row in rows if row["case"] == case and "seconds" in row]
        if measured:
            summaries.append({"case": case, "runs": len(measured),
                              "median_seconds": round(statistics.median(row["seconds"] for row in measured), 6),
                              "max_peak_bytes": max(row["process_peak_bytes"] for row in measured)})
    return summaries


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--case", choices=CASES)
    parser.add_argument("--repeat", type=int, default=1)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    if args.repeat < 1:
        parser.error("--repeat must be positive")
    if args.case:
        row = evaluate(args.case)
        print(json.dumps(row))
        return 0 if all(row["checks"].values()) else 1
    rows = [{**evaluate_in_new_process(case), "run": run} for case in CASES for run in range(1, args.repeat + 1)]
    report = {"python": platform.python_version(), "platform": platform.platform(),
              "method": "Independent generated sources; checked-in semantic goldens; fresh process per case/run. "
                        "Timing excludes fixture generation, includes router/import/conversion. Peak includes "
                        "generation, conversion and picture checks. Python socket guard is not an OS sandbox. No "
                        "general accuracy percentage.",
              "passed": all(all(row["checks"].values()) for row in rows),
              "results": rows, "summary": summarize(rows)}
    output = json.dumps(report, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(output + "\n", encoding="utf-8")
    print(output)
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
