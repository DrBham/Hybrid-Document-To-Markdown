"""Run ONNX models with onnxruntime.dll alone: its Python package needs NumPy and is as large again."""
from __future__ import annotations

import ctypes
from ctypes import POINTER, byref, c_char_p, c_int, c_int64, c_size_t, c_void_p, c_wchar_p
from functools import lru_cache
from importlib.util import find_spec
import math
from pathlib import Path
import sys

_VERSION = 17  # of the function table; ONNX Runtime keeps the old ones
# Places in the table OrtApi of onnxruntime_c_api.h, with the arguments after the ones named there.
_ERROR_TEXT, _FREE_ENVIRONMENT, _FREE_ERROR, _FREE_MEMORY, _FREE_SESSION, _FREE_VALUE, _FREE_SHAPE, _FREE_OPTIONS = 2, 92, 93, 94, 95, 96, 99, 100
_CALLS = {
    "CreateEnv": (3, c_int, c_char_p, c_void_p),
    "CreateSession": (7, c_void_p, c_wchar_p, c_void_p, c_void_p),
    "Run": (9, c_void_p, c_void_p, c_void_p, c_void_p, c_size_t, c_void_p, c_size_t, c_void_p),
    "CreateSessionOptions": (10, c_void_p),
    "DisableCpuMemArena": (19, c_void_p),
    "SetSessionLogSeverityLevel": (22, c_void_p, c_int),
    "SetIntraOpNumThreads": (24, c_void_p, c_int),
    "SetInterOpNumThreads": (25, c_void_p, c_int),
    "CreateTensorWithDataAsOrtValue": (49, c_void_p, c_void_p, c_size_t, c_void_p, c_size_t, c_int, c_void_p),
    "GetTensorMutableData": (51, c_void_p, c_void_p),
    "GetDimensionsCount": (61, c_void_p, c_void_p),
    "GetDimensions": (62, c_void_p, c_void_p, c_size_t),
    "GetTensorTypeAndShape": (65, c_void_p, c_void_p),
    "CreateCpuMemoryInfo": (69, c_int, c_int, c_void_p),
    "AddSessionConfigEntry": (130, c_void_p, c_char_p, c_char_p),
}
_BYTE = 2  # ONNX_TENSOR_ELEMENT_DATA_TYPE_UINT8


class ModelError(Exception):
    """ONNX Runtime is missing, will not run here, or has no memory left."""


@lru_cache(maxsize=1)
def _runtime():
    """The functions of the library, its environment and its description of plain memory."""
    kernel = ctypes.WinDLL("kernel32")
    # Before Windows 10 2004 the system cannot tell, and says no.
    if sys.getwindowsversion().build >= 19041 and not kernel.IsProcessorFeaturePresent(37):  # PF_SSE4_1_INSTRUCTIONS_AVAILABLE
        raise ModelError("the processor of this computer is too old for it")
    if hasattr(sys, "_MEIPASS"):
        folder = Path(sys._MEIPASS) / "PySide6"  # tools/build_release.py puts it there
    else:
        package = find_spec("onnxruntime")
        if package is None:
            raise ModelError("onnxruntime.dll is missing")
        folder = Path(package.origin).parent / "capi"
    try:
        library = ctypes.WinDLL(str(folder / "onnxruntime.dll"))
    except OSError as exc:
        raise ModelError("onnxruntime.dll is missing or will not load") from exc
    library.OrtGetApiBase.restype = POINTER(c_void_p)
    table = ctypes.WINFUNCTYPE(c_void_p, ctypes.c_uint32)(library.OrtGetApiBase()[0])(_VERSION)
    if not table:
        raise ModelError("onnxruntime.dll has another version")
    places = ctypes.cast(table, POINTER(c_void_p))
    error_text = ctypes.WINFUNCTYPE(c_char_p, c_void_p)(places[_ERROR_TEXT])

    def free(place):
        return ctypes.WINFUNCTYPE(None, c_void_p)(places[place])

    free_error = free(_FREE_ERROR)

    def check(status, _function, _arguments):
        if status:
            text = (error_text(status) or b"").decode("utf-8", "replace")
            free_error(status)
            raise ModelError(text)

    api = {}
    for name, (place, *arguments) in _CALLS.items():
        api[name] = ctypes.WINFUNCTYPE(c_void_p, *arguments)(places[place])
        api[name].errcheck = check
    api.update(free_value=free(_FREE_VALUE), free_shape=free(_FREE_SHAPE), free_options=free(_FREE_OPTIONS))
    environment, memory = c_void_p(), c_void_p()
    api["CreateEnv"](3, b"ocr", byref(environment))
    api["CreateCpuMemoryInfo"](0, 0, byref(memory))
    return api, environment, memory, library


class OnnxModel:
    """A model that takes one picture as bytes; it stays loaded until the process ends."""

    def __init__(self, path, threads, outputs):
        """`outputs` holds the name and the ctypes type of every output."""
        api, environment, self._memory, _library = _runtime()
        self._api, self._types = api, [kind for _name, kind in outputs]
        self._names = (c_char_p * len(outputs))(*(name for name, _kind in outputs))
        options, self._session = c_void_p(), c_void_p()
        api["CreateSessionOptions"](byref(options))
        try:
            api["SetIntraOpNumThreads"](options, threads)
            api["SetInterOpNumThreads"](options, 1)
            api["DisableCpuMemArena"](options)
            api["SetSessionLogSeverityLevel"](options, 4)
            api["AddSessionConfigEntry"](options, b"session.intra_op.allow_spinning", b"0")
            api["AddSessionConfigEntry"](options, b"session.set_denormal_as_zero", b"1")  # ten times faster on white paper
            api["CreateSession"](environment, str(path), options, byref(self._session))
        finally:
            api["free_options"](options)

    def run(self, pixels, width, height):
        """The outputs for a picture of blue, green and red bytes, each as (values, last dimension)."""
        api, value = self._api, c_void_p()
        results = (c_void_p * len(self._types))()
        shape = (c_int64 * 4)(1, height, width, 3)
        if len(pixels) != 3 * width * height:
            raise ValueError("picture and size do not fit")
        api["CreateTensorWithDataAsOrtValue"](self._memory, pixels, len(pixels), shape, 4, _BYTE, byref(value))
        try:
            api["Run"](self._session, None, (c_char_p * 1)(b"picture"), byref(value), 1, self._names, len(results), results)
            return [self._values(c_void_p(result), kind) for result, kind in zip(results, self._types)]
        finally:
            for result in (value, *map(c_void_p, results)):
                if result:
                    api["free_value"](result)

    def _values(self, result, kind):
        api, shape, count, data = self._api, c_void_p(), c_size_t(), c_void_p()
        api["GetTensorTypeAndShape"](result, byref(shape))
        try:
            api["GetDimensionsCount"](shape, byref(count))
            sizes = (c_int64 * count.value)()
            api["GetDimensions"](shape, sizes, count)
        finally:
            api["free_shape"](shape)
        api["GetTensorMutableData"](result, byref(data))
        total = math.prod(sizes)
        values = ctypes.string_at(data, total) if kind is ctypes.c_uint8 else (kind * total).from_address(data.value)[:]
        return values, sizes[-1] if count.value else 1
