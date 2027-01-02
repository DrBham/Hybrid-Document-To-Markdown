"""Run ONNX models with onnxruntime.dll alone: its Python package needs NumPy and is as large again.

The library is called with ctypes through its C interface, a table of functions. ocr.py uses OnnxModel for the two
models that find and read text.
"""
from __future__ import annotations

import ctypes
from ctypes import POINTER, byref, c_char_p, c_int, c_int64, c_size_t, c_void_p, c_wchar_p
from functools import lru_cache
from importlib.util import find_spec
import math
from pathlib import Path
import sys

_API_VERSION = 17  # of the function table; ONNX Runtime keeps the old ones
# Indexes in the table OrtApi of onnxruntime_c_api.h. These functions return no status:
_GET_ERROR_MESSAGE = 2
_RELEASE_STATUS = 93
_RELEASE_VALUE = 96
_RELEASE_SHAPE = 99
_RELEASE_SESSION_OPTIONS = 100
# {name: (index, types of the arguments)} of the functions that return a status, which is 0 for success.
_API_FUNCTIONS = {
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
_TENSOR_TYPE_UINT8 = 2  # ONNX_TENSOR_ELEMENT_DATA_TYPE_UINT8
_LOG_ERRORS, _LOG_FATAL_ONLY = 3, 4  # OrtLoggingLevel
_DEVICE_ALLOCATOR, _MEMORY_TYPE_DEFAULT = 0, 0  # OrtAllocatorType, OrtMemType
_PROCESSOR_HAS_SSE4_1 = 37  # PF_SSE4_1_INSTRUCTIONS_AVAILABLE
_WINDOWS_10_2004 = 19041  # build number


class ModelError(Exception):
    """ONNX Runtime is missing, will not run here, or has no memory left."""


@lru_cache(maxsize=1)
def _load_runtime():
    """({name: function}, environment, description of plain memory, library).

    The library is in the result only to keep it loaded.
    """
    kernel = ctypes.WinDLL("kernel32")
    # Before Windows 10 2004 the system cannot tell, and says no.
    can_tell = sys.getwindowsversion().build >= _WINDOWS_10_2004
    if can_tell and not kernel.IsProcessorFeaturePresent(_PROCESSOR_HAS_SSE4_1):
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
    except OSError as error:
        raise ModelError("onnxruntime.dll is missing or will not load") from error
    library.OrtGetApiBase.restype = POINTER(c_void_p)
    table = ctypes.WINFUNCTYPE(c_void_p, ctypes.c_uint32)(library.OrtGetApiBase()[0])(_API_VERSION)
    if not table:
        raise ModelError("onnxruntime.dll has another version")
    addresses = ctypes.cast(table, POINTER(c_void_p))
    get_error_message = ctypes.WINFUNCTYPE(c_char_p, c_void_p)(addresses[_GET_ERROR_MESSAGE])

    def release_function(index):
        return ctypes.WINFUNCTYPE(None, c_void_p)(addresses[index])

    release_status = release_function(_RELEASE_STATUS)

    def raise_on_error(status, _function, _arguments):
        if status:
            text = (get_error_message(status) or b"").decode("utf-8", "replace")
            release_status(status)
            raise ModelError(text)

    api = {}
    for name, (index, *argument_types) in _API_FUNCTIONS.items():
        api[name] = ctypes.WINFUNCTYPE(c_void_p, *argument_types)(addresses[index])
        api[name].errcheck = raise_on_error
    api["ReleaseValue"] = release_function(_RELEASE_VALUE)
    api["ReleaseTensorTypeAndShapeInfo"] = release_function(_RELEASE_SHAPE)
    api["ReleaseSessionOptions"] = release_function(_RELEASE_SESSION_OPTIONS)
    environment, memory = c_void_p(), c_void_p()
    api["CreateEnv"](_LOG_ERRORS, b"ocr", byref(environment))
    api["CreateCpuMemoryInfo"](_DEVICE_ALLOCATOR, _MEMORY_TYPE_DEFAULT, byref(memory))
    return api, environment, memory, library


class OnnxModel:
    """A model that takes one picture as bytes; it stays loaded until the process ends."""

    def __init__(self, path, threads, outputs):
        """``outputs`` holds the name and the ctypes type of every output."""
        api, environment, self._memory, _library = _load_runtime()
        self._api = api
        self._output_types = [output_type for _name, output_type in outputs]
        self._output_names = (c_char_p * len(outputs))(*(name for name, _output_type in outputs))
        options, self._session = c_void_p(), c_void_p()
        api["CreateSessionOptions"](byref(options))
        try:
            api["SetIntraOpNumThreads"](options, threads)
            api["SetInterOpNumThreads"](options, 1)
            api["DisableCpuMemArena"](options)
            api["SetSessionLogSeverityLevel"](options, _LOG_FATAL_ONLY)
            api["AddSessionConfigEntry"](options, b"session.intra_op.allow_spinning", b"0")
            # Ten times faster on white paper:
            api["AddSessionConfigEntry"](options, b"session.set_denormal_as_zero", b"1")
            api["CreateSession"](environment, str(path), options, byref(self._session))
        finally:
            api["ReleaseSessionOptions"](options)

    def run(self, pixels, width, height):
        """The outputs for a picture of blue, green and red bytes, each as (values, last dimension)."""
        api, picture = self._api, c_void_p()
        results = (c_void_p * len(self._output_types))()
        shape = (c_int64 * 4)(1, height, width, 3)
        if len(pixels) != 3 * width * height:
            raise ValueError("picture and size do not fit")
        api["CreateTensorWithDataAsOrtValue"](
            self._memory, pixels, len(pixels), shape, len(shape), _TENSOR_TYPE_UINT8, byref(picture))
        try:
            api["Run"](self._session, None, (c_char_p * 1)(b"picture"), byref(picture), 1,
                       self._output_names, len(results), results)
            return [self._read_output(c_void_p(result), output_type)
                    for result, output_type in zip(results, self._output_types)]
        finally:
            for tensor in (picture, *map(c_void_p, results)):
                if tensor:
                    api["ReleaseValue"](tensor)

    def _read_output(self, tensor, output_type):
        """(all values of an output: bytes or a list, size of its last dimension)."""
        api, shape, dimension_count, data = self._api, c_void_p(), c_size_t(), c_void_p()
        api["GetTensorTypeAndShape"](tensor, byref(shape))
        try:
            api["GetDimensionsCount"](shape, byref(dimension_count))
            sizes = (c_int64 * dimension_count.value)()
            api["GetDimensions"](shape, sizes, dimension_count)
        finally:
            api["ReleaseTensorTypeAndShapeInfo"](shape)
        api["GetTensorMutableData"](tensor, byref(data))
        value_count = math.prod(sizes)
        if output_type is ctypes.c_uint8:
            values = ctypes.string_at(data, value_count)
        else:
            values = (output_type * value_count).from_address(data.value)[:]
        return values, sizes[-1] if dimension_count.value else 1
