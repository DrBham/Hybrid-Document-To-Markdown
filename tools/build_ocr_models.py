"""Turn the published PP-OCRv6 models into the small ones in assets/ocr.

    python tools/build_ocr_models.py FOLDER

FOLDER holds PP-OCRv6_det_tiny.onnx and PP-OCRv6_rec_small.onnx; THIRD_PARTY_NOTICES.md names the source. The networks
stay the same. What changes:

- large weights are stored as whole numbers of 8 bits with a scale per channel, a quarter of the size; ONNX Runtime
  turns them back into real numbers when it loads the model
- a picture goes in as bytes (one picture, rows, columns, blue-green-red) and is scaled inside the model
- the reader gives the best character of every step and its chance instead of the chances of all 18,710
- the finder gives its map of text as bytes
- the characters of the reader stand in a text file of their own
"""
from array import array
import hashlib
from pathlib import Path
import struct
import sys

ASSETS = Path(__file__).resolve().parents[1] / "assets" / "ocr"
SOURCES = {
    "PP-OCRv6_det_tiny.onnx": "f42c0fbd294d95eac1a550e131b277dac97462c8025fa4b6c3cec1b7894bd3d5",
    "PP-OCRv6_rec_small.onnx": "6f327246b50388f3c176ae304bd95767ea6dc0c9ae92153ef8cbe210b3c14884",
}
FLOAT, BYTE, SIGNED_BYTE, INT64 = 1, 2, 3, 7  # numbers of the types in onnx.proto
LARGE = 1000  # smaller weights stay as they are


def read_number(data, place):
    value = shift = 0
    while True:
        value |= (data[place] & 127) << shift
        shift += 7
        place += 1
        if data[place - 1] < 128:
            return value, place


def fields(data):
    """The fields of a protobuf message as (number, value)."""
    place = 0
    while place < len(data):
        key, place = read_number(data, place)
        if key & 7 == 0:
            value, place = read_number(data, place)
        else:
            size, place = {1: (8, place), 5: (4, place)}.get(key & 7) or read_number(data, place)
            value, place = data[place:place + size], place + size
        yield key >> 3, value


def number(value):
    done = bytearray()
    while value > 127:
        done.append(value & 127 | 128)
        value >>= 7
    return bytes((*done, value))


def field(name, value):
    """One field: a whole number, a text, or a message that is already bytes."""
    if isinstance(value, int):
        return number(name << 3) + number(value)
    value = value.encode() if isinstance(value, str) else value
    return number(name << 3 | 2) + number(len(value)) + value


def tensor(name, kind, dims, data):
    return b"".join(field(1, dim) for dim in dims) + field(2, kind) + field(8, name) + field(9, data)


def real(name, *values):
    return tensor(name, FLOAT, (len(values),) if len(values) > 1 else (), struct.pack(f"<{len(values)}f", *values))


def node(kind, inputs, output, **attributes):
    """An operation; an attribute is a whole number or a list of them."""
    parts = [field(1, name) for name in inputs] + [field(2, output), field(3, output), field(4, kind)]
    for name, value in attributes.items():
        many = isinstance(value, tuple)
        parts.append(field(5, field(1, name) + (b"".join(field(8, item) for item in value) if many else field(3, value))
                           + field(20, 7 if many else 2)))
    return b"".join(parts)


def port(name, kind, dims):
    """The name and shape of an input or output; a dimension with a name may have any size."""
    shape = b"".join(field(1, field(1 if isinstance(dim, int) else 2, dim)) for dim in dims)
    return field(1, name) + field(2, field(1, field(1, kind) + field(2, shape)))


def small_weights(weight):
    """A weight as whole numbers: ([tensors], [operations that turn it back])."""
    parts = list(fields(weight))
    dims = [value for name, value in parts if name == 1]
    facts = dict(parts)
    count = len(facts.get(9, b"")) // 4
    if facts[2] != FLOAT or count < LARGE:
        return [weight], []
    values, name = array("f", facts[9]), facts[8].decode()
    # The scale runs along the outputs: the first axis of a convolution, the last one of a matrix.
    channels = dims[-1] if len(dims) == 2 else dims[0]
    size = count // channels
    small, scales = array("b", bytes(count)), []
    for channel in range(channels):
        part = slice(channel, None, channels) if len(dims) == 2 else slice(channel * size, (channel + 1) * size)
        scale = max(map(abs, values[part])) / 127 or 1.0
        scales.append(scale)
        small[part] = array("b", [round(value / scale) for value in values[part]])
    shape = (channels,) if len(dims) == 2 else (channels, *[1] * (len(dims) - 1))
    return ([tensor(name + ".small", SIGNED_BYTE, dims, small.tobytes()),
             tensor(name + ".scale", FLOAT, shape, struct.pack(f"<{channels}f", *scales))],
            [node("Cast", [name + ".small"], name + ".real", to=FLOAT), node("Mul", [name + ".real", name + ".scale"], name)])


def rebuild(model, ending, weights, outputs):
    """The model with bytes as input, small weights and another ending."""
    graph = next(value for name, value in fields(model) if name == 7)
    network, before = [], []
    weights = list(weights)
    for name, value in fields(graph):
        if name == 1:
            network.append(value)
        elif name == 5:
            tensors, operations = small_weights(value)
            weights += tensors
            before += operations
    before += [node("Cast", ["picture"], "picture.real", to=FLOAT), node("Mul", ["picture.real", "picture.scale"], "picture.scaled"),
               node("Sub", ["picture.scaled", "picture.one"], "picture.even"),
               node("Transpose", ["picture.even"], "x", perm=(0, 3, 1, 2))]
    weights += [real("picture.scale", 2 / 255), real("picture.one", 1.0)]
    parts = [*(field(1, item) for item in (*before, *network, *ending)), field(2, "ocr"), *(field(5, item) for item in weights),
             field(11, port("picture", BYTE, (1, "height", "width", 3))), *(field(12, item) for item in outputs)]
    return b"".join(field(name, value) for name, value in fields(model) if name not in (7, 14)) + field(7, b"".join(parts))


def main(folder):
    models = {}
    for name, digest in SOURCES.items():
        models[name] = (folder / name).read_bytes()
        if hashlib.sha256(models[name]).hexdigest() != digest:
            sys.exit(f"{name} is not the file this script was written for")
    finder, reader = models.values()
    extra = dict((dict(fields(value))[1].decode(), dict(fields(value))[2].decode()) for name, value in fields(reader) if name == 14)
    (ASSETS / "characters.txt").write_text("\n".join(extra["character"].splitlines()), encoding="utf-8", newline="\n")
    (ASSETS / "finder.onnx").write_bytes(rebuild(
        finder, [node("Mul", ["fetch_name_0", "map.scale"], "map.scaled"), node("Cast", ["map.scaled"], "map", to=BYTE)],
        [real("map.scale", 255.0)], [port("map", BYTE, (1, 1, "height", "width"))]))
    (ASSETS / "reader.onnx").write_bytes(rebuild(
        reader, [node("ArgMax", ["fetch_name_0"], "best", axis=2, keepdims=0),
                 node("ReduceMax", ["fetch_name_0"], "chance", axes=(2,), keepdims=0)],
        [], [port("best", INT64, (1, "steps")), port("chance", FLOAT, (1, "steps"))]))


if __name__ == "__main__":
    main(Path(sys.argv[1]))
