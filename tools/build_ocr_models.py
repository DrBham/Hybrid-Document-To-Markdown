"""Turn the published PP-OCRv6 models into the small ones in assets/ocr.

    python tools/build_ocr_models.py FOLDER

FOLDER holds PP-OCRv6_det_tiny.onnx and PP-OCRv6_rec_small.onnx; THIRD_PARTY_NOTICES.md names the source. The networks
stay the same. What changes:

- large weights are stored as whole numbers of 8 bits with a scale per channel, a quarter of the size; ONNX Runtime
  turns them back into real numbers when it loads the model
- a picture goes in as bytes (one picture, rows, columns, blue-green-red) and is scaled inside the model
- the reader gives the best character of every step and its probability instead of the probabilities of all 18,710
- the finder gives its map of text as bytes
- the characters of the reader stand in a text file of their own

An ONNX file is a protobuf message: a row of numbered fields, some of which hold messages themselves. The few
functions here that read and write such fields save a large dependency; the numbers are those of onnx.proto.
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
FLOAT, BYTE, SIGNED_BYTE, INT64 = 1, 2, 3, 7  # types of numbers
ATTRIBUTE_INT, ATTRIBUTE_INTS = 2, 7  # types of attributes
LARGE_WEIGHT = 1000  # numbers; smaller weights stay as they are

# Numbers of the fields, by the message that holds them.
MODEL_GRAPH, MODEL_METADATA = 7, 14
GRAPH_NODE, GRAPH_NAME, GRAPH_WEIGHT, GRAPH_INPUT, GRAPH_OUTPUT = 1, 2, 5, 11, 12
TENSOR_DIMENSION, TENSOR_TYPE, TENSOR_NAME, TENSOR_DATA = 1, 2, 8, 9
NODE_INPUT, NODE_OUTPUT, NODE_NAME, NODE_OPERATION, NODE_ATTRIBUTE = 1, 2, 3, 4, 5
ATTRIBUTE_NAME, ATTRIBUTE_INT_VALUE, ATTRIBUTE_INTS_VALUE, ATTRIBUTE_TYPE = 1, 3, 8, 20
# How protobuf stores the value of a field.
WHOLE_NUMBER, EIGHT_BYTES, BYTES_WITH_LENGTH, FOUR_BYTES = 0, 1, 2, 5


def read_number(data, position):
    """(a whole number that takes as many bytes as it needs, the position behind it)."""
    value = shift = 0
    while True:
        byte = data[position]
        value |= (byte & 127) << shift
        shift += 7
        position += 1
        if byte < 128:
            return value, position


def read_fields(data):
    """The fields of a message as (field number, value)."""
    position = 0
    while position < len(data):
        key, position = read_number(data, position)
        storage = key & 7
        if storage == WHOLE_NUMBER:
            value, position = read_number(data, position)
        else:
            if storage == EIGHT_BYTES:
                length = 8
            elif storage == FOUR_BYTES:
                length = 4
            else:
                length, position = read_number(data, position)
            value, position = data[position:position + length], position + length
        yield key >> 3, value


def write_number(value):
    written = bytearray()
    while value > 127:
        written.append(value & 127 | 128)
        value >>= 7
    return bytes((*written, value))


def write_field(number, value):
    """One field: a whole number, a text, or a message that is already bytes."""
    if isinstance(value, int):
        return write_number(number << 3 | WHOLE_NUMBER) + write_number(value)
    value = value.encode() if isinstance(value, str) else value
    return write_number(number << 3 | BYTES_WITH_LENGTH) + write_number(len(value)) + value


def write_tensor(name, number_type, dimensions, data):
    return (b"".join(write_field(TENSOR_DIMENSION, dimension) for dimension in dimensions)
            + write_field(TENSOR_TYPE, number_type) + write_field(TENSOR_NAME, name) + write_field(TENSOR_DATA, data))


def write_constant(name, value):
    return write_tensor(name, FLOAT, (), struct.pack("<f", value))


def write_operation(operation, inputs, output, **attributes):
    """A step of the network; an attribute is a whole number or a tuple of them."""
    parts = [write_field(NODE_INPUT, name) for name in inputs]
    parts += [write_field(NODE_OUTPUT, output), write_field(NODE_NAME, output), write_field(NODE_OPERATION, operation)]
    for name, value in attributes.items():
        if isinstance(value, tuple):
            written = b"".join(write_field(ATTRIBUTE_INTS_VALUE, item) for item in value)
            attribute_type = ATTRIBUTE_INTS
        else:
            written, attribute_type = write_field(ATTRIBUTE_INT_VALUE, value), ATTRIBUTE_INT
        parts.append(write_field(NODE_ATTRIBUTE, write_field(ATTRIBUTE_NAME, name) + written
                                 + write_field(ATTRIBUTE_TYPE, attribute_type)))
    return b"".join(parts)


def write_port(name, number_type, dimensions):
    """The name and shape of an input or output of the model; a dimension with a name may have any size."""
    shape = b"".join(write_field(1, write_field(1 if isinstance(dimension, int) else 2, dimension))
                     for dimension in dimensions)
    tensor_type = write_field(1, number_type) + write_field(2, shape)
    return write_field(1, name) + write_field(2, write_field(1, tensor_type))


def shrink_weight(weight):
    """A weight as whole numbers of 8 bits: ([tensors], [operations that turn them back into real numbers])."""
    fields = list(read_fields(weight))
    dimensions = [value for number, value in fields if number == TENSOR_DIMENSION]
    values_by_field = dict(fields)
    count = len(values_by_field.get(TENSOR_DATA, b"")) // 4
    if values_by_field[TENSOR_TYPE] != FLOAT or count < LARGE_WEIGHT:
        return [weight], []
    values, name = array("f", values_by_field[TENSOR_DATA]), values_by_field[TENSOR_NAME].decode()
    # The scale runs along the outputs: the first axis of a convolution, the last one of a matrix.
    is_matrix = len(dimensions) == 2
    channel_count = dimensions[-1] if is_matrix else dimensions[0]
    channel_size = count // channel_count
    small_values, scales = array("b", bytes(count)), []
    for channel in range(channel_count):
        if is_matrix:
            place = slice(channel, None, channel_count)
        else:
            place = slice(channel * channel_size, (channel + 1) * channel_size)
        scale = max(map(abs, values[place])) / 127 or 1.0
        scales.append(scale)
        small_values[place] = array("b", [round(value / scale) for value in values[place]])
    scale_shape = (channel_count,) if is_matrix else (channel_count, *[1] * (len(dimensions) - 1))
    tensors = [write_tensor(name + ".small", SIGNED_BYTE, dimensions, small_values.tobytes()),
               write_tensor(name + ".scale", FLOAT, scale_shape, struct.pack(f"<{channel_count}f", *scales))]
    operations = [write_operation("Cast", [name + ".small"], name + ".real", to=FLOAT),
                  write_operation("Mul", [name + ".real", name + ".scale"], name)]
    return tensors, operations


def rebuild(model, last_operations, extra_weights, outputs):
    """The model with bytes as input, small weights, and other operations and outputs at its end."""
    graph = next(value for number, value in read_fields(model) if number == MODEL_GRAPH)
    network, first_operations, weights = [], [], list(extra_weights)
    for number, value in read_fields(graph):
        if number == GRAPH_NODE:
            network.append(value)
        elif number == GRAPH_WEIGHT:
            tensors, operations = shrink_weight(value)
            weights += tensors
            first_operations += operations
    # From bytes between 0 and 255 to real numbers between -1 and 1, colours first.
    first_operations += [
        write_operation("Cast", ["picture"], "picture.real", to=FLOAT),
        write_operation("Mul", ["picture.real", "picture.scale"], "picture.scaled"),
        write_operation("Sub", ["picture.scaled", "picture.one"], "picture.even"),
        write_operation("Transpose", ["picture.even"], "x", perm=(0, 3, 1, 2)),
    ]
    weights += [write_constant("picture.scale", 2 / 255), write_constant("picture.one", 1.0)]
    new_graph = b"".join([
        *(write_field(GRAPH_NODE, operation) for operation in (*first_operations, *network, *last_operations)),
        write_field(GRAPH_NAME, "ocr"),
        *(write_field(GRAPH_WEIGHT, weight) for weight in weights),
        write_field(GRAPH_INPUT, write_port("picture", BYTE, (1, "height", "width", 3))),
        *(write_field(GRAPH_OUTPUT, output) for output in outputs),
    ])
    kept = b"".join(write_field(number, value) for number, value in read_fields(model)
                    if number not in (MODEL_GRAPH, MODEL_METADATA))
    return kept + write_field(MODEL_GRAPH, new_graph)


def read_metadata(model):
    """{name: text} of the notes in a model."""
    entries = [dict(read_fields(value)) for number, value in read_fields(model) if number == MODEL_METADATA]
    return {entry[1].decode(): entry[2].decode() for entry in entries}


def build_finder(model):
    """The model that finds where text stands in a picture."""
    return rebuild(
        model,
        [write_operation("Mul", ["fetch_name_0", "map.scale"], "map.scaled"),
         write_operation("Cast", ["map.scaled"], "map", to=BYTE)],
        [write_constant("map.scale", 255.0)],
        [write_port("map", BYTE, (1, 1, "height", "width"))])


def build_reader(model):
    """The model that reads the text of one line."""
    return rebuild(
        model,
        [write_operation("ArgMax", ["fetch_name_0"], "best", axis=2, keepdims=0),
         write_operation("ReduceMax", ["fetch_name_0"], "chance", axes=(2,), keepdims=0)],
        [],
        [write_port("best", INT64, (1, "steps")), write_port("chance", FLOAT, (1, "steps"))])


def main(folder):
    models = {}
    for name, digest in SOURCES.items():
        models[name] = (folder / name).read_bytes()
        if hashlib.sha256(models[name]).hexdigest() != digest:
            sys.exit(f"{name} is not the file this script was written for")
    finder, reader = models.values()
    characters = read_metadata(reader)["character"].splitlines()
    (ASSETS / "characters.txt").write_text("\n".join(characters), encoding="utf-8", newline="\n")
    (ASSETS / "finder.onnx").write_bytes(build_finder(finder))
    (ASSETS / "reader.onnx").write_bytes(build_reader(reader))


if __name__ == "__main__":
    main(Path(sys.argv[1]))
