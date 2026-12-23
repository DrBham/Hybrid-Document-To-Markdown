"""Write small OLE compound files, the container of .doc, .xls, .ppt and .msg, for tests."""
import struct

FREE, END, FAT_SECTOR = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def compound_file(streams: dict[str, bytes]) -> bytes:
    """A container with one stream per "Storage/Stream" path."""
    root = {"name": "Root Entry", "kind": 5, "kids": {}, "data": b""}
    entries = [root]
    for path, data in streams.items():
        node, (*folders, leaf) = root, path.split("/")
        for name, kind, content in [*((folder, 1, b"") for folder in folders), (leaf, 2, data)]:
            if name not in node["kids"]:
                node["kids"][name] = {"name": name, "kind": kind, "kids": {}, "data": content}
                entries.append(node["kids"][name])
            node = node["kids"][name]

    fat, body = [], bytearray()

    def store(data):
        if not data:
            return END
        first, count = len(fat), -(-len(data) // 512)
        fat.extend([*range(first + 1, first + count), END])
        body.extend(data.ljust(count * 512, b"\0"))
        return first

    def table(numbers):
        numbers = numbers + [FREE] * (-len(numbers) % 128)
        return struct.pack(f"<{len(numbers)}I", *numbers)

    small, small_fat = bytearray(), []
    for entry in entries[1:]:
        data = entry["data"]
        if 0 < len(data) < 4096:
            entry["start"], count = len(small_fat), -(-len(data) // 64)
            small_fat.extend([*range(entry["start"] + 1, entry["start"] + count), END])
            small.extend(data.ljust(count * 64, b"\0"))
        else:
            entry["start"] = store(data) if data else (0 if entry["kind"] == 1 else END)
    root["start"], root["data"] = store(bytes(small)), bytes(small)
    small_fat_start = store(table(small_fat)) if small_fat else END

    right = {}
    for entry in entries:  # siblings hang on each other's right side, in the order the format demands
        entry["sorted"] = sorted(entry["kids"].values(), key=lambda kid: (len(kid["name"]), kid["name"].upper()))
        right.update({id(kid): after for kid, after in zip(entry["sorted"], entry["sorted"][1:])})
    number = {id(entry): index for index, entry in enumerate(entries)}
    directory = b""
    for entry in entries:
        name = (entry["name"] + "\0").encode("utf-16-le")
        after, child = right.get(id(entry)), entry["sorted"][0] if entry["sorted"] else None
        directory += name.ljust(64, b"\0") + struct.pack(
            "<HBBIII16sI8s8sIQ", len(name), entry["kind"], 1, FREE, number[id(after)] if after else FREE,
            number[id(child)] if child else FREE, bytes(16), 0, bytes(8), bytes(8), entry["start"], len(entry["data"]))
    directory_start = store(directory)

    first, count = len(fat), 1
    while len(fat) + count > 128 * count:
        count += 1
    fat.extend([FAT_SECTOR] * count)
    header = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack(
        "<HHHHH6sIIIIIIIII", 0x3E, 3, 0xFFFE, 9, 6, bytes(6), 0, count, directory_start, 0, 4096,
        small_fat_start, -(-len(small_fat) // 128), END, 0)
    return header + table([*range(first, first + count)] + [FREE] * (109 - count))[:436] + bytes(body) + table(fat)
