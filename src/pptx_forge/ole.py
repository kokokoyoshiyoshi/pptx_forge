"""Read packaged attachments from OLE compound files without opening the objects."""

import re
import struct
from io import BytesIO
from zipfile import ZipFile

from .drawing import require

END = 0xFFFFFFFE
MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


def _uint(data, offset):
    return struct.unpack_from("<I", data, offset)[0]


def _chain(data, start, allocation, size, skip):
    seen = set()
    chunks = []
    while start != END:
        offset = skip + start * size
        require(
            start not in seen and offset + size <= len(data), "OLE のセクターが不正です"
        )
        seen.add(start)
        chunks.append(data[offset : offset + size])
        start = _uint(allocation, start * 4)
    return b"".join(chunks)


def _stream(raw):
    shift, mini_shift = struct.unpack_from("<HH", raw, 30)
    require(
        raw.startswith(MAGIC) and shift in (9, 12) and mini_shift == 6,
        "未対応の OLE 形式です",
    )
    size = 1 << shift
    sectors = len(raw) // size - 1

    def sector(index):
        require(index < sectors, "OLE の参照が範囲外です")
        return raw[(index + 1) * size : (index + 2) * size]

    # The header holds the first 109 FAT sector numbers. Each DIFAT sector
    # continues the list and ends with a pointer to the next sector.
    fat_count = _uint(raw, 44)
    require(0 < fat_count <= sectors, "OLE の FAT が不正です")
    indices = list(struct.unpack_from("<109I", raw, 76))
    link = _uint(raw, 68)
    visited = set()
    while len(indices) < fat_count:
        require(link not in visited, "OLE の DIFAT が循環しています")
        visited.add(link)
        block = sector(link)
        indices.extend(struct.unpack_from(f"<{size // 4 - 1}I", block))
        link = _uint(block, size - 4)
    fat = b"".join(sector(i) for i in indices[:fat_count])
    directory = _chain(raw, _uint(raw, 48), fat, size, size)
    for offset in range(128, len(directory), 128):
        entry = directory[offset : offset + 128]
        if entry[66] != 2:
            continue
        name = entry[:64].decode("utf-16le").split("\0", 1)[0]
        if name not in ("\x01Ole10Native", "Package", "CONTENTS"):
            continue
        start = _uint(entry, 116)
        length = struct.unpack_from("<Q", entry, 120)[0]
        if length < _uint(raw, 56):
            mini_fat = _chain(raw, _uint(raw, 60), fat, size, size)
            mini_stream = _chain(raw, _uint(directory, 116), fat, size, size)
            data = _chain(mini_stream, start, mini_fat, 64, 0)
        else:
            data = _chain(raw, start, fat, size, size)
        require(len(data) >= length, "OLE データが不足しています")
        return name, data[:length]
    raise ValueError("元ファイルを特定できない OLE 形式です")


def unpack(raw):
    name, data = _stream(raw)
    if name == "\x01Ole10Native":
        end = data.index(b"\0", 6)
        filename = re.split(rb"[/\\]", data[6:end])[-1]
        label = re.sub(r"[^\w. -]", "_", filename.decode("cp932", "replace"))[
            :100
        ].strip(" .")
        offset = data.index(b"\0", end + 1) + 1 + 8
        offset = data.index(b"\0", offset) + 1
        length = _uint(data, offset)
        payload = data[offset + 4 : offset + 4 + length]
        require(len(payload) == length, "添付データが不足しています")
        return label or "file.bin", payload
    if data.startswith(b"%PDF-"):
        return "file.pdf", data
    if data.startswith(b"PK\x03\x04"):
        with ZipFile(BytesIO(data)) as archive:
            for folder, ext in (("word/", "docx"), ("xl/", "xlsx"), ("ppt/", "pptx")):
                if any(path.startswith(folder) for path in archive.namelist()):
                    return "file." + ext, data
    return "file.bin", data
