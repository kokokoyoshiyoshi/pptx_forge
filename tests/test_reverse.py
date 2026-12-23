import json
import struct
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import Presentation, build, reverse, validate
from pptx_forge.cli import main
from pptx_forge.ole import END, MAGIC, unpack
from pptx_forge.package import OPC, A, P, R, opc_xml
from pptx_forge.template import Template

EX = Path(__file__).resolve().parents[1] / "examples"


def sample(tmp_path):
    spec = json.loads((EX / "research.json").read_text(encoding="utf8"))
    spec["slides"].extend(
        json.loads((EX / "flow.json").read_text(encoding="utf8"))["slides"]
    )
    return build(spec, tmp_path / "元資料.pptx", base_dir=EX)


def test_roundtrip_and_edit_without_source(tmp_path):
    source = sample(tmp_path)
    deck = Template(source)
    folder = tmp_path / "抽出"
    report = reverse(source, folder, "none")
    assert report["changed_parts"] == []
    assert len(list((folder / "charts").glob("*.xlsx"))) == 1
    source.rename(tmp_path / "moved.pptx")
    spec = json.loads((folder / "spec.json").read_text(encoding="utf8"))
    validate(spec, base_dir=folder)
    path = build(spec, tmp_path / "exact.pptx", base_dir=folder)
    assert Template(path).parts == deck.parts
    objects = {o["id"]: o for o in spec["slides"][0]["objects"]}
    objects["title"]["text"] = "新しい題名"
    objects["plot"]["chart_cells"]["B2"] = 55
    objects["results"]["table_cells"]["B2"] = "55"
    objects["title"]["box_mm"][0] += 1
    spec["changes"] = [{"slide": 2, "id": "title", "text": "工程図"}]
    revised = Presentation(build(spec, tmp_path / "edited.pptx", base_dir=folder))
    assert revised.find_shape(1, id="title")["text"] == "新しい題名"
    assert revised.find_shape(1, id="title")["box_mm"][0] == 16
    assert revised.find_shape(1, id="plot")["chart_cells"]["B2"] == 55
    assert revised.find_shape(1, id="results")["table_cells"]["B2"] == "55"
    assert revised.find_shape(2, id="title")["text"] == "工程図"
    with pytest.raises(FileExistsError):
        build(spec, path, base_dir=folder)
    assert Template(path).parts == deck.parts


def compound():
    # One regular FAT sector, directory and a 4096-byte Ole10Native stream.
    header = bytearray(512)
    header[:8] = MAGIC
    struct.pack_into("<HH", header, 30, 9, 6)
    struct.pack_into("<II", header, 44, 1, 1)
    struct.pack_into("<I", header, 56, 4096)
    fat = struct.pack(
        "<128I", 0xFFFFFFFD, END, *range(3, 10), END, *([0xFFFFFFFF] * 118)
    )
    directory = bytearray(512)
    name = "\x01Ole10Native".encode("utf-16le")
    directory[128 : 128 + len(name)] = name
    directory[194] = 2
    struct.pack_into("<IQ", directory, 244, 2, 4096)
    data = (
        b"\0" * 6
        + b"../note.txt\0original\0"
        + b"\0" * 8
        + b"tmp\0"
        + struct.pack("<I", 5)
        + b"hello"
    )
    return bytes(header) + fat + bytes(directory) + data.ljust(4096, b"\0")


def test_attachments_notes_and_opaque_parts(tmp_path):
    parts = Template(sample(tmp_path)).parts
    rels = "ppt/slides/_rels/slide1.xml.rels"
    root = ET.fromstring(parts[rels])
    for kind, target in [
        ("notesSlide", "../notesSlides/notesSlide1.xml"),
        ("diagramData", "../diagrams/data1.xml"),
    ]:
        ET.SubElement(
            root,
            f"{{{OPC}relationships}}Relationship",
            Id=kind,
            Type=R + "/" + kind,
            Target=target,
        )
    parts[rels] = opc_xml(root)
    parts["ppt/notesSlides/notesSlide1.xml"] = (
        f'<p:notes xmlns:p="{P}" xmlns:a="{A}"><p:sp><a:p><a:r><a:t>発表用</a:t></a:r></a:p></p:sp></p:notes>'
    ).encode()
    parts["ppt/diagrams/data1.xml"] = b"<data/>"
    parts["ppt/media/image1.png"] = b"image data"
    parts["ppt/embeddings/attachment.docx"] = b"original"
    parts["ppt/embeddings/oleObject1.bin"] = compound()
    parts["ppt/embeddings/oleObject2.bin"] = b"unrecognized"
    source = tmp_path / "with-media.pptx"
    with ZipFile(source, "w") as z:
        for name, raw in parts.items():
            z.writestr(name, raw)
    folder = tmp_path / "files"
    report = reverse(source, folder, "none")
    assert report["changed_parts"] == []
    assert any("SmartArt" in w for w in report["warnings"])
    assert any("oleObject2" in w for w in report["warnings"])
    assert (folder / "notes/slide_01.txt").read_text(encoding="utf8") == "発表用"
    assert next((folder / "images").glob("*.png")).read_bytes() == b"image data"
    assert next((folder / "attachments").glob("*.docx")).read_bytes() == b"original"
    assert next((folder / "attachments").glob("*note.txt")).read_bytes() == b"hello"
    assert not (folder / "note.txt").exists()


def test_bad_paths_and_existing_output(tmp_path):
    source = sample(tmp_path)
    folder = tmp_path / "files"
    reverse(source, folder, "none")
    with pytest.raises(FileExistsError):
        reverse(source, folder, "none")
    spec = json.loads((folder / "spec.json").read_text(encoding="utf8"))
    spec["parts"]["ppt/presentation.xml"] = "../secret.xml"
    with pytest.raises(ValueError):
        build(spec, tmp_path / "bad.pptx", base_dir=folder)
    assert not (tmp_path / "bad.pptx").exists()
    with ZipFile(source, "a") as archive:
        archive.writestr("../escape.txt", "bad")
    with pytest.raises(ValueError):
        reverse(source, tmp_path / "bad", "none")
    assert not (tmp_path / "bad").exists()
    assert not (tmp_path / "escape.txt").exists()


def test_ole_cycle():
    data = bytearray(compound())
    struct.pack_into("<I", data, 520, 2)
    with pytest.raises(ValueError):
        unpack(data)


def test_reverse_cli(tmp_path, monkeypatch):
    source = sample(tmp_path)
    folder = tmp_path / "files"
    monkeypatch.setattr(
        sys,
        "argv",
        ["pptx-forge", "reverse", str(source), "-o", str(folder), "--renderer", "none"],
    )
    assert main() == 0
    out = tmp_path / "result.pptx"
    monkeypatch.setattr(
        sys, "argv", ["pptx-forge", "build", str(folder / "spec.json"), "-o", str(out)]
    )
    assert main() == 0
    assert Template(source).parts == Template(out).parts


def test_small_ole_stream():
    raw = bytearray(compound())
    # Sector 2 contains the root mini stream, sector 3 its allocation table.
    struct.pack_into("<II", raw, 60, 3, 1)
    struct.pack_into("<II", raw, 520, END, END)
    struct.pack_into("<IQ", raw, 1024 + 116, 2, 512)
    struct.pack_into("<IQ", raw, 1024 + 244, 0, 64)
    struct.pack_into("<I", raw, 2048, END)
    assert unpack(raw) == ("note.txt", b"hello")


def test_native_shape_and_review(tmp_path, monkeypatch):
    from pptx_forge.cli import review

    deck = Template(sample(tmp_path))
    path = deck.slide_paths[0]
    root = ET.fromstring(deck.parts[path])
    for meta in root.iter(f"{{{P}}}cNvPr"):
        for ext in list(meta):
            meta.remove(ext)
    deck.parts[path] = ET.tostring(root)
    native = tmp_path / "native.pptx"
    with ZipFile(native, "w") as archive:
        for name, raw in deck.parts.items():
            archive.writestr(name, raw)
    folder = tmp_path / "native"
    reverse(native, folder, "none")
    spec = json.loads((folder / "spec.json").read_text(encoding="utf8"))
    title = spec["slides"][0]["objects"][0]
    assert not title["id"]
    assert title["appearance"]["runs"][0]["ea"] == "Meiryo UI"
    title["text"] = "変更後"
    revised = folder / "revised.json"
    revised.write_text(json.dumps(spec), encoding="utf8")
    monkeypatch.setattr("pptx_forge.cli.preview", lambda *args: {"renderer": "none"})
    result = review(revised, tmp_path / "project", "auto")
    rebuilt = Presentation(result["deck"])
    assert rebuilt.find_shape(1, shape_id=int(title["shape_id"]))["text"] == "変更後"
    folder.rename(tmp_path / "relocated")
    history = Path(result["deck"]).parent
    validate(
        json.loads((history / "spec.json").read_text(encoding="utf8")), base_dir=history
    )
