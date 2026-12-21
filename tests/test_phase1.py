import json
import posixpath
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, validate
from pptx_forge.drawing import TRACKING
from pptx_forge.package import NS

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "examples/flow.json"


def spec(*items, **args):
    return {"version": 1, "slides": [{"objects": list(items)}], **args}


def xml(path, part="ppt/slides/slide1.xml"):
    with ZipFile(path) as archive:
        return ET.fromstring(archive.read(part))


def element(parent: ET.Element, path: str) -> ET.Element:
    node = parent.find(path, NS)
    assert node is not None, path
    return node


def test_package_and_relationships(tmp_path):
    data = json.loads(EXAMPLE.read_text(encoding="utf8"))
    data["slides"] *= 2
    path = build(data, tmp_path / "sub" / "demo.pptx")
    with ZipFile(path) as z:
        assert not z.testzip()
        assert "ppt/slides/slide2.xml" in z.namelist()
        for name in z.namelist():
            node = ET.fromstring(z.read(name))
            if name.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(name))
                for link in node:
                    assert (
                        posixpath.normpath(posixpath.join(base, link.attrib["Target"]))
                        in z.namelist()
                    )
    slide = xml(path)
    names = slide.findall(".//p:cNvPr", NS)
    assert len({e.get("id") for e in names}) == len(names)
    assert "混合工程" in {e.get("name") for e in names}
    assert slide.find(f".//{{{TRACKING}}}identity[@id='heat-body']") is not None
    assert len(slide.findall(".//p:grpSp/p:grpSp", NS)) == 5
    assert not slide.findall(".//p:pic", NS)


@pytest.mark.parametrize("unit,value", [("mm", 25.4), ("in", 1), ("pt", 72)])
def test_nested_coordinates(tmp_path, unit, value):
    group = {
        "type": "group",
        "id": "outer",
        "children": [
            {
                "type": "group",
                "id": "inner",
                "children": [
                    {
                        "type": "ellipse",
                        "id": "first",
                        "box": [value, value, value, value],
                    },
                    {"type": "rect", "id": "second", "box": [0, value, value, value]},
                ],
            },
            {"type": "diamond", "id": "third", "box": [value, 0, value, value]},
        ],
    }
    path = build(spec(group, unit=unit, aspect="4:3"), tmp_path / "nested.pptx")
    size = xml(path, "ppt/presentation.xml").find("p:sldSz", NS)
    assert size is not None
    assert size.attrib == {"cx": "9144000", "cy": "6858000"}
    groups = xml(path).findall(".//p:grpSp/p:grpSpPr/a:xfrm", NS)
    assert len(groups) == 2
    for xf, y, height in zip(groups, ("0", "914400"), ("1828800", "914400")):
        assert xf[0].attrib == xf[2].attrib == {"x": "0", "y": y}
        assert xf[1].attrib == xf[3].attrib == {"cx": "1828800", "cy": height}


def test_route(tmp_path):
    route = {
        "id": "r",
        "type": "route",
        "points": [[40, 40], [20, 40], [20, 10], [30, 20]],
        "start": "oval",
        "end": "triangle",
    }
    slide = xml(build(spec(route), tmp_path / "route.pptx"))
    segs = slide.findall(".//p:grpSp/p:cxnSp", NS)
    assert len(segs) == 3
    assert not slide.findall(".//a:stCxn", NS) and not slide.findall(".//a:endCxn", NS)
    for i, seg in enumerate(segs):
        xf = seg.find("p:spPr/a:xfrm", NS)
        assert xf is not None
        assert int(xf.attrib["flipH"]) == (i == 0)
        assert int(xf.attrib["flipV"]) == (i == 1)
        assert element(seg, ".//a:headEnd").get("type") == ("oval" if not i else "none")
        assert element(seg, ".//a:tailEnd").get("type") == (
            "triangle" if i == 2 else "none"
        )


def test_text_and_presets(tmp_path):
    kinds = [
        "rect",
        "round_rect",
        "ellipse",
        "diamond",
        "hexagon",
        "cylinder",
        "parallelogram",
        "textbox",
    ]
    items = [
        {"id": k, "type": k, "box": [i * 40, 10, 39, 35], "text": "混合 & A<B\n次"}
        for i, k in enumerate(kinds)
    ]
    slide = xml(build(spec(*items), tmp_path / "text.pptx"))
    assert len(slide.findall(".//p:sp", NS)) == 8
    assert len(slide.findall(".//a:noAutofit", NS)) == 8
    assert slide.find(".//p:cNvSpPr[@txBox='1']", NS) is not None
    assert element(slide, ".//a:t").text == "混合 & A<B"
    assert element(slide, ".//a:bodyPr").get("lIns") == "91440"
    assert element(slide, ".//a:ea").get("typeface") == "Meiryo UI"


@pytest.mark.parametrize(
    "item",
    [
        {},
        {"type": "group", "children": []},
        {"type": "route", "points": [[1, 1], [1, 1]]},
        {"type": "rect", "box": [0, 0, 40, -1]},
        {"type": "rect", "box": [0, 0, 400, 10]},
        {"type": "rect", "box": [0, 0, 10, 10], "text": "\x00"},
        {"type": "unsupported"},
        {"type": "ellipse", "box": [0, 0, 10, 10], "foo": 1},
    ],
)
def test_reject_invalid(item, tmp_path):
    path = tmp_path / "bad.pptx"
    with pytest.raises(ValueError, match="slide 1"):
        build(spec(dict(id="bad", **item)), path)
    assert not path.exists()


def test_duplicate_id_and_protection(tmp_path):
    thing = {"id": "a", "type": "rect", "box": [1, 1, 1, 1]}
    with pytest.raises(ValueError, match="重複"):
        validate(spec(thing, thing))
    path = tmp_path / "old.pptx"
    path.write_bytes(b"original")
    with pytest.raises(FileExistsError):
        build(spec(thing), path)
    assert path.read_bytes() == b"original"


def test_cli(tmp_path):
    path = tmp_path / "demo.pptx"
    for args in (["validate", EXAMPLE], ["build", EXAMPLE, "-o", path]):
        subprocess.run(
            [sys.executable, "-m", "pptx_forge", *args], cwd=ROOT / "src", check=True
        )
    assert path.exists()
