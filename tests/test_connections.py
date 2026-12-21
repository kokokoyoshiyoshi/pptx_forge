import json
from pathlib import Path

import pytest

from pptx_forge import build, validate
from pptx_forge.office import slide_parts
from pptx_forge.package import NS
from pptx_forge.patch import patch
from pptx_forge.sync import inventory, sync
from pptx_forge.template import Template

EX = Path(__file__).resolve().parents[1] / "examples"


def sample():
    return json.loads((EX / "connectors.json").read_text(encoding="utf8"))


def state(deck):
    return {o["id"]: o for o in inventory(Template(deck))["slides"][0]["objects"]}


def test_forward_refs_order_and_patch(tmp_path):
    deck = build(sample(), tmp_path / "source.pptx")
    root = slide_parts(deck)[0]
    assert len(root.findall(".//a:prstGeom[@prst='straightConnector1']", NS)) == 2
    items = state(deck)
    assert list(items) == [
        "flow",
        "title",
        "rule",
        "to-test",
        "to-report",
        "prep",
        "test",
        "report",
        "note",
    ]
    assert items["to-test"]["connections"] == {
        "start": {"shape_id": items["prep"]["shape_id"], "index": "3"},
        "end": {"shape_id": items["test"]["shape_id"], "index": "2"},
    }
    assert items["to-report"]["connections"]["start"]["index"] == "6"
    live = tmp_path / "live.json"
    sync(deck, live)
    out = tmp_path / "out.pptx"
    report = patch(deck, live, EX / "move-test.json", out)
    assert len(report["changes"]) == 3
    moved = state(out)
    assert moved["to-test"]["points_mm"] == [[97, 86], [131, 110]]
    assert moved["to-report"]["points_mm"] == [[207, 110], [241, 86]]
    assert moved["to-test"]["connections"] == items["to-test"]["connections"]


@pytest.mark.parametrize(
    ("shape", "side", "index"),
    [
        ("cylinder", "top", "1"),
        ("diamond", "bottom", "2"),
        ("ellipse", "bottom", "4"),
        ("hexagon", "right", "0"),
        ("textbox", "left", "1"),
    ],
)
def test_sites(tmp_path, shape, side, index):
    spec = sample()
    items = spec["slides"][0]["objects"][0]["children"]
    items[4]["type"] = shape
    items[2]["connect"][0]["side"] = side
    spec["slides"][0]["objects"] = items
    obj = state(build(spec, tmp_path / "test.pptx"))["to-test"]
    assert obj["connections"]["start"]["index"] == index


@pytest.mark.parametrize(
    "bad", ["missing", "cross", "mixed", "self", "side", "count", "unsupported", "zero"]
)
def test_invalid(bad):
    spec = sample()
    items = spec["slides"][0]["objects"][0]["children"]
    link = items[2]
    refs = link["connect"]
    if bad == "missing":
        refs[0]["id"] = "none"
    elif bad == "cross":
        spec["slides"][0]["objects"].append(items.pop(4))
    elif bad == "mixed":
        link["points"] = [[1, 1], [2, 2]]
    elif bad == "self":
        refs[0]["id"] = "test"
    elif bad == "side":
        refs[1]["side"] = "center"
    elif bad == "count":
        refs.pop()
    elif bad == "unsupported":
        items[4]["type"] = "parallelogram"
    else:
        items[4]["box"][0] = 55
    with pytest.raises(ValueError):
        validate(spec)


@pytest.mark.parametrize(
    "edit", [{"move_mm": [2, 2]}, {"points_mm": [[5, 5], [10, 10]]}]
)
def test_no_detach(tmp_path, edit):
    deck = build(sample(), tmp_path / "source.pptx")
    live = tmp_path / "live.json"
    sync(deck, live)
    changes = tmp_path / "changes.json"
    changes.write_text(
        json.dumps([{"slide": 1, "id": "to-test", **edit}]), encoding="utf8"
    )
    output = tmp_path / "out.pptx"
    with pytest.raises(ValueError, match="接着"):
        patch(deck, live, changes, output)
    assert not output.exists()


def test_plain(tmp_path):
    spec = json.loads((EX / "flow.json").read_text(encoding="utf8"))
    root = slide_parts(build(spec, tmp_path / "flow.pptx"))[0]
    assert root.findall(".//p:cxnSp", NS)
    assert not root.findall(".//a:stCxn", NS)
    assert not root.findall(".//a:endCxn", NS)
