import json
from itertools import combinations
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import Presentation, build, validate
from pptx_forge.diagrams import diagram_shapes
from pptx_forge.drawing import UNITS

EXAMPLE = Path(__file__).resolve().parents[1] / "examples" / "diagrams.json"


def test_diagram_editing(tmp_path):
    spec = json.loads(EXAMPLE.read_text(encoding="utf8"))
    path = build(spec, tmp_path / "patterns.pptx")
    with ZipFile(path) as archive:
        assert not any(n.startswith("ppt/media/") for n in archive.namelist())
        for i in range(1, 5):
            xml = archive.read(f"ppt/slides/slide{i}.xml")
            assert b"<p:grpSp>" in xml and b"stCxn" not in xml and b"endCxn" not in xml
    deck = Presentation(path)
    edits = []
    for i, key in enumerate(
        ["options.r1.c1", "launch.step1.title", "team.level2.node1", "feedback.node1"],
        1,
    ):
        assert deck.find_shape(i, id=key)["text"]
        edits.append({"slide": i, "id": key, "text": "変更"})
    dest = tmp_path / "edited.pptx"
    deck.plan(edits).save_as(dest)
    updated = Presentation(dest)
    for edit in edits:
        assert updated.find_shape(edit["slide"], id=edit["id"])["text"] == "変更"


@pytest.mark.parametrize("unit", ["mm", "in", "pt"])
def test_diagram_bounds(unit):
    spec = json.loads(EXAMPLE.read_text(encoding="utf8"))
    for slide in spec["slides"]:
        obj = slide["objects"][1]
        obj["box"] = [v * UNITS["mm"] / UNITS[unit] for v in obj["box"]]
        x, y, w, h = obj["box"]
        shapes = diagram_shapes(obj, UNITS[unit])
        boxes = [s["box"] for s in shapes if "box" in s]
        for a, b, c, d in boxes:
            assert x - 1e-6 <= a < a + c <= x + w + 1e-6
            assert y - 1e-6 <= b < b + d <= y + h + 1e-6
        for (a, b, c, d), (e, f, g, k) in combinations(boxes, 2):
            assert (
                a + c <= e + 1e-6
                or b + d <= f + 1e-6
                or e + g <= a + 1e-6
                or f + k <= b + 1e-6
            )


@pytest.mark.parametrize("count", [3, 4, 5, 6, 8])
def test_cycle_edges(count):
    obj = {
        "id": "c",
        "type": "cycle",
        "box": [15, 15, 300, 145],
        "items": ["項目"] * count,
        "accent": "theme:accent2",
    }
    shapes = diagram_shapes(obj, UNITS["mm"])
    nodes = [s["box"] for s in shapes if "box" in s]
    arrows = [s for s in shapes if s["type"] == "route"]
    assert len(arrows) == len(nodes) == count
    for i, arrow in enumerate(arrows):
        assert arrow["end"] == "triangle" and arrow["stroke"] == "theme:accent2"
        for j, (x, y) in enumerate(arrow["points"]):
            a, b, w, h = nodes[(i + j) % count]
            assert max(abs((x - a) / w - 0.5), abs((y - b) / h - 0.5)) == pytest.approx(
                0.5
            )


@pytest.mark.parametrize(
    "options",
    [
        {
            "type": "comparison",
            "columns": ["項目", "A", "B"],
            "rows": [["費用", "100"]],
        },
        {"type": "roadmap", "items": [{"title": "a"}, {"title": "b"}]},
        {"type": "hierarchy", "root": {"title": "責任者", "children": "部門"}},
        {"type": "hierarchy", "root": {"title": "責任者"}},
        {"type": "cycle", "items": ["A", "B"]},
        {"type": "cycle", "items": ["A", "B", "C"], "accent": "none"},
        {"type": "cycle", "items": ["A", "B", "C"], "box": [0, 0, 10, 10]},
    ],
)
def test_bad_diagram(options):
    with pytest.raises(ValueError):
        validate(
            {
                "version": 1,
                "slides": [
                    {"objects": [{"id": "d", "box": [10, 10, 300, 130], **options}]}
                ],
            }
        )
