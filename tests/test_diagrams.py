import json
from itertools import combinations
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import Presentation, build, validate
from pptx_forge.diagrams import diagram_shapes
from pptx_forge.drawing import UNITS

EXAMPLE = Path(__file__).resolve().parents[1] / "examples" / "diagrams.json"
BRAINSTORM = Path(__file__).resolve().parents[1] / "examples" / "brainstorm.json"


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


def test_brainstorm_example_build_and_edit(tmp_path):
    spec = json.loads(BRAINSTORM.read_text(encoding="utf8"))
    validate(spec)
    path = build(spec, tmp_path / "brainstorm.pptx")
    with ZipFile(path) as archive:
        assert not any(n.startswith("ppt/media/") for n in archive.namelist())
        for i in range(1, 4):
            xml = archive.read(f"ppt/slides/slide{i}.xml")
            assert b"<p:grpSp>" in xml
            assert b"stCxn" not in xml and b"endCxn" not in xml
            assert b"a:noAutofit" in xml
            assert b"a:normAutofit" not in xml and b"a:spAutoFit" not in xml
    deck = Presentation(path)
    assert deck.find_shape(1, id="priority.q2.blank1")["text"] == ""
    assert deck.find_shape(2, id="ideas.blank1")["text"] == ""
    assert deck.find_shape(2, id="ideas.blank2")["text"] == ""
    edits = [
        {"slide": 1, "id": "priority.q2.item1", "text": "優先施策を更新"},
        {"slide": 1, "id": "priority.q2.blank1", "text": "会議中に追記した案"},
        {"slide": 2, "id": "ideas.card1", "text": "付箋を編集"},
        {"slide": 2, "id": "ideas.blank1", "text": "新規付箋"},
        {"slide": 3, "id": "workflow.lane1.step1", "text": "要件確認"},
    ]
    dest = tmp_path / "brainstorm-edited.pptx"
    deck.plan(edits).save_as(dest)
    updated = Presentation(dest)
    for edit in edits:
        assert updated.find_shape(edit["slide"], id=edit["id"])["text"] == edit["text"]


@pytest.mark.parametrize("unit", ["mm", "in", "pt"])
def test_brainstorm_bounds(unit):
    spec = json.loads(BRAINSTORM.read_text(encoding="utf8"))
    for slide in spec["slides"]:
        obj = slide["objects"][1]
        obj["box"] = [v * UNITS["mm"] / UNITS[unit] for v in obj["box"]]
        x, y, w, h = obj["box"]
        shapes = diagram_shapes(obj, UNITS[unit])
        boxes = [s["box"] for s in shapes if "box" in s]
        assert boxes
        for a, b, c, d in boxes:
            assert x - 1e-6 <= a < a + c <= x + w + 1e-6
            assert y - 1e-6 <= b < b + d <= y + h + 1e-6
        for route in (s for s in shapes if s["type"] == "route"):
            for px, py in route["points"]:
                assert x - 1e-6 <= px <= x + w + 1e-6
                assert y - 1e-6 <= py <= y + h + 1e-6
        for (a, b, c, d), (e, f, g, k) in combinations(boxes, 2):
            assert (
                a + c <= e + 1e-6
                or b + d <= f + 1e-6
                or e + g <= a + 1e-6
                or f + k <= b + 1e-6
            )


def test_matrix_variants(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "m",
                        "type": "matrix",
                        "box": [15, 20, 300, 145],
                        "font_pt": 14,
                        "x_axis": "横軸",
                        "y_axis": "縦軸",
                        "quadrants": [
                            {"title": "象限1", "items": ["A"]},
                            {"title": "象限2", "items": ["B1", "B2", "B3", "B4"]},
                            {"title": "象限3", "items": []},
                            {"title": "象限4", "items": ["D1", "D2", "D3", "D4", "D5"]},
                        ],
                    }
                ]
            }
        ],
    }
    validate(spec)
    build(spec, tmp_path / "matrix.pptx")
    shapes = diagram_shapes(spec["slides"][0]["objects"][0], UNITS["mm"])
    ids = {s["id"] for s in shapes}
    assert {"m.axis.x", "m.axis.y", "m.x_axis.label", "m.y_axis.label"} <= ids
    assert {"m.q1.header", "m.q2.item4", "m.q3.header", "m.q4.item5"} <= ids


def test_sticky_grid_variants(tmp_path):
    # Blank-only board and auto-categorized board
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "blank_board",
                        "type": "sticky_grid",
                        "box": [15, 20, 300, 140],
                        "blank_slots": 6,
                    }
                ]
            },
            {
                "objects": [
                    {
                        "id": "auto_cat",
                        "type": "sticky_grid",
                        "box": [15, 20, 300, 140],
                        "font_pt": 14,
                        "items": [
                            "そのまま文字列",
                            {"text": "仮説A", "category": "仮説"},
                            {"text": "課題B", "category": "課題"},
                            {"text": "特別枠", "fill": "theme:accent2"},
                        ],
                        "blank_slots": 2,
                    }
                ]
            },
        ],
    }
    validate(spec)
    build(spec, tmp_path / "sticky.pptx")
    s1 = diagram_shapes(spec["slides"][0]["objects"][0], UNITS["mm"])
    assert len(s1) == 6
    assert all(item["text"] == "" for item in s1)
    s2 = diagram_shapes(spec["slides"][1]["objects"][0], UNITS["mm"])
    ids = {item["id"] for item in s2}
    assert {"auto_cat.legend.1", "auto_cat.legend.2"} <= ids
    assert {"auto_cat.card1", "auto_cat.card4", "auto_cat.blank1", "auto_cat.blank2"} <= ids


def test_swimlane_default_and_cross_flows(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "simple",
                        "type": "swimlane",
                        "box": [15, 20, 300, 140],
                        "lanes": [
                            {"title": "営業", "steps": ["ヒアリング", "提案", "受注"]},
                            {"title": "開発", "steps": ["設計", "実装", "納品"]},
                        ],
                    }
                ]
            },
            {
                "objects": [
                    {
                        "id": "cross",
                        "type": "swimlane",
                        "box": [15, 20, 300, 140],
                        "lanes": [
                            {
                                "title": "上流",
                                "steps": [
                                    {"id": "a", "title": "起案", "column": 1},
                                    {"id": "d", "title": "承認", "column": 2},
                                ],
                            },
                            {
                                "title": "下流",
                                "steps": [
                                    {"id": "b", "title": "評価", "column": 1},
                                    {"id": "c", "title": "修正", "column": 2},
                                ],
                            },
                        ],
                        "flows": [
                            {"from": "a", "to": "b"},
                            {"from": "b", "to": "c"},
                            {"from": "c", "to": "d"},
                            {"from": "d", "to": "a"},
                        ],
                    }
                ]
            },
        ],
    }
    validate(spec)
    build(spec, tmp_path / "swimlane.pptx")
    s1 = diagram_shapes(spec["slides"][0]["objects"][0], UNITS["mm"])
    arrows1 = [s for s in s1 if s["type"] == "route" and s.get("end") == "triangle"]
    assert len(arrows1) == 4
    s2 = diagram_shapes(spec["slides"][1]["objects"][0], UNITS["mm"])
    arrows2 = [s for s in s2 if s["type"] == "route" and s.get("end") == "triangle"]
    assert len(arrows2) == 4


@pytest.mark.parametrize(
    "options",
    [
        {"type": "matrix", "quadrants": [{"title": "A"}, {"title": "B"}, {"title": "C"}]},
        {
            "type": "matrix",
            "x_axis": {},
            "quadrants": [{"title": "A"}, {"title": "B"}, {"title": "C"}, {"title": "D"}],
        },
        {
            "type": "matrix",
            "quadrants": [
                {"title": "A", "blank_slots": -1},
                {"title": "B"},
                {"title": "C"},
                {"title": "D"},
            ],
        },
        {
            "type": "matrix",
            "quadrants": [
                {"title": "A", "blank_slots": True},
                {"title": "B"},
                {"title": "C"},
                {"title": "D"},
            ],
        },
        {
            "type": "matrix",
            "box": [0, 0, 15, 15],
            "quadrants": [
                {"title": "A", "items": ["1"]},
                {"title": "B"},
                {"title": "C"},
                {"title": "D"},
            ],
        },
        {"type": "sticky_grid", "items": [], "blank_slots": 0},
        {"type": "sticky_grid", "items": ["A"], "blank_slots": -1},
        {"type": "sticky_grid", "items": ["A"], "blank_slots": True},
        {"type": "sticky_grid", "items": ["A"], "columns": 0},
        {"type": "sticky_grid", "items": ["A"], "columns": True},
        {"type": "sticky_grid", "items": ["A"], "categories": {}},
        {
            "type": "sticky_grid",
            "categories": {"課題": "pink"},
            "items": [{"text": "X", "category": "未定義"}],
        },
        {
            "type": "sticky_grid",
            "items": [{"text": "X", "fill": "none"}],
        },
        {
            "type": "sticky_grid",
            "items": ["A"],
            "box": [0, 0, 5, 5],
        },
        {"type": "swimlane", "lanes": [{"title": "1つだけ", "steps": ["A"]}]},
        {
            "type": "swimlane",
            "lanes": [
                {"title": "L1", "steps": []},
                {"title": "L2", "steps": ["A"]},
            ],
        },
        {
            "type": "swimlane",
            "lanes": [
                {
                    "title": "L1",
                    "steps": [
                        {"id": "s1", "title": "A", "column": 1},
                        {"id": "s2", "title": "B", "column": 1},
                    ],
                },
                {"title": "L2", "steps": ["C"]},
            ],
        },
        {
            "type": "swimlane",
            "lanes": [
                {"title": "L1", "steps": [{"id": "dup", "title": "A"}]},
                {"title": "L2", "steps": [{"id": "dup", "title": "B"}]},
            ],
        },
        {
            "type": "swimlane",
            "lanes": [
                {"title": "L1", "steps": [{"id": "a", "title": "A"}]},
                {"title": "L2", "steps": [{"id": "b", "title": "B"}]},
            ],
            "flows": [{"from": "a", "to": "missing"}],
        },
        {
            "type": "swimlane",
            "lanes": [
                {"title": "L1", "steps": [{"id": "a", "title": "A"}]},
                {"title": "L2", "steps": [{"id": "b", "title": "B"}]},
            ],
            "flows": [{"from": "a", "to": "a"}],
        },
        {
            "type": "swimlane",
            "box": [0, 0, 15, 15],
            "lanes": [
                {"title": "L1", "steps": ["A"]},
                {"title": "L2", "steps": ["B"]},
            ],
        },
    ],
)
def test_bad_brainstorm_diagrams(options):
    with pytest.raises(ValueError):
        validate(
            {
                "version": 1,
                "slides": [
                    {"objects": [{"id": "b", "box": [10, 10, 300, 140], **options}]}
                ],
            }
        )
