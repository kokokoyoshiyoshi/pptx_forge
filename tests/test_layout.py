import json
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import Presentation, build, validate
from pptx_forge.cli import main
from pptx_forge.package import A
from pptx_forge.preferences import apply_settings, check_setting
from pptx_forge.sync import Slide

EX = Path(__file__).resolve().parents[1] / "examples"


def gantt(**options):
    item = {
        "type": "gantt",
        "id": "g",
        "box": [10, 10, 256, 90],
        "label_width": 50,
        "unit": "day",
        "tasks": [
            {"id": "a", "name": "試作", "start": "2028-02-28", "end": "2028-03-01"}
        ],
        **options,
    }
    return {"version": 1, "slides": [{"objects": [item]}]}


def test_gantt_native_shapes_and_legend(tmp_path):
    spec = json.loads((EX / "gantt.json").read_text(encoding="utf8"))
    output = build(spec, tmp_path / "schedule.pptx")
    with ZipFile(output) as z:
        raw = z.read("ppt/slides/slide1.xml")
        assert not any(n.startswith("ppt/media/") for n in z.namelist())
    presets = {
        obj["id"]: node.getElementsByTagNameNS(A, "prstGeom")[0].getAttribute("prst")
        for obj, node, _ in Slide(raw).items
        if obj["type"] == "sp"
    }
    assert (
        presets["plan.task.spec.marker.1"]
        == presets["plan.legend.1.symbol"]
        == "triangle"
    )
    assert (
        presets["plan.task.design.marker.1"]
        == presets["plan.legend.0.symbol"]
        == "star5"
    )
    deck = Presentation(output)
    assert deck.find_shape(1, id="plan.tick.11")["text"] == "6/21"
    assert deck.find_shape(1, id="plan.task.spec.bar")["box_mm"][2] == pytest.approx(
        234 * 12 / 84, abs=0.0001
    )
    assert deck.find_shape(1, id="plan.task.decision.marker.1")["name"].endswith(
        "2027-06-23"
    )
    assert deck.layout({"slide": 1})["after"] == []


@pytest.mark.parametrize(
    ("symbol", "preset"),
    [
        ("triangle", "triangle"),
        ("star", "star5"),
        ("diamond", "diamond"),
        ("circle", "ellipse"),
        ("square", "rect"),
    ],
)
def test_gantt_override_and_leap_day(tmp_path, symbol, preset):
    spec = gantt()
    spec["slides"][0]["objects"][0]["tasks"][0]["markers"] = [
        {"date": "2028-02-29", "kind": "deadline", "symbol": symbol}
    ]
    path = build(spec, tmp_path / "out.pptx")
    deck = Presentation(path)
    assert deck.find_shape(1, id="g.tick.1")["text"] == "2/29"
    assert deck.find_shape(1, id="g.task.a.marker.1")["box_mm"][0] == 160
    with ZipFile(path) as z:
        xml = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert xml.findall(f".//{{{A}}}prstGeom")[-2].get("prst") == preset


def test_gantt_month_and_year_boundary(tmp_path):
    spec = gantt(
        unit="month",
        tasks=[{"name": "確認", "start": "2027-12-31", "end": "2028-01-01"}],
    )
    deck = Presentation(build(spec, tmp_path / "out.pptx"))
    assert deck.find_shape(1, id="g.tick.0")["text"] == "12月"
    assert deck.find_shape(1, id="g.tick.1")["text"] == "1月"
    assert deck.find_shape(1, id="g.task.1.bar")["box_mm"][2] == pytest.approx(
        200 * 2 / 62, abs=0.0001
    )


@pytest.mark.parametrize(
    "options",
    [
        {"tasks": []},
        {"tasks": [{"name": "不正", "start": "2027-02-29", "end": "2027-03-01"}]},
        {"start": "2028-03-01"},
        {"symbols": {"deadline": "no"}},
        {"tasks": [{"name": "重複", "markers": [{"date": "2028-02-29"}] * 2}]},
        {"tasks": [{"name": "逆順", "start": "2027-03-02", "end": "2027-03-01"}]},
        {"box": [10, 10, 250, 5]},
    ],
)
def test_bad_gantt(options):
    with pytest.raises(ValueError):
        validate(gantt(**options))


@pytest.fixture
def source(tmp_path):
    items = [
        {"type": "rect", "id": key, "name": "<" + key + ">", "box": box, "text": key}
        for key, box in [
            ("a", [10, 10, 30, 14]),
            ("b", [20, 15, 40, 14]),
            ("c", [100, 12, 30, 14]),
        ]
    ]
    return build({"version": 1, "slides": [{"objects": items}]}, tmp_path / "base.pptx")


def test_layout_plan_and_lock(source, tmp_path):
    deck = Presentation(source)
    request = {
        "slide": 1,
        "locked": ["a"],
        "operations": [
            {"action": "align", "edge": "top", "targets": ["a", "b", "c"]},
            {"action": "distribute", "targets": ["a", "b", "c"]},
        ],
    }
    report = deck.layout(request)
    assert report["before"] == [{"kind": "overlap", "targets": ["a", "b"]}]
    assert report["after"] == []
    out = tmp_path / "aligned.pptx"
    deck.plan(report["edits"]).save_as(out)
    revised = Presentation(out)
    assert revised.find_shape(1, id="b")["box_mm"] == [50, 10, 40, 14]
    assert revised.find_shape(1, id="b")["font_pt"] == [16]
    assert revised.layout(request)["edits"] == []
    request["locked"] = ["b"]
    with pytest.raises(ValueError, match="固定"):
        deck.layout(request)


def test_layout_cli_grid(source, tmp_path, monkeypatch, capsys):
    request = {
        "slide": 1,
        "operations": [
            {
                "action": "split",
                "region": [10, 10, 210, 80],
                "gap_mm": 10,
                "ratio": [1, 1],
                "names": ["left", "right"],
            },
            {
                "action": "grid",
                "region": "left",
                "columns": 2,
                "gap_mm": 10,
                "targets": ["a", "b"],
            },
            {
                "action": "stack",
                "region": "right",
                "direction": "vertical",
                "targets": ["c"],
            },
        ],
    }
    ops = tmp_path / "ops.json"
    ops.write_text(json.dumps(request), encoding="utf8")
    out = tmp_path / "out.pptx"
    html = tmp_path / "comparison.html"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "layout",
            str(source),
            "--request",
            str(ops),
            "--html",
            str(html),
            "-o",
            str(out),
        ],
    )
    assert main() == 0
    assert json.loads(capsys.readouterr().out)["after"] == []
    assert "&lt;a&gt;" in html.read_text(encoding="utf8")
    assert Presentation(out).find_shape(1, id="c")["box_mm"] == [120, 10, 30, 14]


def test_size_and_swapping(source, tmp_path):
    deck = Presentation(source)
    report = deck.layout(
        {
            "slide": 1,
            "operations": [
                {"action": "swap", "targets": ["a", "c"]},
                {"action": "match_size", "dimension": "width", "targets": ["a", "b"]},
                {"action": "move", "targets": ["b"], "move_mm": [30, 0]},
            ],
        }
    )
    out = tmp_path / "result.pptx"
    deck.plan(report["edits"]).save_as(out)
    assert Presentation(out).find_shape(1, id="b")["box_mm"] == [50, 15, 30, 14]


def test_layout_failure(source):
    deck = Presentation(source)
    with pytest.raises(ValueError, match="収まりません"):
        deck.layout(
            {
                "slide": 1,
                "operations": [
                    {
                        "action": "grid",
                        "targets": ["a", "b"],
                        "columns": 2,
                        "region": [0, 0, 30, 30],
                    }
                ],
            }
        )
    report = deck.layout(
        {
            "slide": 1,
            "operations": [{"action": "move", "targets": ["a"], "move_mm": [-20, 0]}],
        }
    )
    assert report["after"][0]["kind"] == "outside"
    with pytest.raises(ValueError, match="領域外"):
        deck.plan(report["edits"])

def test_marker_profile_and_overrides():
    defaults = {"milestone": "star", "deadline": "diamond"}
    check_setting("gantt.symbols", defaults)
    with pytest.raises(ValueError):
        check_setting("gantt.symbols", {"milestone": "unknown"})
    spec = gantt(symbols={"deadline": "square"})
    result = apply_settings(spec, {"gantt.symbols": defaults})
    assert result["slides"][0]["objects"][0]["symbols"] == {
        "milestone": "star",
        "deadline": "square",
    }
