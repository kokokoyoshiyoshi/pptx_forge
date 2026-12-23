import json
import sys
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import validate
from pptx_forge.cli import main
from pptx_forge.mermaid import convert_gantt

EX = Path(__file__).resolve().parents[1] / "examples/gantt.mmd"


def chart(text, **options):
    spec = convert_gantt(text, **options)
    validate(spec)
    return spec["slides"][0]["objects"][1]


def test_window():
    g = chart(EX.read_text(encoding="utf8"), start="2027-04-01", end="2027-05-10")
    rows = {t["id"]: t for t in g["tasks"]}
    assert list(rows) == ["design", "review", "parts", "make", "test"]
    assert rows["design"]["start"] == "2027-04-01"
    assert rows["make"]["start"] == "2027-04-26"
    assert rows["test"]["start"] == rows["test"]["end"] == "2027-05-10"
    assert g["unit"] == "week"


def test_midpoint_and_end_boundary():
    g = chart("""```mermaid
gantt
%% comment
A :a, 2028-02-28, 2028-03-01
B :1d
C :milestone, after a, 3d
D :2028-02-27, until a
```""")
    a, b, c, d = g["tasks"]
    assert a["end"] == "2028-02-29"
    assert b["start"] == b["end"] == "2028-03-01"
    assert c["markers"][0]["date"] == "2028-03-02"
    assert d["end"] == "2028-02-27"
    assert g["unit"] == "day"


def test_pages():
    spec = convert_gantt("gantt\nA :2027-01-01, 1d\n" + "B :1w\n" * 16)
    validate(spec)
    a, b = [s["objects"][1] for s in spec["slides"]]
    assert a["start"] == b["start"] and a["end"] == b["end"]
    assert a["unit"] == "month"
    assert len(b["tasks"]) == 2


@pytest.mark.parametrize(
    "line",
    [
        "A :1d",
        "A :after z, 1w",
        "A :2027-02-29, 0d",
        "A :2027-01-01, 3h",
        "excludes weekends",
        "dateFormat DD-MM-YYYY",
        "A :a, 2027-01-01, 1d\nB :a, after a, 1d",
    ],
)
def test_invalid(line):
    with pytest.raises(ValueError, match="行目"):
        convert_gantt("gantt\n" + line)


def test_no_visible_tasks():
    with pytest.raises(ValueError, match="表示期間内"):
        convert_gantt(EX.read_text(encoding="utf8"), start="2028-01-01")


def test_cli(tmp_path, monkeypatch):
    for ext in ("json", "pptx"):
        out = tmp_path / ("test." + ext)
        monkeypatch.setattr(
            sys,
            "argv",
            [
                "pptx-forge",
                "import-gantt",
                str(EX),
                "--start",
                "2027-04-01",
                "--end",
                "2027-05-31",
                "--milestone",
                "star",
                "--deadline",
                "triangle",
                "-o",
                str(out),
            ],
        )
        assert main() == 0
    spec = json.loads((tmp_path / "test.json").read_text(encoding="utf8"))
    assert (
        spec["slides"][0]["objects"][1]["tasks"][-2]["markers"][0]["kind"] == "deadline"
    )
    with ZipFile(tmp_path / "test.pptx") as z:
        raw = z.read("ppt/slides/slide1.xml")
        assert b"star5" in raw and b"triangle" in raw
        assert not any(p.startswith("ppt/media/") for p in z.namelist())
    with pytest.raises(SystemExit):
        main()


def test_year_cli(tmp_path, monkeypatch):
    out = tmp_path / "year.json"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "import-gantt",
            str(EX.with_name("year.mmd")),
            "--start-month",
            "2027-04",
            "--milestone",
            "star",
            "-o",
            str(out),
        ],
    )
    assert main() == 0
    charts = [
        s["objects"][1] for s in json.loads(out.read_text(encoding="utf8"))["slides"]
    ]
    assert len(charts) == 17
    assert [c["unit"] for c in charts] == ["month"] + ["week"] * 4 + ["day"] * 12
    assert charts[0]["tasks"][0]["start"] == "2027-04-01"
    assert charts[0]["tasks"][-1]["end"] == "2028-03-31"
    assert charts[4]["start"] == "2028-01-01"
    assert charts[-2]["end"] == "2028-02-29"
    assert all(c["symbols"]["milestone"] == "star" for c in charts)


def test_october_sparse():
    spec = convert_gantt(
        "gantt\nA :a, 2027-09-30, 1d\nB :milestone, after a, 0d\nC :2027-12-31, 2d",
        start_month="2027-10",
    )
    validate(spec)
    slides = spec["slides"]
    assert len(slides) == 6
    year, q1, q2, oct_chart, dec, jan = [s["objects"][1] for s in slides]
    assert year["end"] == "2028-09-30"
    assert q1["end"] == dec["tasks"][0]["end"] == "2027-12-31"
    assert q2["start"] == jan["tasks"][0]["start"] == "2028-01-01"
    assert oct_chart["tasks"][0]["markers"][0]["date"] == "2027-10-01"


@pytest.mark.parametrize(
    "options",
    [
        {"start_month": "2027-00"},
        {"start_month": "2027-4"},
        {"start_month": "2027-01", "unit": "day"},
        {"start_month": "2028-04"},
    ],
)
def test_invalid_year(options):
    with pytest.raises(ValueError):
        convert_gantt(EX.read_text(encoding="utf8"), **options)


def test_status_cli(tmp_path, monkeypatch):
    from datetime import date

    out = tmp_path / "report.json"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "import-gantt",
            str(EX.with_name("year.mmd")),
            "--start-month",
            "2027-04",
            "--status",
            str(EX.with_name("status.json")),
            "--today",
            "-o",
            str(out),
        ],
    )
    assert main() == 0
    slides = json.loads(out.read_text(encoding="utf8"))["slides"]
    assert len(slides) == 17
    assert slides[0]["objects"][1]["today"] == date.today().isoformat()
    july = slides[8]["objects"][1]
    design = july["tasks"][0]
    assert design["id"] == "design" and "start" not in design
    assert design["actual"] == {"start": "2027-07-01", "end": "2027-07-10"}
    assert design["progress"] == 100


def test_comparison_geometry():
    from pptx_forge.drawing import UNITS
    from pptx_forge.gantt import gantt_shapes

    status = {
        "a": {"progress": 0, "actual": {"start": "2028-02-29", "end": "2028-03-01"}}
    }
    g = chart("gantt\nA :a, 2028-02-28, 2d", status=status, today="2028-02-29")
    shapes = {s["id"]: s for s in gantt_shapes(g, UNITS["mm"])}
    items = {s["id"]: s for s in shapes["plan.task.a"]["children"]}
    assert items["plan.task.a.progress"]["text"] == "0%"
    x, y, w, h = items["plan.task.a.bar"]["box"]
    a, b, c, _ = items["plan.task.a.actual"]["box"]
    assert c == w and a == pytest.approx(x + w / 2) and b > y + h
    assert shapes["plan.today"]["points"][0][0] == pytest.approx(x + w * 0.75)
    g["today"] = "2028-03-02"
    assert all(s["id"] != "plan.today" for s in gantt_shapes(g, UNITS["mm"]))


@pytest.mark.parametrize(
    "status",
    [
        {"a": {"progress": 101}},
        {"a": {"progress": -1}},
        {"a": {"progress": True}},
        {"missing": {"progress": 30}},
        {"a": {"actual": {"start": "2027-04-02", "end": "2027-04-01"}}},
        {"a": {"actual": {"start": "2027-04-01"}}},
    ],
)
def test_invalid_status(status):
    with pytest.raises(ValueError):
        convert_gantt("gantt\nA :a, 2027-04-01, 2d", status=status)


def test_delay_cli(tmp_path, monkeypatch):
    path = tmp_path / "delays.json"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "import-gantt",
            str(EX.with_name("year.mmd")),
            "--start-month",
            "2027-04",
            "--delays",
            "--today",
            "2027-10-10",
            "--status",
            str(EX.with_name("status.json")),
            "-o",
            str(path),
        ],
    )
    assert main() == 0
    slides = json.loads(path.read_text(encoding="utf8"))["slides"]
    assert len(slides) == 18
    rows = slides[-1]["objects"][2]["rows"][1:]
    assert rows[0][1:5] == ["完了遅延", "2027-04-30", "2027-05-08", "8日"]
    assert rows[2][1:5] == ["期限超過", "2027-09-30", "2027-10-10", "10日"]
    assert rows[3][1:] == ["後続影響", "2027-12-14", "2027-12-24", "10日", "試作品製作"]
    assert rows[5][0:5] == ["量産判定", "後続影響", "2028-03-01", "2028-03-11", "10日"]
    assert slides[0]["objects"][1]["tasks"][4]["end"] == "2027-09-30"


def test_delay_parallel_and_clipping():
    text = """gantt
A :a, 2027-01-01, 2d
B :b, 2027-01-01, 5d
C :c, after a b, 2d
D :2d
E :e, after c, 1d
F :f, 2027-01-09, 1d"""
    status = {
        "a": {"progress": 100, "actual": {"start": "2027-01-01", "end": "2027-01-07"}},
        "e": {"progress": 50},
    }
    spec = convert_gantt(
        text, start="2027-01-08", status=status, today="2027-01-08", delays=True
    )
    validate(spec)
    rows = spec["slides"][-1]["objects"][2]["rows"][1:]
    assert [(r[0], r[4], r[5]) for r in rows] == [
        ("A", "5日", "—"),
        ("C", "2日", "A"),
        ("D", "2日", "C"),
    ]


def test_delays_no_false_positives():
    spec = convert_gantt(
        "gantt\nA :a, 2027-01-01, 2d\nB :2026-12-31, 1d",
        today="2027-01-02",
        status={"a": {"progress": 0}},
        delays=True,
    )
    assert spec["slides"][-1]["objects"][2]["id"] == "empty"
    validate(spec)


def test_delay_pagination():
    spec = convert_gantt(
        "gantt\nA :a, 2027-01-01, 1d\n" + "B :1d\n" * 8,
        today="2027-01-02",
        status={"a": {"progress": 20}},
        delays=True,
    )
    validate(spec)
    assert [len(s["objects"][2]["rows"]) for s in spec["slides"][1:]] == [9, 2]


@pytest.mark.parametrize(
    "status",
    [
        None,
        {"a": {"actual": {"start": "2027-01-01", "end": "2027-01-01"}}},
        {
            "a": {
                "progress": 100,
                "actual": {"start": "2027-01-01", "end": "2027-01-03"},
            }
        },
    ],
)
def test_bad_delays(status):
    with pytest.raises(ValueError):
        convert_gantt(
            "gantt\nA :a, 2027-01-01, 1d",
            status=status,
            delays=True,
            today="2027-01-02",
        )
