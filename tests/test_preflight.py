import json
import sys
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import build
from pptx_forge.cli import main
from pptx_forge.preflight import inspect_deck, viewer

EX = Path(__file__).resolve().parents[1] / "examples"


def test_preflight_json(tmp_path, monkeypatch):
    html = tmp_path / "view.html"
    report = tmp_path / "report.json"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "preflight",
            str(EX / "diagrams.json"),
            "-o",
            str(html),
            "--report",
            str(report),
        ],
    )
    assert main() == 0
    pages = json.loads(report.read_text(encoding="utf8"))["pages"]
    assert [p["slide"] for p in pages] == [1, 2, 3, 4]
    assert all(p["issues"] == [] for p in pages)
    assert all(p["text_checks"][0]["target_usage"] == 0.85 for p in pages)
    assert "開発責任者" in html.read_text(encoding="utf8")
    with pytest.raises(SystemExit):
        main()


def test_text_checks(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "g",
                        "type": "group",
                        "children": [
                            {
                                "id": "a",
                                "type": "rect",
                                "text": "評価結果",
                                "font_pt": 9,
                                "fill": "AAAAAA",
                                "color": "BBBBBB",
                                "box": [10, 10, 50, 20],
                            },
                            {
                                "id": "b",
                                "type": "rect",
                                "text": "注記" * 20,
                                "box": [55, 10, 30, 10],
                            },
                            {
                                "id": "c",
                                "type": "textbox",
                                "text": "工程",
                                "align": "left",
                                "box": [10, 60, 100, 15],
                            },
                            {
                                "id": "d",
                                "type": "textbox",
                                "text": "進捗",
                                "box": [65, 60, 40, 15],
                            },
                        ],
                    }
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "checks.pptx")
    page = inspect_deck(path)["pages"][0]
    assert [item["code"] for item in page["issues"]] == ["overlap"]
    issues = page["issues"] + page["visual_review"]
    assert {i["code"] for i in issues} == {"small", "overflow", "contrast", "overlap"}
    assert [i["ids"] for i in issues if i["code"] == "overlap"] == [["a", "b"]]
    assert "small" not in [
        i["code"] for i in inspect_deck(path, 9)["pages"][0]["visual_review"]
    ]


def test_external_geometry_and_html_escaping(tmp_path):
    text = "</script><script>alert(1)</script>"
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {"type": "rect", "id": "a", "box": [0, 10, 150, 30], "text": text},
                    {"type": "rect", "id": "b", "box": [20, 50, 100, 30]},
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "source.pptx")
    moved = tmp_path / "moved.pptx"
    with ZipFile(path) as src, ZipFile(moved, "w") as out:
        for part in src.namelist():
            raw = src.read(part)
            if part == "ppt/slides/slide1.xml":
                raw = raw.replace(b'<a:off x="0"', b'<a:off x="-36000"', 1).replace(
                    b"<a:xfrm>", b'<a:xfrm rot="60000">', 2
                )
                raw = raw.replace(b'<a:xfrm rot="60000">', b"<a:xfrm>", 1)
            out.writestr(part, raw)
    report = inspect_deck(moved)
    assert {i["code"] for i in report["pages"][0]["issues"]} == {"outside"}
    assert {i["code"] for i in report["pages"][0]["visual_review"]} == {"partial"}
    html = viewer(report, text)
    assert html.count("</script>") == 1 and "&lt;/script&gt;" in html


def test_table_and_chart(tmp_path):
    spec = json.loads((EX / "research.json").read_text(encoding="utf8"))
    path = build(spec, tmp_path / "table.pptx", base_dir=EX)
    page = inspect_deck(path)["pages"][0]
    assert "温度" in page["svg"]
    assert "グラフは外枠のみ表示" in [i["message"] for i in page["visual_review"]]


def test_preview_avoids_exposing_cropped_pixels(tmp_path):
    import base64

    raw = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
    (tmp_path / "photo.png").write_bytes(base64.b64decode(raw))
    obj = {
        "id": "photo",
        "type": "image",
        "box": [20, 30, 40, 40],
        "source": "photo.png",
    }
    spec = {
        "version": 1,
        "slides": [{"objects": [obj]}, {"objects": [{**obj, "crop": [20, 0, 0, 0]}]}],
    }
    pages = inspect_deck(build(spec, tmp_path / "images.pptx", base_dir=tmp_path))[
        "pages"
    ]
    assert raw in pages[0]["svg"] and raw not in pages[1]["svg"]
    assert pages[1]["visual_review"][0]["code"] == "partial"


@pytest.mark.parametrize(
    ("usage", "risk"), [(0.97, 5), (0.93, 10), (0.88, 15), (0.82, None)]
)
def test_safety_margin(tmp_path, usage, risk):
    width = 5.08 + 10 * 16 * 25.4 / 72 / usage
    item = {
        "id": "a",
        "type": "rect",
        "text": "あ" * 10,
        "font_pt": 16,
        "box": [10, 10, width, 25],
    }
    spec = {"version": 1, "slides": [{"objects": [item]}]}
    page = inspect_deck(build(spec, tmp_path / "risk.pptx"))["pages"][0]
    assert not page["issues"]
    issue = page["visual_review"][0]
    assert issue["code"] == ("wrap_risk" if risk else "width_usage")
    assert issue["wrap_risk_pct"] == risk
    assert issue["width_usage"] == pytest.approx(usage, abs=0.0001)
    assert issue["recommended_width_mm"] == 75.7
    item["box"][2] = issue["recommended_width_mm"]
    assert not inspect_deck(build(spec, tmp_path / "fixed.pptx"))["pages"][0][
        "visual_review"
    ]


def test_gap_and_explicit_breaks(tmp_path):
    obj = {"id": "a", "type": "rect", "text": "行１\n行２", "box": [10, 10, 50, 10]}
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    obj,
                    {**obj, "id": "b", "text": "B", "box": [60.5, 10, 50, 10]},
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "margin.pptx")
    page = inspect_deck(path, min_gap=2)["pages"][0]
    first, second = page["visual_review"][0], page["issues"][0]
    assert first["code"] == "overflow" and first["width_alone_insufficient"]
    assert second["code"] == "gap" and second["extra_gap_mm"] == 1.5
    assert second["axis"] == "x"
    assert not inspect_deck(path)["pages"][0]["issues"]
    with pytest.raises(ValueError):
        inspect_deck(path, min_gap=-1)


def test_table_margin(tmp_path):
    item = {
        "type": "table",
        "id": "tbl",
        "box": [5, 10, 130, 40],
        "font_pt": 16,
        "rows": [["項目", "比較"], ["あ" * 10, "B"]],
    }
    path = build(
        {"version": 1, "slides": [{"objects": [item]}]}, tmp_path / "cells.pptx"
    )
    page = inspect_deck(path)["pages"][0]
    assert not page["issues"]
    issue = page["visual_review"][0]
    assert issue["cell"] == "A2" and issue["target_usage"] == 0.85
    assert issue["boxes"] == [[5, 30, 65, 20]]


def test_expansion_accounts_for_both_neighbors(tmp_path):
    target = {
        "type": "rect",
        "id": "test",
        "text": "あ" * 10,
        "font_pt": 16,
        "box": [18, 40, 63, 24],
    }
    neighbor = {"type": "rect", "id": "next", "text": "確認", "box": [81.5, 40, 50, 24]}
    objects = [target, neighbor]
    spec = {"version": 1, "slides": [{"objects": objects}]}

    def check(name):
        return inspect_deck(build(spec, tmp_path / name))["pages"][0]

    candidate = check("original.pptx")["visual_review"][0]
    assert candidate["right_mm"] == 0.5
    x = candidate["suggested_x_mm"]
    width = candidate["recommended_width_mm"]
    assert x >= 0 and x + width <= 81.5
    target["box"] = [x, 40, width, 24]
    fixed = check("fixed.pptx")
    assert not fixed["issues"] and not fixed["visual_review"]
    target["box"] = [18, 40, 63, 24]
    objects.append({"type": "rect", "id": "left", "box": [0, 40, 17, 24]})
    blocked = check("blocked.pptx")
    assert "recommended_width_mm" not in blocked["visual_review"][0]
    assert "recommended_width_mm" not in blocked["text_checks"][0]


def test_transparent_overlap_needs_visual_review(tmp_path):
    obj = {"type": "textbox", "text": "確認", "id": "a", "box": [20, 20, 80, 20]}
    spec = {"version": 1, "slides": [{"objects": [obj, {**obj, "id": "b"}]}]}
    page = inspect_deck(build(spec, tmp_path / "text.pptx"))["pages"][0]
    assert not page["issues"]
    assert page["visual_review"][0]["code"] == "overlap"
