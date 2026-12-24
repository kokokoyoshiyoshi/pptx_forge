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


def test_color_vision_adjacent_and_chart_series(tmp_path):
    from pptx_forge.preflight import color_vision_delta_e

    rg = color_vision_delta_e("#D62728", "#2CA02C")
    assert rg["normal"] > 50 and rg["deuteranopia"] < 12.0
    bp = color_vision_delta_e("#15599C", "#775799")
    assert bp["normal"] > 15 and bp["protanopia"] < 12.0 and bp["deuteranopia"] < 12.0

    # Adjacent red/green boxes and blue/purple boxes trigger CUD in visual_review only.
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "red",
                        "type": "rect",
                        "fill": "D62728",
                        "box": [10, 10, 40, 25],
                    },
                    {
                        "id": "green",
                        "type": "rect",
                        "fill": "2CA02C",
                        "box": [55, 10, 40, 25],
                    },
                    {
                        "id": "blue",
                        "type": "rect",
                        "fill": "15599C",
                        "box": [10, 60, 40, 25],
                    },
                    {
                        "id": "purple",
                        "type": "rect",
                        "fill": "775799",
                        "box": [55, 60, 40, 25],
                    },
                    {
                        "id": "chart_rg",
                        "type": "chart",
                        "kind": "column",
                        "box": [140, 10, 150, 100],
                        "colors": ["D62728", "2CA02C"],
                        "rows": [["項目", "A", "B"], ["X", 10, 20], ["Y", 15, 25]],
                    },
                ]
            }
        ],
    }
    page = inspect_deck(build(spec, tmp_path / "cud.pptx"))["pages"][0]
    assert page["issues"] == []
    cud = [item for item in page["visual_review"] if item["code"] == "color_vision"]
    assert any(
        item["source"] == "adjacent_shapes"
        and item["ids"] == ["red", "green"]
        and "D" in item["deficiencies"]
        for item in cud
    )
    assert any(
        item["source"] == "adjacent_shapes"
        and item["ids"] == ["blue", "purple"]
        and "P" in item["deficiencies"]
        and "D" in item["deficiencies"]
        for item in cud
    )
    assert any(
        item["source"] == "chart_series"
        and item["ids"] == ["chart_rg"]
        and "D" in item["deficiencies"]
        for item in cud
    )

    # Accessible Okabe-Ito pair does not trigger CUD warning.
    safe_spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "ok_blue",
                        "type": "rect",
                        "fill": "0072B2",
                        "box": [10, 10, 40, 25],
                    },
                    {
                        "id": "ok_orange",
                        "type": "rect",
                        "fill": "E69F00",
                        "box": [55, 10, 40, 25],
                    },
                ]
            }
        ],
    }
    safe_page = inspect_deck(build(safe_spec, tmp_path / "safe_cud.pptx"))["pages"][0]
    assert safe_page["issues"] == []
    assert not any(i["code"] == "color_vision" for i in safe_page["visual_review"])


def test_thin_line_warning_in_visual_review(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "thin_box",
                        "type": "rect",
                        "line_pt": 0.5,
                        "box": [10, 10, 50, 20],
                    },
                    {
                        "id": "thin_route",
                        "type": "route",
                        "line_pt": 0.25,
                        "points": [[10, 50], [100, 50]],
                    },
                    {
                        "id": "ok_box",
                        "type": "rect",
                        "line_pt": 1.5,
                        "box": [80, 10, 50, 20],
                    },
                    {
                        "id": "plain_text",
                        "type": "textbox",
                        "text": "枠なし",
                        "line_pt": 0.25,
                        "box": [150, 10, 50, 20],
                    },
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "lines.pptx")
    page = inspect_deck(path)["pages"][0]
    assert page["issues"] == []
    thin = [item for item in page["visual_review"] if item["code"] == "thin_line"]
    assert [item["ids"] for item in thin] == [["thin_box"], ["thin_route"]]
    assert [item["line_pt"] for item in thin] == [0.5, 0.25]
    # Disabling with min_line_pt=0 suppresses thin_line.
    disabled = inspect_deck(path, min_line_pt=0)["pages"][0]
    assert not any(item["code"] == "thin_line" for item in disabled["visual_review"])


def test_missing_alt_text_in_visual_review(tmp_path):
    import base64

    raw = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
    )
    (tmp_path / "pic.png").write_bytes(raw)
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "img1",
                        "type": "image",
                        "source": "pic.png",
                        "box": [10, 10, 40, 30],
                    },
                    {
                        "id": "tbl1",
                        "type": "table",
                        "box": [60, 10, 80, 30],
                        "rows": [["項目", "値"], ["A", "10"]],
                    },
                    {
                        "id": "cht1",
                        "type": "chart",
                        "kind": "column",
                        "box": [150, 10, 120, 70],
                        "rows": [["項目", "値"], ["A", 10], ["B", 20]],
                    },
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "alt.pptx", base_dir=tmp_path)
    page = inspect_deck(path)["pages"][0]
    assert page["issues"] == []
    alt_items = [item for item in page["visual_review"] if item["code"] == "alt_text"]
    assert [item["ids"] for item in alt_items] == [["img1"], ["tbl1"], ["cht1"]]

    # Adding descr / title / decorative attribute resolves each alt_text warning.
    labeled = tmp_path / "alt_labeled.pptx"
    with ZipFile(path) as src, ZipFile(labeled, "w") as out:
        for name in src.namelist():
            data = src.read(name)
            if name == "ppt/slides/slide1.xml":
                data = data.replace(
                    b'name="img1"',
                    'name="img1" descr="装置の模式図"'.encode(),
                    1,
                )
                data = data.replace(
                    b'name="tbl1"',
                    'name="tbl1" title="比較表"'.encode(),
                    1,
                )
                data = data.replace(
                    b'name="cht1"><a:extLst>',
                    b'name="cht1"><a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}">'
                    b'<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>'
                    b"</a:ext>",
                    1,
                )
            out.writestr(name, data)
    labeled_page = inspect_deck(labeled)["pages"][0]
    assert labeled_page["issues"] == []
    assert not any(
        item["code"] == "alt_text" for item in labeled_page["visual_review"]
    )
