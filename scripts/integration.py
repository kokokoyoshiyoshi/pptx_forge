"""Repeatable diagnostics for the bundled public examples only."""

import hashlib
import json
import os
import platform
import sys
import tempfile
import traceback
import warnings
from base64 import b64encode
from collections import Counter
from html import escape
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from make_template import make_template

ROOT = Path(__file__).resolve().parents[1]
EX = ROOT / "examples"
sys.path.insert(0, str(ROOT / "src"))
from pptx_forge import build, office
from pptx_forge.chart import CLASSIC, EXTENDED
from pptx_forge.drawing import TRACKING, require
from pptx_forge.package import NS
from pptx_forge.patch import patch
from pptx_forge.svg import convert_svg
from pptx_forge.sync import sync
from pptx_forge.template import Template

CASES = (
    "flow",
    "research",
    "combo",
    "charts",
    "template",
    "tower",
    "connectors",
    "patch",
)
TAGS = {
    "groups": "p:grpSp",
    "shapes": "p:sp",
    "lines": "p:cxnSp",
    "freeforms": "a:custGeom",
    "charts": "c:chart",
    "tables": "a:tbl",
    "pictures": "p:pic",
    "starts": "a:stCxn",
    "ends": "a:endCxn",
}


def read_spec(name):
    return json.loads((EX / f"{name}.json").read_text(encoding="utf8"))


CHART_KINDS = sorted(CLASSIC) + sorted(EXTENDED)


def chart_example(kind):
    rows = [["地域", "前年", "今年"], ["北", 32, 25], ["南", 20, 48], ["西", 48, 27]]
    options: dict = {}
    if kind in ("pie", "pie_3d", "doughnut"):
        rows = [r[:2] for r in rows]
        options["data_labels"] = "percent"
    elif kind in ("scatter", "bubble"):
        rows = [["X", "Y", "Size"], [2, 3, 4], [4, 4, 7], [8, 1, 5]]
    elif kind == "combo":
        options.update(
            series={
                "前年": {"kind": "column"},
                "今年": {"kind": "line", "axis": "right"},
            },
            right_max=60,
            y_min=0,
            y_major=10,
        )
    elif kind == "stock":
        rows = [
            ["日", "始値", "高値", "安値", "終値"],
            ["01", 10, 20, 8, 14],
            ["02", 14, 24, 10, 12],
            ["03", 12, 20, 11, 18],
        ]
    elif kind in ("treemap", "sunburst"):
        rows = [
            ["地域", "製品", "数量"],
            ["東", "A", 15],
            ["東", "B", 30],
            ["西", "C", 40],
            ["西", "D", 15],
        ]
    elif kind == "waterfall":
        rows = [
            ["項目", "金額"],
            ["期首", 120],
            ["売上", 50],
            ["費用", -20],
            ["期末", 150],
        ]
        options["subtotals"] = [0, 3]
    elif kind == "histogram":
        rows = [["ID", "得点"]] + [
            [str(i), v]
            for i, v in enumerate(
                [1, 3, 5, 6, 7, 1, 4, 6, 5, 5, 5, 8, 9, 9, 5, 4, 4, 5, 4, 6]
            )
        ]
        options["bin_count"] = 5
    elif kind == "box_whisker":
        rows = [["試験", "A", "B"]] + [
            ["測定", i, i * 2] for i in [3, 4, 4, 6, 7, 8, 8, 9, 18]
        ]
    return {
        "objects": [
            {
                "type": "textbox",
                "id": "title",
                "box": [15, 5, 300, 18],
                "text": kind,
                "font_pt": 25,
                "bold": True,
            },
            {
                "type": "chart",
                "id": "plot",
                "kind": kind,
                "rows": rows,
                "box": [20, 25, 295, 150],
                **options,
            },
        ]
    }


def generate(name, folder):
    target = folder / "before.pptx"
    if name == "charts":
        spec = {"version": 1, "slides": [chart_example(k) for k in CHART_KINDS]}
        (folder / "charts.json").write_text(
            json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf8"
        )
    elif name == "tower":
        spec = convert_svg(EX / "tower.svg")
    elif name == "patch":
        source = build(read_spec("connectors"), folder / "original.pptx")
        snapshot = folder / "live.json"
        sync(source, snapshot)
        changes = patch(source, snapshot, EX / "move-test.json", target)["changes"]
        require(
            {d["key"][1] for d in changes} == {"test", "to-test", "to-report"},
            "Unexpected patch targets",
        )
        sync(target, folder / "moved.json", source)
        return target
    else:
        spec = read_spec(name)
    if name == "template":
        template = folder / "brand.pptx"
        make_template(template)
        original = template.read_bytes()
        build(spec, target, base_dir=EX, template=template)
        require(original == template.read_bytes(), "Template changed")
    else:
        build(spec, target, base_dir=EX)
    return target


def inspect_deck(path):
    deck = Template(path)
    slides = []
    for page in office.slide_parts(path):
        counts = {k: len(page.findall(".//" + tag, NS)) for k, tag in TAGS.items()}
        counts["charts"] += len(page.findall(".//cx:chart", NS))
        ids = sorted(
            (n.get("id", ""), n.get("segment", ""))
            for n in page.iter("{" + TRACKING + "}identity")
        )
        slides.append({"counts": counts, "ids": ids})
    books = [
        v
        for k, v in deck.parts.items()
        if k.startswith("ppt/embeddings/") and k.lower().endswith(".xlsx")
    ]
    for data in books:
        with ZipFile(BytesIO(data)) as book:
            require(
                "xl/workbook.xml" in book.namelist() and book.testzip() is None,
                "Invalid embedded workbook",
            )
    return {"slides": slides, "workbooks": len(books)}


def check_case(name, state):
    require(any(p["ids"] for p in state["slides"]), "Missing tracking IDs")
    pages = {"charts": len(CHART_KINDS), "template": 3}.get(name, 1)
    require(
        len(state["slides"]) == pages,
        "Unexpected slide count",
    )
    counts = Counter()
    for page in state["slides"]:
        counts.update(page["counts"])
    expected = {
        "flow": {"groups": 6, "lines": 6, "shapes": 9, "starts": 0, "ends": 0},
        "research": {"charts": 1, "tables": 1},
        "combo": {"charts": 1},
        "charts": {"charts": len(CHART_KINDS)},
        "template": {"charts": 1, "tables": 1},
        "tower": {"freeforms": 1, "groups": 5, "lines": 7},
        "connectors": {"starts": 2, "ends": 2, "lines": 2},
        "patch": {"starts": 2, "ends": 2, "lines": 2},
    }
    for key, value in expected[name].items():
        require(counts[key] == value, f"{key}: expected {value}, got {counts[key]}")
    require(counts["charts"] == state["workbooks"], "Embedded workbook count mismatch")


def compare(before, after):
    require(
        [p["counts"] for p in before["slides"]]
        == [p["counts"] for p in after["slides"]],
        "Native object counts changed",
    )
    require(
        before["workbooks"] == after["workbooks"], "Embedded workbook count changed"
    )
    require(
        [p["ids"] for p in before["slides"]] == [p["ids"] for p in after["slides"]],
        "Tracking IDs changed",
    )


def run_case(name, folder, engine, row):
    row["stage"] = "generate"
    folder.mkdir()
    deck = generate(name, folder)
    row["stage"] = "inspect"
    state = inspect_deck(deck)
    row["before"] = state
    check_case(name, state)
    digest = hashlib.sha256(deck.read_bytes()).hexdigest()
    if engine == "powerpoint":
        row["stage"] = "save-reopen"
        saved = folder / "saved.pptx"
        row["office"] = office.powerpoint("roundtrip", deck, "-Destination", str(saved))
        row["stage"] = "compare"
        require(
            hashlib.sha256(deck.read_bytes()).hexdigest() == digest, "Original changed"
        )
        row["after"] = inspect_deck(saved)
        sync(saved, folder / "changes.json", deck)
        deck = saved
    row["stage"] = "preview"
    output = folder / "preview"
    report = office.preview(deck, output, engine)
    row["preview"] = report
    require(report["renderer"] == engine, "Unexpected renderer")
    for i in range(1, report["pages"] + 1):
        width, height = office.png_dimensions(output / f"slide_{i:02}.png")
        require(width == 1600 and abs(height - 900) <= 1, f"PNG size {width}x{height}")
    if engine == "powerpoint":
        row["stage"] = "compare"
        compare(state, row["after"])


def check_movement(run):
    exe = (
        Path(os.environ.get("SystemRoot", "C:/Windows"))
        / "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    result = office.run_command(
        [
            str(exe),
            "-NoProfile",
            "-NonInteractive",
            "-STA",
            "-File",
            str(ROOT / "scripts/check_connectors.ps1"),
            "-PythonExe",
            sys.executable,
            "-OutputRoot",
            str(run),
        ]
    )
    require("PASS:" in result, "Missing connector test result")
    return result


def write_gallery(run, report):
    """Standalone HTML containing public sample previews and escaped diagnostics."""
    mode = (
        "PowerPoint 実機検査"
        if report["engine"] == "powerpoint"
        else "LibreOffice 代替検査"
    )
    counts = report["summary"]
    html = [
        """<!doctype html><html lang="ja"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>pptx_forge 検証結果</title>
<style>
body{margin:auto;padding:3vw;max-width:1100px;background:#eef3f6;color:#17335a;font:16px/1.6 'Meiryo UI',sans-serif}
article{background:white;margin:18px 0;padding:16px;border-radius:8px}
h1{font-size:1.55rem}h2{font-size:1.1rem;margin:0}
strong{color:#006b65}.FAIL{color:#b22424}.SKIP{color:#616971}
img{width:100%;border:1px solid #d0d7de;margin-top:12px}pre{white-space:pre-wrap;overflow-wrap:anywhere}
</style><body>""",
        f"<h1>{mode}</h1>",
        "　".join(
            f'<strong class="{s}">{s} {counts.get(s, 0)}</strong>'
            for s in ("PASS", "FAIL", "SKIP")
        ),
        "<p>自動検査の結果です。文字切れ・重なり・保存後の再編集は別途確認してください。</p>",
    ]
    for row in report["results"]:
        case = row["case"]
        status = row["status"]
        html.append(
            f'<article><h2><strong class="{status}">{status}</strong>　{escape(case)}　{escape(row["stage"])}</h2>'
        )
        if row.get("error"):
            html.append("<pre>" + escape(row["error"]) + "</pre>")
        for warning in row.get("preview", {}).get("warnings", []):
            html.append("<p>" + escape(warning) + "</p>")
        if row.get("warnings"):
            html.append(
                "<details><summary>変換時の注意</summary><pre>"
                + escape("\n".join(row["warnings"]))
                + "</pre></details>"
            )
        paths = (
            run.glob("connections-*/after.png")
            if case == "powerpoint-move"
            else (run / case / "preview").glob("slide_*.png")
        )
        for image in sorted(paths):
            data = b64encode(image.read_bytes()).decode("ascii")
            html.append(
                f'<img alt="{escape(image.name)}" src="data:image/png;base64,{data}">'
            )
        html.append("</article>")
    (run / "report.html").write_text(
        "\n".join(html) + "</body></html>", encoding="utf8"
    )


def suite(engine, base=None):
    base = base or ROOT / "outputs"
    base.mkdir(exist_ok=True, parents=True)
    run = Path(tempfile.mkdtemp(prefix="suite-", dir=base))
    print("診断先", run, flush=True)
    rows = []
    report = {
        "engine": engine,
        "platform": platform.platform(),
        "python": platform.python_version(),
        "manual_review": "pending",
        "results": rows,
    }
    for name in (*CASES, "powerpoint-move"):
        row: dict = {"case": name, "stage": "start", "status": "RUNNING"}
        rows.append(row)
        with warnings.catch_warnings(record=True) as observed:
            warnings.simplefilter("always")
            try:
                if name == "powerpoint-move":
                    if engine != "powerpoint":
                        row.update(status="SKIP", stage="Windows only")
                    else:
                        row["stage"] = "move-reopen"
                        row["output"] = check_movement(run)
                else:
                    run_case(name, run / name, engine, row)
                if row["status"] != "SKIP":
                    row.update(status="PASS", stage="complete")
            except Exception as exc:  # noqa: BLE001 - isolate independent diagnostics
                row["traceback"] = traceback.format_exc()
                row.update(status="FAIL", error=f"{type(exc).__name__}: {exc}")
            row["warnings"] = [str(w.message) for w in observed]
        line = f"{name} {row['status']} {row['stage']} {row.get('error', '')}"
        print(line, flush=True)
        with (run / "check.log").open("a", encoding="utf8") as log:
            print(line, file=log)
        report["summary"] = dict(Counter(r["status"] for r in rows))
        (run / "report.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf8"
        )
    write_gallery(run, report)
    print(run / "report.html")
    return 1 if report["summary"].get("FAIL") else 0
