import base64
import json
import shutil
import subprocess
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, validate
from pptx_forge.cli import review
from pptx_forge.data import S, read_excel, select, workbook
from pptx_forge.package import NS

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
)


def single(**options):
    obj = {
        "type": "chart",
        "id": "test",
        "box": [10, 10, 170, 120],
        "rows": [["x", "y"], [1, 2], [2, 4]],
        **options,
    }
    if "source" in options:
        obj.pop("rows")
    return {"version": 1, "slides": [{"objects": [obj]}]}


def load(name):
    return json.loads((EXAMPLES / name).read_text(encoding="utf-8"))


def test_series_and_table(tmp_path):
    path = build(load("research.json"), tmp_path / "example.pptx", base_dir=EXAMPLES)
    with ZipFile(path) as z:
        assert all(b"EXCLUDED" not in z.read(n) for n in z.namelist())
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert len(slide.findall(".//a:tc", NS)) == 15
        assert (
            slide.find(
                ".//a:graphicData[@uri='http://schemas.openxmlformats.org/drawingml/2006/table']/a:tbl",
                NS,
            )
            is not None
        )
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert len(chart.findall(".//c:scatterChart/c:ser", NS)) == 2
        assert (
            chart.findtext(".//c:yVal/c:numRef/c:f", namespaces=NS) == "Data!$B$2:$B$5"
        )
        assert all(
            b'TargetMode="External"' not in z.read(f)
            for f in z.namelist()
            if f.endswith(".rels")
        )
        with ZipFile(BytesIO(z.read("ppt/embeddings/data1_1.xlsx"))) as x:
            sheet = x.read("xl/worksheets/sheet1.xml")
            assert b"EXCLUDED" not in sheet and b"research.csv" not in sheet
            assert len(ET.fromstring(sheet).findall(f".//{{{S}}}c")) == 15


def test_combo_and_error_bars(tmp_path):
    with ZipFile(build(load("combo.json"), tmp_path / "combo.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert len(chart.findall(".//c:ser", NS)) == 2
        assert [x.get("val") for x in chart.findall(".//c:lineChart/c:axId", NS)] == [
            "3",
            "4",
        ]
        assert {x.get("val") for x in chart.findall(".//c:valAx/c:axPos", NS)} == {
            "l",
            "r",
        }
        for direction in ["plus", "minus"]:
            assert (
                chart.findtext(
                    f".//c:errBars/c:{direction}/c:numRef/c:f", namespaces=NS
                )
                == "Data!$D$2:$D$5"
            )


def test_sparse_excel_headers_keep_later_columns(tmp_path):
    path = tmp_path / "sparse.xlsx"
    data = workbook([["月", "出荷数", "補足"], ["4月", 120, "a"], ["5月", 150, "b"]])
    with ZipFile(BytesIO(data)) as source, ZipFile(path, "w") as out:
        for part in source.namelist():
            raw = source.read(part)
            if part == "xl/worksheets/sheet1.xml":
                sheet = ET.fromstring(raw)
                for row in sheet.iter(f"{{{S}}}row"):
                    for cell in list(row):
                        address = cell.attrib["r"]
                        if address in {"A1", "C1", "C2"}:
                            row.remove(cell)
                        elif address == "C3":
                            cell.set("r", "AA3")
                raw = ET.tostring(sheet)
            out.writestr(part, raw)

    with ZipFile(path) as archive:
        assert read_excel(archive, None) == [
            [None, "出荷数", None],
            ["4月", "120", None],
            ["5月", "150", "b"],
        ]
    source_spec = {"source": path.name, "columns": ["出荷数"]}
    assert select(source_spec, tmp_path) == [["出荷数"], ["120"], ["150"]]
    with pytest.raises(ValueError):
        select({**source_spec, "columns": ["月"]}, tmp_path)


@pytest.mark.parametrize("ext", ["xlsx", "tsv", "md", "json", "csv"])
def test_sources_and_history(tmp_path, ext, monkeypatch):
    rows = [["x", "y", "不要"], ["A", 42, "SECRET"]]
    path = tmp_path / ("data." + ext)
    if ext == "xlsx":
        path.write_bytes(workbook(rows))
    elif ext == "md":
        path.write_text("|x|y|不要|\n|---|---|---|\n|A|42|SECRET|", encoding="utf-8")
    elif ext == "json":
        path.write_text(json.dumps(rows), encoding="utf-8")
    else:
        path.write_text(
            "x,y,不要\nA,42,SECRET".replace(",", "," if ext == "csv" else "\t"),
            encoding="utf-8",
        )
    data = single(source=path.name, columns=["x", "y"])
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps(data), encoding="utf-8")
    monkeypatch.setattr("pptx_forge.cli.preview", lambda *args: {"renderer": "none"})
    folder = Path(review(spec, tmp_path / "project", "auto")["deck"]).parent
    path.unlink()
    frozen = (folder / "spec.json").read_text(encoding="utf-8")
    assert "SECRET" not in frozen and "source" not in frozen
    with ZipFile(build(json.loads(frozen), tmp_path / "again.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert float(chart.findtext(".//c:val//c:pt/c:v", "", NS) or "nan") == 42


@pytest.mark.parametrize(
    "kind", ["line", "column", "stacked_column", "bar", "stacked_bar", "scatter"]
)
def test_chart_kinds(kind, tmp_path):
    with ZipFile(build(single(kind=kind, log_y=True), tmp_path / "log.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert chart.find(".//c:logBase[@val='10']", NS) is not None


@pytest.mark.parametrize(
    "options",
    [
        {"kind": "scatter", "rows": [["x", "y"], ["missing", 1]]},
        {"kind": "combo"},
        {"columns": ["x", "x"]},
        {"source": "raw.csv"},
        {"error_y": {"y": "missing"}},
        {"log_y": True, "rows": [["x", "a"], [1, 0]]},
        {"rows": [["a", "b"], [1, "NaN"]]},
        {"rows": [["a", "b"], [1, None]]},
    ],
)
def test_invalid(options):
    with pytest.raises(ValueError):
        validate(single(**options))


def test_picture_and_multiple_charts(tmp_path):
    (tmp_path / "photo.png").write_bytes(PNG)
    diagram = single(type="image", source="photo.png", crop=[10, 0, 10, 0])
    diagram["slides"][0]["objects"].extend(
        [
            {
                "id": key,
                "type": "chart",
                "rows": [["x", "val"], ["Y", i]],
                "box": [170, i * 40, 80, 30],
            }
            for i, key in enumerate(["a", "b"])
        ]
    )
    with ZipFile(build(diagram, tmp_path / "img.pptx", base_dir=tmp_path)) as z:
        assert z.read("ppt/media/image1_1.png") == PNG
        assert "ppt/embeddings/data1_3.xlsx" in z.namelist()
        assert z.read("ppt/embeddings/data1_2.xlsx") != z.read(
            "ppt/embeddings/data1_3.xlsx"
        )
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert slide.find(".//a:srcRect[@l='10000']", NS) is not None


def test_large_image_warning(tmp_path):
    (tmp_path / "big.jpg").write_bytes(
        b"\xff\xd8\xff" + bytes(10_000_000) + b"\xff\xd9"
    )
    with pytest.warns(UserWarning, match="10MB"):
        validate(single(type="image", source="big.jpg"), base_dir=tmp_path)


@pytest.mark.skipif(
    not (shutil.which("soffice") and shutil.which("pdftotext")),
    reason="No PDF renderer",
)
def test_render_table_and_chart(tmp_path):
    source = build(load("research.json"), tmp_path / "demo.pptx", base_dir=EXAMPLES)
    subprocess.run(
        [
            "soffice",
            "-env:UserInstallation=" + (tmp_path / "profile").as_uri(),
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_path),
            str(source),
        ],
        check=True,
        timeout=60,
    )
    pdf = subprocess.check_output(
        ["pdftotext", str(source.with_suffix(".pdf")), "-"], timeout=30
    )
    assert b"89" in pdf and b"110" in pdf


def test_chart_style(tmp_path):
    data = single(colors=["#D05A31"], gridlines=False, legend="none", font_pt=18)
    with ZipFile(build(data, tmp_path / "style.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert chart.find(".//c:legend", NS) is None
        assert chart.find(".//c:majorGridlines", NS) is None
        assert chart.find(".//a:srgbClr[@val='D05A31']", NS) is not None
        assert chart.find(".//a:defRPr[@sz='1800']", NS) is not None


@pytest.mark.parametrize(
    "kind, tag",
    [
        ("pie", "pie"),
        ("doughnut", "doughnut"),
        ("pie_3d", "pie3D"),
        ("radar", "radar"),
        ("line_3d", "line3D"),
        ("stock", "stock"),
        ("bubble", "bubble"),
        ("surface", "surface3D"),
        ("contour", "surface"),
    ]
    + [
        (
            prefix + base + suffix,
            ("area" if base == "area" else "bar") + ("3D" if suffix else ""),
        )
        for base in ("column", "bar", "area")
        for prefix in ("", "stacked_", "percent_stacked_")
        for suffix in ("", "_3d")
    ],
)
def test_chart_family(tmp_path, kind, tag):
    rows = [["X", "A", "B"], [1, 2, 4], [2, 3, 6]]
    pie = kind in ("pie", "pie_3d", "doughnut")
    if pie:
        rows = [row[:2] for row in rows]
    if kind == "stock":
        rows = [
            ["Day", "Open", "High", "Low", "Close"],
            ["A", 3, 6, 2, 5],
            ["B", 5, 6, 3, 4],
        ]
    labels = "both" if pie else kind not in ("surface", "contour")
    with ZipFile(
        build(single(kind=kind, rows=rows, data_labels=labels), tmp_path / "test.pptx")
    ) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        plot = chart.find(f".//c:{tag}Chart", NS)
        assert plot is not None
        assert "ppt/embeddings/data1_1.xlsx" in z.namelist()
        if pie:
            assert chart.find(".//c:valAx", NS) is None
            assert plot.find("c:dLbls/c:showPercent[@val='1']", NS) is not None
            assert len(plot.findall("c:ser/c:dPt", NS)) == 2
        if kind.startswith("percent_"):
            assert plot.find("c:grouping[@val='percentStacked']", NS) is not None
        if kind == "bubble":
            assert (
                plot.findtext("c:ser/c:bubbleSize/c:numRef/c:f", "", NS)
                == "Data!$C$2:$C$3"
            )
        if kind == "stock":
            assert plot.find("c:upDownBars", NS) is not None


@pytest.mark.parametrize(
    "kind,layout,options",
    [
        ("histogram", "clusteredColumn", {"bin_count": 4}),
        ("histogram", "clusteredColumn", {"bin_size": 0.5}),
        ("waterfall", "waterfall", {"subtotals": [0, 1]}),
        ("treemap", "treemap", {}),
        ("sunburst", "sunburst", {}),
        ("box_whisker", "boxWhisker", {}),
    ],
)
def test_extended_chart(tmp_path, kind, layout, options):
    from pptx_forge.office import chart_warnings

    hierarchy = kind in ("treemap", "sunburst")
    if hierarchy:
        options["rows"] = [
            ["Area", "Team", "Units"],
            ["West", "A", 2],
            ["West", "B", 4],
        ]
    if kind == "box_whisker":
        options["rows"] = [["Trial", "A", "B"], ["Group", 3, 4], ["Group", 8, 2]]
    path = build(single(kind=kind, data_labels=True, **options), tmp_path / "test.pptx")
    assert "ChartEx" in chart_warnings(path)[0]
    with ZipFile(path) as z:
        assert b"application/vnd.ms-office.chartex+xml" in z.read("[Content_Types].xml")
        assert b"/2014/relationships/chartEx" in z.read(
            "ppt/slides/_rels/slide1.xml.rels"
        )
        assert b"../embeddings/data1_1.xlsx" in z.read(
            "ppt/charts/_rels/chart1_1.xml.rels"
        )
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert slide.find(".//cx:chart", NS) is not None
        root = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        blocks = root.findall("cx:chartData/cx:data", NS)
        series = root.findall(".//cx:series", NS)
        assert len(series) == len(blocks) == (2 if kind == "box_whisker" else 1)
        for block, ser in zip(blocks, series):
            assert ser.get("layoutId") == layout
            data_id = ser.find("cx:dataId", NS)
            assert data_id is not None and data_id.get("val") == block.get("id")
            assert block.findtext("cx:numDim/cx:f", "", NS).startswith("Data!$")
        if hierarchy:
            assert len(root.findall(".//cx:strDim/cx:lvl", NS)) == 2
            assert root.findtext(".//cx:strDim/cx:f", "", NS) == "Data!$A$2:$B$3"
        if kind == "waterfall":
            assert [
                p.get("val") for p in root.findall(".//cx:subtotals/cx:idx", NS)
            ] == ["0", "1"]
        if kind == "histogram":
            assert root.findtext(".//cx:binning/*", "", NS) in ("4", "0.5")


def test_series_axes(tmp_path):
    spec = single(
        kind="combo",
        rows=[["x", "A", "B", "C"], ["a", 2, 3, 4]],
        series={
            "A": {"kind": "area"},
            "B": {"kind": "column", "axis": "right"},
            "C": {"kind": "line"},
        },
        y_min=0,
        y_max=10,
        y_major=2,
        right_max=20,
    )
    with ZipFile(build(spec, tmp_path / "test.pptx")) as z:
        root = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        for family, axis in [("area", "2"), ("bar", "4"), ("line", "2")]:
            assert (
                root.find(f".//c:{family}Chart/c:axId[@val='{axis}']", NS) is not None
            )
        assert root.find(".//c:valAx/c:majorUnit[@val='2']", NS) is not None
        assert [
            e.get("val") for e in root.findall(".//c:valAx/c:scaling/c:max", NS)
        ] == ["10", "20"]


@pytest.mark.parametrize(
    "kind, options",
    [
        ("pie", {"rows": [["x", "a"], ["A", -1]]}),
        ("doughnut", {"y_max": 5}),
        ("bubble", {}),
        ("stock", {}),
        ("surface", {}),
        ("line", {"y_min": 2, "y_max": 1}),
        ("line", {"data_labels": "percent"}),
        ("histogram", {"bin_count": 0}),
        ("histogram", {"bin_count": 4, "bin_size": 2}),
        ("waterfall", {"subtotals": [2]}),
        ("combo", {"series": {"y": {"kind": "line", "axis": "right"}}}),
        ("treemap", {"rows": [["x", "y"], ["A", 0]]}),
        ("sunburst", {"log_y": True}),
    ],
)
def test_bad_chart_options(kind, options):
    with pytest.raises(ValueError):
        validate(single(kind=kind, **options))
