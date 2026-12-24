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


def table_spec(**options):
    obj = {
        "type": "table",
        "id": "tbl",
        "box": [10, 20, 200, 90],
        "rows": [
            ["項目", "案A", "案B", "備考"],
            ["コスト", "100", "80", "千円"],
            ["納期", "3ヶ月", "2ヶ月", "営業日"],
            ["評価", "標準", "推奨", "総合"],
        ],
        **options,
    }
    return {"version": 1, "slides": [{"objects": [obj]}]}


def test_table_col_widths_align_merges_and_styles(tmp_path):
    from pptx_forge import reverse

    spec = table_spec(
        col_widths=[1, 2, 2, 3],
        col_align=["left", "right", "right", "center"],
        valign="top",
        merges=[
            {"row": 0, "col": 1, "col_span": 2},
            {"row": 1, "col": 3, "row_span": 2},
            {"row": 2, "col": 0, "row_span": 2, "col_span": 2},
        ],
        highlights=[
            {"col": "案B", "fill": "E6F4F1", "bold": True, "include_header": False},
            {"row": 3, "fill": "FFF7E6"},
        ],
        cell_styles=[
            {
                "row": 1,
                "col": 2,
                "fill": "D1F2EB",
                "color": "006B65",
                "align": "center",
                "valign": "bottom",
                "font_pt": 18,
                "font": "Arial",
            }
        ],
    )
    path = build(spec, tmp_path / "table_ext.pptx")
    with ZipFile(path) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        cols = [int(c.attrib["w"]) for c in slide.findall(".//a:tblGrid/a:gridCol", NS)]
        assert sum(cols) == 200 * 36000
        assert cols == [900000, 1800000, 1800000, 2700000]

        rows = slide.findall(".//a:tbl/a:tr", NS)
        assert len(rows) == 4
        cells = [tr.findall("a:tc", NS) for tr in rows]

        # Horizontal merge (0, 1..2)
        assert cells[0][1].get("gridSpan") == "2"
        assert cells[0][2].get("hMerge") == "1"
        assert cells[0][2].findtext(".//a:t", "", NS) == ""

        # Vertical merge (1..2, 3)
        assert cells[1][3].get("rowSpan") == "2"
        assert cells[2][3].get("vMerge") == "1"
        assert cells[2][3].findtext(".//a:t", "", NS) == ""

        # 2D merge (2..3, 0..1)
        assert cells[2][0].get("rowSpan") == "2" and cells[2][0].get("gridSpan") == "2"
        assert cells[2][1].get("rowSpan") == "2" and cells[2][1].get("hMerge") == "1"
        assert cells[3][0].get("vMerge") == "1" and cells[3][0].get("gridSpan") == "2"
        assert cells[3][1].get("vMerge") == "1" and cells[3][1].get("hMerge") == "1"

        # col_align + table valign
        ppr_00 = cells[0][0].find(".//a:pPr", NS)
        ppr_11 = cells[1][1].find(".//a:pPr", NS)
        assert ppr_00 is not None and ppr_00.get("algn") == "l"
        assert ppr_11 is not None and ppr_11.get("algn") == "r"
        tcpr_00 = cells[0][0].find("a:tcPr", NS)
        assert tcpr_00 is not None and tcpr_00.get("anchor") == "t"

        # highlights with include_header=False leaves header (0, 2) default header_fill
        hdr_fill = cells[0][2].find("a:tcPr/a:solidFill/a:srgbClr", NS)
        assert hdr_fill is not None and hdr_fill.get("val") == "17335A"
        # cell (2, 2) gets highlights col="案B"
        hl_fill = cells[2][2].find("a:tcPr/a:solidFill/a:srgbClr", NS)
        hl_rpr = cells[2][2].find(".//a:rPr", NS)
        assert hl_fill is not None and hl_fill.get("val") == "E6F4F1"
        assert hl_rpr is not None and hl_rpr.get("b") == "1"
        # cell (3, 2) gets row=3 fill from later highlights rule
        r3_fill = cells[3][2].find("a:tcPr/a:solidFill/a:srgbClr", NS)
        assert r3_fill is not None and r3_fill.get("val") == "FFF7E6"

        # cell_styles overrides highlights on (1, 2)
        c12_fill = cells[1][2].find("a:tcPr/a:solidFill/a:srgbClr", NS)
        c12_rpr = cells[1][2].find(".//a:rPr", NS)
        c12_ppr = cells[1][2].find(".//a:pPr", NS)
        c12_tcpr = cells[1][2].find("a:tcPr", NS)
        assert c12_fill is not None and c12_fill.get("val") == "D1F2EB"
        assert c12_rpr is not None and c12_rpr.get("sz") == "1800"
        c12_clr = c12_rpr.find("a:solidFill/a:srgbClr", NS)
        c12_latin = c12_rpr.find("a:latin", NS)
        assert c12_clr is not None and c12_clr.get("val") == "006B65"
        assert c12_latin is not None and c12_latin.get("typeface") == "Arial"
        assert c12_ppr is not None and c12_ppr.get("algn") == "ctr"
        assert c12_tcpr is not None and c12_tcpr.get("anchor") == "b"

    # Round-trip via reverse() and rebuild
    rev_dir = tmp_path / "rev_table"
    report = reverse(path, rev_dir, "none")
    assert report["changed_parts"] == []
    rev_spec = json.loads((rev_dir / "spec.json").read_text(encoding="utf-8"))
    assert len(rev_spec["slides"]) == 1
    rebuilt = build(rev_spec, tmp_path / "rebuilt_table.pptx", base_dir=rev_dir)
    assert rebuilt.exists()


@pytest.mark.parametrize(
    "options",
    [
        {"col_widths": [1, 2]},
        {"col_widths": [1, 0, 1, 1]},
        {"col_widths": [1, -2, 1, 1]},
        {"col_widths": [True, 1, 1, 1]},
        {"col_align": ["left", "right"]},
        {"col_align": ["left", "justify", "right", "center"]},
        {"merges": [{"row": 0, "col": 0, "row_span": 1, "col_span": 1}]},
        {"merges": [{"row": 0, "col": 3, "col_span": 2}]},
        {"merges": [{"row": 3, "col": 0, "row_span": 2}]},
        {"merges": [{"row": -1, "col": 0, "col_span": 2}]},
        {
            "merges": [
                {"row": 0, "col": 0, "row_span": 2, "col_span": 2},
                {"row": 1, "col": 1, "row_span": 2, "col_span": 2},
            ]
        },
        {"highlights": [{"fill": "EEEEEE"}]},
        {"highlights": [{"col": 9, "fill": "EEEEEE"}]},
        {"highlights": [{"col": "不明列", "fill": "EEEEEE"}]},
        {"highlights": [{"row": 4, "fill": "EEEEEE"}]},
        {"cell_styles": [{"row": 1, "col": 1}]},
        {"cell_styles": [{"row": 1, "col": 1, "fill": "not-a-color"}]},
    ],
)
def test_bad_table_options(options):
    with pytest.raises(ValueError):
        validate(table_spec(**options))


def scatter_series_spec(series, **options):
    obj = {
        "type": "chart",
        "id": "sc",
        "box": [10, 10, 170, 120],
        "kind": "scatter",
        "series": series,
        **options,
    }
    return {"version": 1, "slides": [{"objects": [obj]}]}


def test_scatter_independent_x_mixed_styles_and_error_bars(tmp_path):
    spec = scatter_series_spec(
        [
            {
                "name": "触媒A（理論）",
                "rows": [["温度", "収率"], [20, 41], [45, 68], [80, 92], [100, 88]],
                "style": "smooth",
                "color": "#15599C",
                "line_pt": 1.5,
                "dash": "dash",
            },
            {
                "name": "触媒B（実測）",
                "rows": [
                    ["temp", "yield", "sd"],
                    [30, 50, 2.1],
                    [60, 75, 1.8],
                    [90, 84, 2.5],
                ],
                "error_y": "sd",
                "style": "marker",
                "color": "theme:accent3",
            },
        ],
        x_title="温度 (℃)",
        y_title="収率 (%)",
        x_min=0,
        x_max=120,
        data_labels=True,
    )
    path = build(spec, tmp_path / "scatter_indep.pptx")
    with ZipFile(path) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        sc = chart.find(".//c:scatterChart", NS)
        assert sc is not None
        style_el = sc.find("c:scatterStyle", NS)
        assert style_el is not None and style_el.get("val") == "smoothMarker"
        assert sc.find("c:dLbls/c:showVal[@val='1']", NS) is not None
        sers = sc.findall("c:ser", NS)
        assert len(sers) == 2

        # Series 1: smooth line, no marker, dash, 1.5pt, 4 points
        s0 = sers[0]
        assert s0.findtext("c:tx/c:strRef/c:f", "", NS) == "Data!$B$1"
        assert s0.findtext("c:tx/c:strRef/c:strCache/c:pt/c:v", "", NS) == "触媒A（理論）"
        assert s0.findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$A$2:$A$5"
        assert s0.findtext("c:yVal/c:numRef/c:f", "", NS) == "Data!$B$2:$B$5"
        assert [v.text for v in s0.findall("c:xVal/c:numRef/c:numCache/c:pt/c:v", NS)] == [
            "20",
            "45",
            "80",
            "100",
        ]
        ln0 = s0.find("c:spPr/a:ln", NS)
        assert ln0 is not None and ln0.get("w") == "19050"
        assert [child.tag.split("}")[-1] for child in ln0] == ["solidFill", "prstDash"]
        assert ln0.find("a:solidFill/a:srgbClr[@val='15599C']", NS) is not None
        assert ln0.find("a:prstDash[@val='dash']", NS) is not None
        assert s0.find("c:marker/c:symbol[@val='none']", NS) is not None
        assert s0.find("c:smooth[@val='1']", NS) is not None

        # Series 2: marker only, theme color, error bars, 3 points
        s1 = sers[1]
        assert s1.findtext("c:tx/c:strRef/c:f", "", NS) == "Data!$D$1"
        assert s1.findtext("c:tx/c:strRef/c:strCache/c:pt/c:v", "", NS) == "触媒B（実測）"
        assert s1.findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$C$2:$C$4"
        assert s1.findtext("c:yVal/c:numRef/c:f", "", NS) == "Data!$D$2:$D$4"
        assert (
            s1.findtext("c:errBars/c:plus/c:numRef/c:f", "", NS) == "Data!$E$2:$E$4"
        )
        assert (
            s1.findtext("c:errBars/c:minus/c:numRef/c:f", "", NS) == "Data!$E$2:$E$4"
        )
        assert s1.find("c:spPr/a:ln/a:noFill", NS) is not None
        assert s1.find("c:marker/c:symbol[@val='square']", NS) is not None
        assert (
            s1.find("c:marker/c:spPr/a:solidFill/a:schemeClr[@val='accent3']", NS)
            is not None
        )
        assert s1.find("c:smooth[@val='0']", NS) is not None

        # Embedded workbook: horizontal blocks, shorter series trailing cells omitted
        with ZipFile(BytesIO(z.read("ppt/embeddings/data1_1.xlsx"))) as x:
            ws = ET.fromstring(x.read("xl/worksheets/sheet1.xml"))
            cells = ws.findall(f".//{{{S}}}c")
            assert len(cells) == 22
            row5 = ws.findall(f".//{{{S}}}row[@r='5']/{{{S}}}c")
            assert [c.get("r") for c in row5] == ["A5", "B5"]
            assert read_excel(x, None) == [
                ["温度", "触媒A（理論）", "temp", "触媒B（実測）", "sd"],
                ["20", "41", "30", "50", "2.1"],
                ["45", "68", "60", "75", "1.8"],
                ["80", "92", "90", "84", "2.5"],
                ["100", "88", None, None, None],
            ]


def test_scatter_single_csv_and_xlsx_skip_empty_rows(tmp_path):
    csv_path = tmp_path / "curves.csv"
    csv_path.write_text(
        "x1,y1,x2,y2,sd2\n10,100,15,90,1.5\n20,200,25,180,2.0\n30,300,,,\n40,400, , , \n",
        encoding="utf-8",
    )
    spec_csv = scatter_series_spec(
        [
            {"source": "curves.csv", "columns": ["x1", "y1"]},
            {"source": "curves.csv", "columns": ["sd2", "x2", "y2"], "error_y": "sd2"},
        ],
        scatter_style="line_marker",
    )
    with ZipFile(
        build(spec_csv, tmp_path / "from_csv.pptx", base_dir=tmp_path)
    ) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        sers = chart.findall(".//c:scatterChart/c:ser", NS)
        assert sers[0].findtext("c:tx/c:strRef/c:strCache/c:pt/c:v", "", NS) == "y1"
        assert sers[0].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$A$2:$A$5"
        assert sers[1].findtext("c:tx/c:strRef/c:strCache/c:pt/c:v", "", NS) == "y2"
        assert sers[1].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$C$2:$C$3"
        assert sers[1].findtext("c:yVal/c:numRef/c:f", "", NS) == "Data!$D$2:$D$3"
        assert (
            sers[1].findtext("c:errBars/c:plus/c:numRef/c:f", "", NS)
            == "Data!$E$2:$E$3"
        )

    xlsx_path = tmp_path / "curves.xlsx"
    xlsx_path.write_bytes(
        workbook(
            [
                ["x1", "y1", "x2", "y2"],
                [1, 2, 10, 20],
                [2, 4, 20, 40],
                [3, 6, None, None],
            ]
        )
    )
    # Default select() stays strict on None cells
    with pytest.raises(ValueError):
        select({"source": "curves.xlsx", "columns": ["x2", "y2"]}, tmp_path)
    assert select(
        {"source": "curves.xlsx", "columns": ["x2", "y2"]},
        tmp_path,
        skip_empty_rows=True,
    ) == [["x2", "y2"], ["10", "20"], ["20", "40"]]

    spec_xlsx = scatter_series_spec(
        [
            {"source": "curves.xlsx", "columns": ["x1", "y1"]},
            {"source": "curves.xlsx", "columns": ["x2", "y2"]},
        ]
    )
    with ZipFile(
        build(spec_xlsx, tmp_path / "from_xlsx.pptx", base_dir=tmp_path)
    ) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        sers = chart.findall(".//c:scatterChart/c:ser", NS)
        assert sers[0].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$A$2:$A$4"
        assert sers[1].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$C$2:$C$3"

    # Inline rows with trailing empty rows also skip cleanly
    spec_rows = scatter_series_spec(
        [
            {"rows": [["x", "a"], [1, 2], [2, 4], [None, None], ["", "  "]]},
        ]
    )
    validate(spec_rows)


@pytest.mark.parametrize(
    "csv_body",
    [
        "x1,y1,x2,y2\n1,10,5,50\n2,20,6,\n",
        "x1,y1,x2,y2\n1,10,5,50\n2,20,,60\n",
        "x1,y1,x2,y2,sd2\n1,10,5,50,1\n2,20,6,60,\n",
    ],
)
def test_scatter_partial_missing_rejected(tmp_path, csv_body):
    (tmp_path / "partial.csv").write_text(csv_body, encoding="utf-8")
    cols = ["x2", "y2", "sd2"] if "sd2" in csv_body else ["x2", "y2"]
    item = {"source": "partial.csv", "columns": cols}
    if "sd2" in csv_body:
        item["error_y"] = "sd2"
    spec = scatter_series_spec(
        [{"source": "partial.csv", "columns": ["x1", "y1"]}, item]
    )
    with pytest.raises(ValueError):
        validate(spec, base_dir=tmp_path)


@pytest.mark.parametrize(
    "style,ooxml_style,has_line,has_marker,smooth",
    [
        ("marker", "marker", False, True, "0"),
        ("line", "line", True, False, "0"),
        ("line_marker", "lineMarker", True, True, "0"),
        ("smooth", "smooth", True, False, "1"),
        ("smooth_marker", "smoothMarker", True, True, "1"),
    ],
)
def test_scatter_five_styles_shared_and_independent(
    tmp_path, style, ooxml_style, has_line, has_marker, smooth
):
    for label, spec in [
        ("shared", single(kind="scatter", scatter_style=style)),
        (
            "indep",
            scatter_series_spec(
                [{"rows": [["x", "y"], [1, 2], [2, 4]]}], scatter_style=style
            ),
        ),
    ]:
        with ZipFile(build(spec, tmp_path / f"{label}_{style}.pptx")) as z:
            chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
            sc = chart.find(".//c:scatterChart", NS)
            assert sc is not None
            style_el = sc.find("c:scatterStyle", NS)
            assert style_el is not None and style_el.get("val") == ooxml_style
            ser = sc.find("c:ser", NS)
            assert ser is not None
            if has_line:
                ln = ser.find("c:spPr/a:ln", NS)
                assert ln is not None and ln.get("w") == "31750"
                assert ln.find("a:prstDash[@val='solid']", NS) is not None
            else:
                assert ser.find("c:spPr/a:ln/a:noFill", NS) is not None
            sym = ser.find("c:marker/c:symbol", NS)
            assert sym is not None
            if has_marker:
                assert sym.get("val") == "circle"
            else:
                assert sym.get("val") == "none"
            assert ser.find(f"c:smooth[@val='{smooth}']", NS) is not None


@pytest.mark.parametrize(
    "styles,expected",
    [
        (["smooth", "marker"], "smoothMarker"),
        (["smooth", "line"], "smoothMarker"),
        (["line", "marker"], "lineMarker"),
        (["line", "line_marker"], "lineMarker"),
        (["marker", "marker"], "marker"),
    ],
)
def test_scatter_mixed_styles_header(tmp_path, styles, expected):
    spec = scatter_series_spec(
        [
            {"name": f"S{i}", "rows": [["x", "y"], [1, 2], [2, 4]], "style": st}
            for i, st in enumerate(styles)
        ]
    )
    with ZipFile(build(spec, tmp_path / "mix.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        style_el = chart.find(".//c:scatterChart/c:scatterStyle", NS)
        assert style_el is not None and style_el.get("val") == expected


@pytest.mark.parametrize(
    "dash,ooxml_dash",
    [
        ("solid", "solid"),
        ("dash", "dash"),
        ("dot", "dot"),
        ("dash_dot", "dashDot"),
        ("lg_dash", "lgDash"),
    ],
)
def test_scatter_line_pt_and_dash_inheritance(tmp_path, dash, ooxml_dash):
    spec = scatter_series_spec(
        [
            {"name": "A", "rows": [["x", "y"], [1, 2], [2, 4]]},
            {
                "name": "B",
                "rows": [["x", "y"], [1, 3], [2, 5]],
                "line_pt": 4,
                "dash": "lg_dash",
            },
        ],
        scatter_style="line",
        line_pt=1.25,
        dash=dash,
    )
    with ZipFile(build(spec, tmp_path / f"dash_{dash}.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        sers = chart.findall(".//c:scatterChart/c:ser", NS)
        ln0 = sers[0].find("c:spPr/a:ln", NS)
        assert ln0 is not None and ln0.get("w") == str(round(1.25 * 12700))
        assert [c.tag.split("}")[-1] for c in ln0] == ["solidFill", "prstDash"]
        assert ln0.find(f"a:prstDash[@val='{ooxml_dash}']", NS) is not None
        ln1 = sers[1].find("c:spPr/a:ln", NS)
        assert ln1 is not None and ln1.get("w") == str(4 * 12700)
        assert ln1.find("a:prstDash[@val='lgDash']", NS) is not None


def test_scatter_series_review_snapshot_freezes_sources(tmp_path, monkeypatch):
    csv_path = tmp_path / "exp.csv"
    csv_path.write_text(
        "t,y1,secret,t2,y2,sd2\n10,20,CONFIDENTIAL,12,25,1.2\n20,40,CONFIDENTIAL,,,\n",
        encoding="utf-8",
    )
    spec_data = scatter_series_spec(
        [
            {"name": "理論", "source": "exp.csv", "columns": ["t", "y1"], "style": "smooth"},
            {
                "name": "実測",
                "source": "exp.csv",
                "columns": ["t2", "y2", "sd2"],
                "error_y": "sd2",
                "style": "marker",
            },
        ]
    )
    spec_file = tmp_path / "spec.json"
    spec_file.write_text(json.dumps(spec_data, ensure_ascii=False), encoding="utf-8")
    monkeypatch.setattr("pptx_forge.cli.preview", lambda *args: {"renderer": "none"})
    folder = Path(review(spec_file, tmp_path / "proj", "auto")["deck"]).parent
    csv_path.unlink()
    frozen_text = (folder / "spec.json").read_text(encoding="utf-8")
    assert "CONFIDENTIAL" not in frozen_text
    assert '"source"' not in frozen_text
    assert '"columns"' not in frozen_text
    rebuilt = build(json.loads(frozen_text), tmp_path / "rebuilt.pptx")
    with ZipFile(rebuilt) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        sers = chart.findall(".//c:scatterChart/c:ser", NS)
        assert len(sers) == 2
        assert sers[0].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$A$2:$A$3"
        assert sers[1].findtext("c:xVal/c:numRef/c:f", "", NS) == "Data!$C$2:$C$2"
        assert (
            sers[1].findtext("c:errBars/c:plus/c:numRef/c:f", "", NS)
            == "Data!$E$2:$E$2"
        )


def test_scatter_series_log_y(tmp_path):
    ok_spec = scatter_series_spec(
        [
            {"name": "A", "rows": [["x", "y"], [1, 10], [2, 100]]},
            {"name": "B", "rows": [["x", "y"], [1.5, 30]]},
        ],
        log_y=True,
    )
    with ZipFile(build(ok_spec, tmp_path / "log_indep.pptx")) as z:
        chart = ET.fromstring(z.read("ppt/charts/chart1_1.xml"))
        assert chart.find(".//c:logBase[@val='10']", NS) is not None
    bad_spec = scatter_series_spec(
        [
            {"name": "A", "rows": [["x", "y"], [1, 10]]},
            {"name": "B", "rows": [["x", "y"], [2, 0]]},
        ],
        log_y=True,
    )
    with pytest.raises(ValueError):
        validate(bad_spec)


@pytest.mark.parametrize(
    "spec",
    [
        single(kind="line", scatter_style="smooth"),
        single(kind="line", line_pt=2),
        single(kind="line", dash="dash"),
        single(kind="scatter", scatter_style="invalid"),
        single(kind="scatter", line_pt=0),
        single(kind="scatter", line_pt=-1),
        single(kind="scatter", line_pt=100.1),
        single(kind="scatter", line_pt=True),
        single(kind="scatter", dash="dotted"),
        {
            "version": 1,
            "slides": [
                {
                    "objects": [
                        {
                            "type": "chart",
                            "id": "bad",
                            "box": [10, 10, 100, 80],
                            "kind": "line",
                            "series": [{"rows": [["x", "y"], [1, 2]]}],
                        }
                    ]
                }
            ],
        },
        scatter_series_spec([]),
        scatter_series_spec({"y": {"kind": "line"}}),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]]}], rows=[["x", "y"], [1, 2]]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]]}], error_y={"y": "sd"}
        ),
        scatter_series_spec([{"rows": [["x", "y"]]}]),
        scatter_series_spec([{"rows": [["x", "y"], [None, None]]}]),
        scatter_series_spec([{"rows": [["x", "y", "z"], [1, 2, 3]]}]),
        scatter_series_spec([{"rows": [["x"], [1]]}]),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "error_y": "y"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y", "sd"], [1, 2, 0.5]], "error_y": "missing"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y", "sd"], [1, 2, -0.1]], "error_y": "sd"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "name": "   "}]
        ),
        scatter_series_spec(
            [
                {"rows": [["x", "y"], [1, 2]]},
                {"rows": [["x", "y"], [2, 3]]},
            ]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "style": "curved"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "line_pt": 0}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "dash": "double"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "color": "none"}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], ["bad", 2]]}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, "NaN"]]}]
        ),
        scatter_series_spec(
            [{"rows": [["x", "y"], [1, 2]], "unknown": 1}]
        ),
        scatter_series_spec(
            [
                {"name": f"s{i}", "rows": [["x", "y"], [i, i + 1]]}
                for i in range(129)
            ]
        ),
    ],
)
def test_bad_scatter_options(spec):
    with pytest.raises(ValueError):
        validate(spec)
