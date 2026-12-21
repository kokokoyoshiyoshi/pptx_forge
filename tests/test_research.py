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
from pptx_forge.data import S, workbook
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
