import json
import posixpath
import shutil
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, validate
from pptx_forge.cli import main
from pptx_forge.office import preview, slide_parts
from pptx_forge.package import NS, OPC, R
from pptx_forge.template import PRESENTATION, RELATIONS, TYPES, Template

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"


def spec(name="template"):
    return json.loads((EXAMPLES / (name + ".json")).read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def brand(tmp_path_factory):
    dest = tmp_path_factory.mktemp("brand") / "原本 テスト.pptx"
    subprocess.run(
        [sys.executable, str(ROOT / "scripts/make_template.py"), str(dest)], check=True
    )
    return dest


def assert_preserved(source, output):
    with ZipFile(source) as old, ZipFile(output) as new:
        assert len(set(new.namelist())) == len(new.namelist())
        for part in set(old.namelist()) - {PRESENTATION, RELATIONS, TYPES}:
            assert old.read(part) == new.read(part)
        for rel in (p for p in new.namelist() if p.endswith(".rels")):
            base = posixpath.dirname(posixpath.dirname(rel))
            for ref in ET.fromstring(new.read(rel)):
                if ref.get("TargetMode") != "External":
                    assert (
                        posixpath.normpath(
                            posixpath.join(base, ref.attrib["Target"])
                        ).lstrip("/")
                        in new.namelist()
                    )


def test_layout_and_append(brand, tmp_path):
    before = brand.read_bytes()
    base = Template(brand)
    assert base.choose(None).name == "白紙"
    assert base.choose(2) == base.choose("研究報告")
    assert base.describe()["layouts"][1]["slots"][1]["box_mm"] == [18, 68, 302, 98]
    assert base.layouts[1].colors["accent1"] == "006B65"
    out = build(spec(), tmp_path / "result.pptx", template=base, base_dir=EXAMPLES)
    assert brand.read_bytes() == before
    assert_preserved(brand, out)
    pages = slide_parts(out)
    assert len(pages) == 3
    assert (
        pages[1].find(".//p:graphicFrame/p:xfrm/a:off[@x='648000'][@y='2448000']", NS)
        is not None
    )
    assert pages[2].find(".//a:tbl//a:schemeClr[@val='accent1']", NS) is not None
    with ZipFile(out) as z:
        assert b"slideLayout2.xml" in z.read("ppt/slides/_rels/slide2.xml.rels")
        assert b"accent2" in z.read("ppt/charts/chart2_1.xml")
        assert b"EXCLUDED" not in z.read("ppt/charts/chart2_1.xml")


def test_master_image_report_and_extraction(brand, tmp_path, monkeypatch, capsys):
    source = tmp_path / "with-logo.pptx"
    master_path = "ppt/slideMasters/slideMaster1.xml"
    rels_path = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    image_path = "ppt/media/logo.svg"
    logo = b'<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>'
    with ZipFile(brand) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    master = ET.fromstring(parts[master_path])
    canvas = master.find("p:cSld", NS)
    assert canvas is not None
    tree = canvas.find("p:spTree", NS)
    assert tree is not None
    canvas.insert(
        0,
        ET.fromstring(f"""
        <p:bg xmlns:p="{NS["p"]}" xmlns:a="{NS["a"]}" xmlns:r="{R}">
        <p:bgPr>
          <a:blipFill><a:blip r:embed="logo"/></a:blipFill>
        </p:bgPr>
        </p:bg>
        """),
    )
    tree.append(
        ET.fromstring(f"""
        <p:grpSp xmlns:p="{NS["p"]}" xmlns:a="{NS["a"]}" xmlns:r="{R}">
          <p:grpSpPr><a:xfrm rot="5400000">
            <a:off x="360000" y="720000"/><a:ext cx="1440000" cy="720000"/>
            <a:chOff x="0" y="0"/><a:chExt cx="720000" cy="360000"/>
          </a:xfrm></p:grpSpPr>
          <p:pic>
            <p:nvPicPr><p:cNvPr id="99" name="Logo"/></p:nvPicPr>
            <p:blipFill><a:blip r:embed="logo"/></p:blipFill>
            <p:spPr><a:xfrm>
              <a:off x="72000" y="36000"/><a:ext cx="144000" cy="72000"/>
            </a:xfrm></p:spPr>
          </p:pic>
        </p:grpSp>
        """)
    )
    rels = ET.fromstring(parts[rels_path])
    ET.SubElement(
        rels,
        f"{{{OPC}}}Relationship",
        {"Id": "logo", "Target": "../media/logo.svg", "Type": R + "/image"},
    )
    parts.update(
        {
            master_path: ET.tostring(master),
            rels_path: ET.tostring(rels),
            image_path: logo,
        }
    )
    with ZipFile(source, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    before = source.read_bytes()
    output = tmp_path / "images"
    monkeypatch.setattr(
        sys,
        "argv",
        ["pptx-forge", "layouts", str(source), "--extract-images", str(output)],
    )
    assert main() == 0
    report = json.loads(capsys.readouterr().out)
    (master_info,) = report["masters"]
    assert master_info["path"] == report["layouts"][0]["master"]
    background, picture = master_info["images"]
    assert background["kind"] == "background"
    assert background["box_mm"] == [0, 0, *report["size_mm"]]
    assert picture["name"] == "Logo"
    assert picture["box_mm"] == [34, 14, 4, 8]
    assert report["image_files"] == {image_path: "image-001.svg"}
    assert list(output.iterdir()) == [output / "image-001.svg"]
    with pytest.raises(FileExistsError):
        Template(source).describe(extract_images=output)
    assert (output / "image-001.svg").read_bytes() == logo
    assert source.read_bytes() == before


def test_template_size_and_overrides(tmp_path):
    source = build(
        {"version": 1, "aspect": "4:3", "slides": [{"objects": []}]},
        tmp_path / "base.pptx",
    )
    with pytest.raises(ValueError, match="領域外"):
        validate(spec("flow"), template=source)
    data = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "test",
                        "type": "rect",
                        "box": [1, 2, 20, 30],
                        "fill": "123456",
                    }
                ]
            }
        ],
    }
    out = build(data, tmp_path / "new.pptx", template=source)
    assert Template(out).size == (9144000, 6858000)
    assert slide_parts(out)[1].find(".//a:srgbClr[@val='123456']", NS) is not None
    assert_preserved(source, out)


@pytest.mark.parametrize("selector", [True, 0, 3, "missing"])
def test_reject_layout(brand, selector):
    with pytest.raises(ValueError, match="レイアウト"):
        validate(spec("flow"), template=brand, layout=selector)


def test_unknown_and_conflicting_slot(brand):
    data = spec()
    item = data["slides"][0]["objects"][0]
    item["slot"] = 999
    with pytest.raises(ValueError, match="配置枠"):
        validate(data, template=brand, base_dir=EXAMPLES)
    item["box"] = [1, 1, 1, 1]
    with pytest.raises(ValueError, match="slot"):
        validate(data, template=brand, base_dir=EXAMPLES)


def test_no_overwrite(brand, tmp_path):
    with pytest.raises(ValueError, match="上書き"):
        build(spec(), brand, template=brand, base_dir=EXAMPLES)
    existing = tmp_path / "existing.pptx"
    existing.write_bytes(b"keep")
    with pytest.raises(FileExistsError):
        build(spec(), existing, template=brand, base_dir=EXAMPLES)
    assert existing.read_bytes() == b"keep"


def test_graph_collision_and_extension_namespaces(tmp_path):
    source = build(spec("combo"), tmp_path / "old.pptx")
    collision = tmp_path / "collision.pptx"
    with ZipFile(source) as old, ZipFile(collision, "w") as new:
        for name in old.namelist():
            raw = old.read(name)
            if name == PRESENTATION:
                raw = raw.replace(
                    b"<p:presentation ",
                    b'<p:presentation xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" mc:Ignorable="p14" ',
                )
            new.writestr(name, raw)
        new.writestr(
            "ppt/embeddings/data2_1.xlsx", old.read("ppt/embeddings/data1_1.xlsx")
        )
    deck = build(
        spec("research"), tmp_path / "new.pptx", template=collision, base_dir=EXAMPLES
    )
    assert_preserved(collision, deck)
    with ZipFile(deck) as z:
        assert b"xmlns:p14=" in z.read(PRESENTATION)
        assert b'mc:Ignorable="p14"' in z.read(PRESENTATION)
        assert z.read("ppt/embeddings/data2_1x.xlsx") != z.read(
            "ppt/embeddings/data2_1.xlsx"
        )
        assert b"data2_1x.xlsx" in z.read("ppt/charts/_rels/chart2_1x.xml.rels")


@pytest.mark.skipif(
    not (shutil.which("soffice") and shutil.which("pdftoppm")), reason="No renderer"
)
def test_impress(brand, tmp_path):
    deck = build(spec(), tmp_path / "demo.pptx", template=brand, base_dir=EXAMPLES)
    assert preview(deck, tmp_path / "png", "libreoffice")["pages"] == 3


def test_repeated_slot(brand):
    data = spec()
    data["slides"][0]["objects"][2]["slot"] = 0
    with pytest.raises(ValueError, match="同じ配置枠"):
        validate(data, template=brand, base_dir=EXAMPLES)


def test_zero_slide_template(brand, tmp_path):
    from xml.dom import minidom

    empty = tmp_path / "zero.pptx"
    with ZipFile(brand) as old, ZipFile(empty, "w") as new:
        for name in old.namelist():
            content = old.read(name)
            if name == PRESENTATION:
                xml = minidom.parseString(content)
                ids = xml.getElementsByTagName("p:sldIdLst")[0]
                assert ids.parentNode is not None
                ids.parentNode.removeChild(ids)
                content = xml.toxml(encoding="utf-8")
            new.writestr(name, content)
    out = build(spec(), tmp_path / "two.pptx", template=empty, base_dir=EXAMPLES)
    assert len(slide_parts(out)) == 2
    assert (
        Template(out).describe()["layouts"][0]["fonts"]["minorFont.latin"]
        == "Meiryo UI"
    )
