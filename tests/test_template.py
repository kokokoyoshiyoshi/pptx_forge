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
from pptx_forge.cli import main, review
from pptx_forge.drawing import compile_deck
from pptx_forge.office import preview, slide_parts
from pptx_forge.package import (
    NS,
    OPC,
    P,
    R,
    notes_master,
    notes_slide,
    opc_xml,
    write_package,
)
from pptx_forge.template import P14, PRESENTATION, RELATIONS, TYPES, Template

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


def _assert_package_integrity(output: Path):
    with ZipFile(output) as archive:
        names = archive.namelist()
        assert len(set(names)) == len(names)
        name_set = {n.casefold() for n in names}
        for rel in (p for p in names if p.endswith(".rels")):
            base = "" if rel == "_rels/.rels" else posixpath.dirname(posixpath.dirname(rel))
            for ref in ET.fromstring(archive.read(rel)):
                if ref.get("TargetMode") != "External":
                    target = posixpath.normpath(
                        posixpath.join(base, ref.attrib["Target"])
                    ).lstrip("/")
                    assert target.casefold() in name_set, f"broken rel {rel} -> {target}"
        types = ET.fromstring(archive.read(TYPES))
        for el in types:
            part_name = el.get("PartName")
            if part_name is not None:
                assert (
                    part_name.lstrip("/").casefold() in name_set
                ), f"stale Content_Types override: {part_name}"


def _enriched_template(brand: Path, dest: Path) -> Path:
    """Create a template with existing slide notes, comments, sections, custShow, slide media, and master logo."""
    with ZipFile(brand) as z:
        parts = {name: z.read(name) for name in z.namelist()}

    link = f"{{{OPC}relationships}}Relationship"
    override = f"{{{OPC}content-types}}Override"

    # Add master logo image (must survive master_only).
    master_logo = b'<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>'
    parts["ppt/media/master-logo.svg"] = master_logo
    m_rels = ET.fromstring(parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"])
    ET.SubElement(
        m_rels,
        link,
        Id="rId99",
        Type=R + "/image",
        Target="../media/master-logo.svg",
    )
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = opc_xml(m_rels)

    # Add slide-only image, notesSlide, notesMaster, comment, commentAuthors.
    parts["ppt/media/slide-only.png"] = b"\x89PNG\r\n\x1a\n"
    parts["ppt/notesMasters/notesMaster1.xml"] = ET.tostring(
        notes_master(), encoding="utf-8", xml_declaration=True
    )
    nm_rels = ET.Element(f"{{{OPC}relationships}}Relationships")
    ET.SubElement(
        nm_rels, link, Id="rId1", Type=R + "/theme", Target="../theme/theme1.xml"
    )
    parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = opc_xml(nm_rels)

    parts["ppt/notesSlides/notesSlide1.xml"] = ET.tostring(
        notes_slide("旧表紙の発表者ノート"), encoding="utf-8", xml_declaration=True
    )
    ns_rels = ET.Element(f"{{{OPC}relationships}}Relationships")
    ET.SubElement(ns_rels, link, Id="rId1", Type=R + "/slide", Target="../slides/slide1.xml")
    ET.SubElement(
        ns_rels,
        link,
        Id="rId2",
        Type=R + "/notesMaster",
        Target="../notesMasters/notesMaster1.xml",
    )
    parts["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = opc_xml(ns_rels)

    parts["ppt/comments/comment1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cm authorId="0" dt="2026-12-24T09:00:00.000" idx="1">'
        '<p:pos x="100" y="100"/><p:text>旧コメント</p:text></p:cm></p:cmLst>'
    ).encode()
    parts["ppt/commentAuthors.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cmAuthor id="0" name="旧担当者" initials="OO" lastIdx="1" clrIdx="0"/>'
        "</p:cmAuthorLst>"
    ).encode()

    s1_rels = ET.fromstring(parts["ppt/slides/_rels/slide1.xml.rels"])
    ET.SubElement(
        s1_rels, link, Id="rId50", Type=R + "/image", Target="../media/slide-only.png"
    )
    ET.SubElement(
        s1_rels,
        link,
        Id="rId51",
        Type=R + "/notesSlide",
        Target="../notesSlides/notesSlide1.xml",
    )
    ET.SubElement(
        s1_rels,
        link,
        Id="rId52",
        Type=R + "/comments",
        Target="../comments/comment1.xml",
    )
    parts["ppt/slides/_rels/slide1.xml.rels"] = opc_xml(s1_rels)

    pres_rels = ET.fromstring(parts[RELATIONS])
    ET.SubElement(
        pres_rels,
        link,
        Id="rId50",
        Type=R + "/notesMaster",
        Target="notesMasters/notesMaster1.xml",
    )
    ET.SubElement(
        pres_rels,
        link,
        Id="rId51",
        Type=R + "/commentAuthors",
        Target="commentAuthors.xml",
    )
    parts[RELATIONS] = opc_xml(pres_rels)

    pres = ET.fromstring(parts[PRESENTATION])
    nm_list = ET.Element(f"{{{P}}}notesMasterIdLst")
    nm_id = ET.SubElement(nm_list, f"{{{P}}}notesMasterId")
    nm_id.set(f"{{{R}}}id", "rId50")
    pres.insert(1, nm_list)
    cust = ET.SubElement(pres, f"{{{P}}}custShowLst")
    show = ET.SubElement(cust, f"{{{P}}}custShow", name="OldShow", id="0")
    ET.SubElement(ET.SubElement(show, f"{{{P}}}sldLst"), f"{{{P}}}sld").set(
        f"{{{R}}}id", "rId2"
    )
    ext = ET.SubElement(
        ET.SubElement(pres, f"{{{P}}}extLst"), f"{{{P}}}ext", uri="sections"
    )
    sec_lst = ET.SubElement(ext, f"{{{P14}}}sectionLst")
    sec = ET.SubElement(sec_lst, f"{{{P14}}}section", name="旧セクション")
    ET.SubElement(
        ET.SubElement(sec, f"{{{P14}}}sldIdLst"), f"{{{P14}}}sldId", id="256"
    )
    parts[PRESENTATION] = ET.tostring(pres, encoding="utf-8", xml_declaration=True)

    types = ET.fromstring(parts[TYPES])
    for part_name, ctype in (
        ("/ppt/media/master-logo.svg", "image/svg+xml"),
        ("/ppt/media/slide-only.png", "image/png"),
        (
            "/ppt/notesMasters/notesMaster1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
        ),
        (
            "/ppt/notesSlides/notesSlide1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
        ),
        (
            "/ppt/comments/comment1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
        ),
        (
            "/ppt/commentAuthors.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
        ),
    ):
        ET.SubElement(types, override, PartName=part_name, ContentType=ctype)
    parts[TYPES] = opc_xml(types)

    with ZipFile(dest, "w") as z:
        for name, raw in parts.items():
            z.writestr(name, raw)
    return dest


def test_master_only_build_strips_existing_slides_and_orphans(brand, tmp_path):
    enriched = _enriched_template(brand, tmp_path / "enriched.pptx")
    before = enriched.read_bytes()
    data = spec()
    # Add an internal link to slide 2 (only valid when existing slide is excluded!) and slide numbers.
    data["slide_number"] = {"show_total": True}
    data["slides"][0]["objects"].append(
        {
            "id": "jump",
            "type": "textbox",
            "box": [220, 46, 90, 14],
            "paragraphs": [{"runs": [{"text": "次ページへ", "link": "slide:2"}]}],
        }
    )
    data["slides"][1]["notes"] = "新しい発表者ノート"

    out = build(
        data,
        tmp_path / "master-only.pptx",
        template=enriched,
        base_dir=EXAMPLES,
        master_only=True,
    )
    # Template original file must never be modified.
    assert enriched.read_bytes() == before
    _assert_package_integrity(out)

    result = Template(out)
    assert len(result.ids) == 2
    assert result.size == Template(enriched).size
    assert [layout.name for layout in result.layouts] == ["白紙", "研究報告"]
    assert result.layouts[1].colors["accent1"] == "006B65"

    with ZipFile(out) as z:
        names = set(z.namelist())
        # Master resources & notesMaster preserved.
        assert "ppt/media/master-logo.svg" in names
        assert "ppt/notesMasters/notesMaster1.xml" in names
        # Old slide-only assets, old comments, old commentAuthors, old notesSlide1 stripped.
        assert "ppt/media/slide-only.png" not in names
        assert "ppt/comments/comment1.xml" not in names
        assert "ppt/commentAuthors.xml" not in names
        assert "ppt/notesSlides/notesSlide1.xml" not in names
        # New notesSlide2 exists and references notesMaster1.
        assert "ppt/notesSlides/notesSlide2.xml" in names
        assert b"notesMaster1.xml" in z.read("ppt/notesSlides/_rels/notesSlide2.xml.rels")
        # Old sections and custShowLst removed from presentation.xml.
        pres_raw = z.read(PRESENTATION)
        assert b"sectionLst" not in pres_raw
        assert b"custShowLst" not in pres_raw
        # Internal link on slide 1 targets slide2.xml (not slide3.xml!).
        assert b'Target="slide2.xml"' in z.read("ppt/slides/_rels/slide1.xml.rels")
        # Slide numbers reflect 2-slide deck (1 / 2, 2 / 2).
        pages = slide_parts(out)
        assert len(pages) == 2
        s1_text = "".join(t.text or "" for t in pages[0].findall(".//a:t", NS))
        s2_text = "".join(t.text or "" for t in pages[1].findall(".//a:t", NS))
        assert "1 / 2" in s1_text
        assert "2 / 2" in s2_text
        assert "テンプレート原本の表紙" not in s1_text


def test_template_append_master_only_direct_and_non_mutating(brand, tmp_path):
    base = Template(brand)
    orig_ids = list(base.ids)
    orig_parts = set(base.parts)
    orig_bytes = brand.read_bytes()

    size, compiled = compile_deck(
        spec(), EXAMPLES, base.without_slides(), None
    )
    out = tmp_path / "direct-append.pptx"
    with ZipFile(out, "w") as archive:
        from io import BytesIO

        # Verify direct Template.append(..., master_only=True) contract.
        buf = BytesIO()
        write_package(buf, size, compiled, template=base.without_slides())
        with ZipFile(buf) as rendered:
            for name in rendered.namelist():
                archive.writestr(name, rendered.read(name))

    # Also invoke base.append directly with master_only=True using a minimal writer.
    direct = tmp_path / "direct-call.pptx"
    called = []

    def dummy_write(number, slide, assets, layout_rel, content_types, reserved):
        called.append((number, layout_rel))
        slide_path = f"ppt/slides/slide{number}.xml"
        archive_ref.writestr(
            slide_path, ET.tostring(slide, encoding="utf-8", xml_declaration=True)
        )
        rels = ET.Element(f"{{{OPC}relationships}}Relationships")
        ET.SubElement(
            rels,
            f"{{{OPC}relationships}}Relationship",
            Id="rId1",
            Type=R + "/slideLayout",
            Target=layout_rel,
        )
        archive_ref.writestr(f"ppt/slides/_rels/slide{number}.xml.rels", opc_xml(rels))
        ET.SubElement(
            content_types,
            f"{{{OPC}content-types}}Override",
            PartName="/" + slide_path,
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        )

    with ZipFile(direct, "w") as archive_ref:
        base.append(archive_ref, compiled, dummy_write, master_only=True)

    assert [num for num, _ in called] == [1, 2]
    assert base.ids == orig_ids
    assert set(base.parts) == orig_parts
    assert brand.read_bytes() == orig_bytes
    _assert_package_integrity(direct)
    assert len(Template(direct).ids) == 2


def test_master_only_validate_review_and_cli(brand, tmp_path, monkeypatch, capsys):
    # validate() checks internal links against new slide count only.
    two_slide = spec()
    two_slide["slides"][0]["objects"].append(
        {
            "id": "link-bad",
            "type": "textbox",
            "box": [220, 46, 90, 14],
            "paragraphs": [{"runs": [{"text": "3枚目", "link": "slide:3"}]}],
        }
    )
    # Without master_only: 1 existing + 2 new = 3 slides -> valid.
    validate(two_slide, base_dir=EXAMPLES, template=brand)
    # With master_only: only 2 slides -> slide:3 rejected!
    with pytest.raises(ValueError, match="範囲外"):
        validate(two_slide, base_dir=EXAMPLES, template=brand, master_only=True)

    # Error cases.
    with pytest.raises(ValueError, match="テンプレート"):
        validate(spec("flow"), master_only=True)
    with pytest.raises(ValueError, match="テンプレート"):
        build(spec("flow"), tmp_path / "no-tpl.pptx", master_only=True)
    with pytest.raises(ValueError, match="真偽値"):
        validate(spec(), base_dir=EXAMPLES, template=brand, master_only="yes")  # type: ignore[arg-type]

    # CLI validate & build with --master-only.
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "validate",
            str(EXAMPLES / "template.json"),
            "--template",
            str(brand),
            "--master-only",
            "--no-profile",
        ],
    )
    assert main() == 0
    assert capsys.readouterr().out.strip() == "OK"

    cli_out = tmp_path / "cli-master-only.pptx"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "build",
            str(EXAMPLES / "template.json"),
            "--template",
            str(brand),
            "--master-only",
            "--no-profile",
            "-o",
            str(cli_out),
        ],
    )
    assert main() == 0
    capsys.readouterr()
    assert len(slide_parts(cli_out)) == 2
    _assert_package_integrity(cli_out)

    # review(..., master_only=True) records existing_slides=0 and master_only=True.
    monkeypatch.setattr(
        "pptx_forge.cli.preview",
        lambda deck, out, renderer: {"renderer": "none", "pages": 0},
    )
    project = tmp_path / "review-proj"
    rep = review(
        EXAMPLES / "template.json",
        project,
        "auto",
        profile=None,
        template=brand,
        master_only=True,
    )
    assert rep["template"]["existing_slides"] == 0
    assert rep["template"]["master_only"] is True
    assert len(slide_parts(Path(rep["deck"]))) == 2
    meta = json.loads((project / "history/v001/metadata.json").read_text(encoding="utf-8"))
    assert meta["template"]["master_only"] is True

    # CLI review --master-only exits 3 when renderer=="none" (stubbed) and produces 2 slides.
    cli_proj = tmp_path / "cli-review"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "review",
            str(EXAMPLES / "template.json"),
            "--template",
            str(brand),
            "--master-only",
            "--no-profile",
            "-o",
            str(cli_proj),
        ],
    )
    assert main() == 3
    cli_rep = json.loads(capsys.readouterr().out)
    assert cli_rep["template"]["master_only"] is True
    assert len(slide_parts(Path(cli_rep["deck"]))) == 2

    # CLI --master-only without --template fails cleanly.
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "validate",
            str(EXAMPLES / "flow.json"),
            "--master-only",
            "--no-profile",
        ],
    )
    with pytest.raises(SystemExit):
        main()


def _make_multi_master_no_notes_template(tmp_path: Path) -> Path:
    """Create a 2-master, 2-theme PPTX with sections and no notesMaster."""
    base = build(
        {
            "version": 1,
            "slides": [
                {
                    "objects": [
                        {
                            "id": "orig",
                            "type": "textbox",
                            "box": [10, 10, 100, 20],
                            "text": "既存スライド",
                        }
                    ]
                }
            ],
        },
        tmp_path / "seed-no-notes.pptx",
    )
    out = tmp_path / "multi-master-no-notes.pptx"
    with ZipFile(base) as src, ZipFile(out, "w") as dst:
        for name in src.namelist():
            raw = src.read(name)
            if name == PRESENTATION:
                root = ET.fromstring(raw)
                sm_list = root.find("p:sldMasterIdLst", NS)
                assert sm_list is not None
                sm2 = ET.SubElement(sm_list, f"{{{P}}}sldMasterId", id="2147483650")
                sm2.set(f"{{{R}}}id", "rId90")
                ext_lst = ET.SubElement(root, f"{{{P}}}extLst")
                ext = ET.SubElement(
                    ext_lst,
                    f"{{{P}}}ext",
                    uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}",
                )
                sec_lst = ET.SubElement(ext, f"{{{P14}}}sectionLst")
                sec = ET.SubElement(sec_lst, f"{{{P14}}}section", name="Main")
                sld_ids = ET.SubElement(sec, f"{{{P14}}}sldIdLst")
                ET.SubElement(sld_ids, f"{{{P14}}}sldId", id="256")
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif name == RELATIONS:
                rels = ET.fromstring(raw)
                ET.SubElement(
                    rels,
                    f"{{{OPC}relationships}}Relationship",
                    Id="rId90",
                    Type=R + "/slideMaster",
                    Target="slideMasters/slideMaster2.xml",
                )
                raw = opc_xml(rels)
            elif name == TYPES:
                types = ET.fromstring(raw)
                for part_name, ctype in (
                    (
                        "/ppt/theme/theme2.xml",
                        "application/vnd.openxmlformats-officedocument.theme+xml",
                    ),
                    (
                        "/ppt/slideMasters/slideMaster2.xml",
                        "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
                    ),
                    (
                        "/ppt/slideLayouts/slideLayout2.xml",
                        "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
                    ),
                ):
                    ET.SubElement(
                        types,
                        f"{{{OPC}content-types}}Override",
                        PartName=part_name,
                        ContentType=ctype,
                    )
                raw = opc_xml(types)
            dst.writestr(name, raw)

        # Second theme, master, and layout
        dst.writestr("ppt/theme/theme2.xml", src.read("ppt/theme/theme1.xml"))
        sm2_root = ET.fromstring(src.read("ppt/slideMasters/slideMaster1.xml"))
        layout_id = sm2_root.find(".//p:sldLayoutId", NS)
        assert layout_id is not None
        layout_id.set("id", "2147483651")
        dst.writestr(
            "ppt/slideMasters/slideMaster2.xml",
            ET.tostring(sm2_root, encoding="utf-8", xml_declaration=True),
        )
        sm2_rels = ET.Element("Relationships", xmlns=OPC + "relationships")
        ET.SubElement(
            sm2_rels,
            "Relationship",
            Id="rId1",
            Type=R + "/slideLayout",
            Target="../slideLayouts/slideLayout2.xml",
        )
        ET.SubElement(
            sm2_rels,
            "Relationship",
            Id="rId2",
            Type=R + "/theme",
            Target="../theme/theme2.xml",
        )
        dst.writestr("ppt/slideMasters/_rels/slideMaster2.xml.rels", opc_xml(sm2_rels))
        dst.writestr(
            "ppt/slideLayouts/slideLayout2.xml",
            src.read("ppt/slideLayouts/slideLayout1.xml"),
        )
        sl2_rels = ET.Element("Relationships", xmlns=OPC + "relationships")
        ET.SubElement(
            sl2_rels,
            "Relationship",
            Id="rId1",
            Type=R + "/slideMaster",
            Target="../slideMasters/slideMaster2.xml",
        )
        dst.writestr("ppt/slideLayouts/_rels/slideLayout2.xml.rels", opc_xml(sl2_rels))
    return out


@pytest.mark.parametrize("master_only", [False, True])
def test_template_without_notes_master_synthesizes_notes_master_and_theme(
    tmp_path: Path, master_only: bool
):
    tpl_path = _make_multi_master_no_notes_template(tmp_path)
    out = build(
        {
            "version": 1,
            "slides": [
                {
                    "notes": "追記スライドの発表メモ",
                    "objects": [
                        {
                            "id": "body",
                            "type": "textbox",
                            "box": [20, 20, 120, 25],
                            "text": "新規内容",
                        }
                    ],
                }
            ],
        },
        tmp_path / f"synthesized-{'master' if master_only else 'append'}.pptx",
        template=Template(tpl_path),
        layout=1,
        master_only=master_only,
    )
    _assert_package_integrity(out)

    with ZipFile(out) as z:
        names = set(z.namelist())
        assert "ppt/notesMasters/notesMaster1.xml" in names
        assert "ppt/theme/theme1.xml" in names
        assert "ppt/theme/theme2.xml" in names
        assert "ppt/theme/theme3.xml" in names

        ct = ET.fromstring(z.read(TYPES))
        overrides = {el.get("PartName") for el in ct if el.get("PartName")}
        assert "/ppt/notesMasters/notesMaster1.xml" in overrides
        assert "/ppt/theme/theme3.xml" in overrides

        nm_rels = {
            r.attrib["Type"]: r.attrib["Target"]
            for r in ET.fromstring(z.read("ppt/notesMasters/_rels/notesMaster1.xml.rels"))
        }
        assert nm_rels[R + "/theme"] == "../theme/theme3.xml"

        pres_rels = list(ET.fromstring(z.read(RELATIONS)))
        nm_pres_rels = [
            r for r in pres_rels if r.get("Type") == R + "/notesMaster"
        ]
        assert len(nm_pres_rels) == 1
        nm_rid = nm_pres_rels[0].attrib["Id"]
        assert nm_pres_rels[0].attrib["Target"] == "notesMasters/notesMaster1.xml"
        all_rids = [r.attrib["Id"] for r in pres_rels]
        assert len(all_rids) == len(set(all_rids))

        pres = ET.fromstring(z.read(PRESENTATION))
        child_tags = [el.tag.split("}")[-1] for el in pres]
        assert (
            child_tags.index("sldMasterIdLst")
            < child_tags.index("notesMasterIdLst")
            < child_tags.index("sldIdLst")
        )
        nm_id_el = pres.find("p:notesMasterIdLst/p:notesMasterId", NS)
        assert nm_id_el is not None
        assert nm_id_el.attrib[f"{{{R}}}id"] == nm_rid

        if master_only:
            assert b"sectionLst" not in z.read(PRESENTATION)
        else:
            assert b"sectionLst" in z.read(PRESENTATION)

        notes_rel_parts = sorted(
            n for n in names if n.startswith("ppt/notesSlides/_rels/") and n.endswith(".rels")
        )
        assert notes_rel_parts
        for rel_part in notes_rel_parts:
            targets = {
                r.attrib["Type"]: r.attrib["Target"]
                for r in ET.fromstring(z.read(rel_part))
            }
            assert R + "/slide" in targets
            assert targets[R + "/notesMaster"] == "../notesMasters/notesMaster1.xml"

    reloaded = Template(out)
    assert len(reloaded.masters) == 2
    assert len(reloaded.layouts) == 2

    # Alternative rendering smoke check only (not Windows PowerPoint verification).
    if master_only and shutil.which("soffice"):
        subprocess.run(
            [
                "soffice",
                "-env:UserInstallation=" + (tmp_path / "lo_profile").as_uri(),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp_path),
                str(out),
            ],
            check=True,
            timeout=60,
        )
        pdf_path = out.with_suffix(".pdf")
        assert pdf_path.is_file() and pdf_path.stat().st_size > 1000
