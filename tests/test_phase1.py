import json
import posixpath
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, validate
from pptx_forge.drawing import TRACKING
from pptx_forge.package import NS

ROOT = Path(__file__).resolve().parents[1]
EXAMPLE = ROOT / "examples/flow.json"


def spec(*items, **args):
    return {"version": 1, "slides": [{"objects": list(items)}], **args}


def xml(path, part="ppt/slides/slide1.xml"):
    with ZipFile(path) as archive:
        return ET.fromstring(archive.read(part))


def element(parent: ET.Element, path: str) -> ET.Element:
    node = parent.find(path, NS)
    assert node is not None, path
    return node


def test_package_and_relationships(tmp_path):
    data = json.loads(EXAMPLE.read_text(encoding="utf8"))
    data["slides"] *= 2
    path = build(data, tmp_path / "sub" / "demo.pptx")
    with ZipFile(path) as z:
        assert not z.testzip()
        assert "ppt/slides/slide2.xml" in z.namelist()
        for name in z.namelist():
            node = ET.fromstring(z.read(name))
            if name.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(name))
                for link in node:
                    assert (
                        posixpath.normpath(posixpath.join(base, link.attrib["Target"]))
                        in z.namelist()
                    )
    slide = xml(path)
    names = slide.findall(".//p:cNvPr", NS)
    assert len({e.get("id") for e in names}) == len(names)
    assert "混合工程" in {e.get("name") for e in names}
    assert slide.find(f".//{{{TRACKING}}}identity[@id='heat-body']") is not None
    assert len(slide.findall(".//p:grpSp/p:grpSp", NS)) == 5
    assert not slide.findall(".//p:pic", NS)


@pytest.mark.parametrize("unit,value", [("mm", 25.4), ("in", 1), ("pt", 72)])
def test_nested_coordinates(tmp_path, unit, value):
    group = {
        "type": "group",
        "id": "outer",
        "children": [
            {
                "type": "group",
                "id": "inner",
                "children": [
                    {
                        "type": "ellipse",
                        "id": "first",
                        "box": [value, value, value, value],
                    },
                    {"type": "rect", "id": "second", "box": [0, value, value, value]},
                ],
            },
            {"type": "diamond", "id": "third", "box": [value, 0, value, value]},
        ],
    }
    path = build(spec(group, unit=unit, aspect="4:3"), tmp_path / "nested.pptx")
    size = xml(path, "ppt/presentation.xml").find("p:sldSz", NS)
    assert size is not None
    assert size.attrib == {"cx": "9144000", "cy": "6858000"}
    groups = xml(path).findall(".//p:grpSp/p:grpSpPr/a:xfrm", NS)
    assert len(groups) == 2
    for xf, y, height in zip(groups, ("0", "914400"), ("1828800", "914400")):
        assert xf[0].attrib == xf[2].attrib == {"x": "0", "y": y}
        assert xf[1].attrib == xf[3].attrib == {"cx": "1828800", "cy": height}


def test_route(tmp_path):
    route = {
        "id": "r",
        "type": "route",
        "points": [[40, 40], [20, 40], [20, 10], [30, 20]],
        "start": "oval",
        "end": "triangle",
    }
    slide = xml(build(spec(route), tmp_path / "route.pptx"))
    segs = slide.findall(".//p:grpSp/p:cxnSp", NS)
    assert len(segs) == 3
    assert not slide.findall(".//a:stCxn", NS) and not slide.findall(".//a:endCxn", NS)
    for i, seg in enumerate(segs):
        xf = seg.find("p:spPr/a:xfrm", NS)
        assert xf is not None
        assert int(xf.attrib["flipH"]) == (i == 0)
        assert int(xf.attrib["flipV"]) == (i == 1)
        assert element(seg, ".//a:headEnd").get("type") == ("oval" if not i else "none")
        assert element(seg, ".//a:tailEnd").get("type") == (
            "triangle" if i == 2 else "none"
        )


def test_text_and_presets(tmp_path):
    kinds = [
        "rect",
        "round_rect",
        "ellipse",
        "diamond",
        "hexagon",
        "cylinder",
        "parallelogram",
        "textbox",
    ]
    items = [
        {"id": k, "type": k, "box": [i * 40, 10, 39, 35], "text": "混合 & A<B\n次"}
        for i, k in enumerate(kinds)
    ]
    slide = xml(build(spec(*items), tmp_path / "text.pptx"))
    assert len(slide.findall(".//p:sp", NS)) == 8
    assert len(slide.findall(".//a:noAutofit", NS)) == 8
    assert slide.find(".//p:cNvSpPr[@txBox='1']", NS) is not None
    assert element(slide, ".//a:t").text == "混合 & A<B"
    assert element(slide, ".//a:bodyPr").get("lIns") == "91440"
    assert element(slide, ".//a:ea").get("typeface") == "Meiryo UI"


@pytest.mark.parametrize(
    "item",
    [
        {},
        {"type": "group", "children": []},
        {"type": "route", "points": [[1, 1], [1, 1]]},
        {"type": "rect", "box": [0, 0, 40, -1]},
        {"type": "rect", "box": [0, 0, 400, 10]},
        {"type": "rect", "box": [0, 0, 10, 10], "text": "\x00"},
        {"type": "unsupported"},
        {"type": "ellipse", "box": [0, 0, 10, 10], "foo": 1},
    ],
)
def test_reject_invalid(item, tmp_path):
    path = tmp_path / "bad.pptx"
    with pytest.raises(ValueError, match="slide 1"):
        build(spec(dict(id="bad", **item)), path)
    assert not path.exists()


def test_duplicate_id_and_protection(tmp_path):
    thing = {"id": "a", "type": "rect", "box": [1, 1, 1, 1]}
    with pytest.raises(ValueError, match="重複"):
        validate(spec(thing, thing))
    path = tmp_path / "old.pptx"
    path.write_bytes(b"original")
    with pytest.raises(FileExistsError):
        build(spec(thing), path)
    assert path.read_bytes() == b"original"


def test_cli(tmp_path):
    path = tmp_path / "demo.pptx"
    for args in (["validate", EXAMPLE], ["build", EXAMPLE, "-o", path]):
        subprocess.run(
            [sys.executable, "-m", "pptx_forge", *args], cwd=ROOT / "src", check=True
        )
    assert path.exists()


def test_rich_text_valign_runs_script_bullets(tmp_path):
    obj = {
        "id": "rich",
        "type": "textbox",
        "box": [15, 20, 260, 120],
        "align": "left",
        "valign": "top",
        "paragraphs": [
            {
                "runs": [
                    {"text": "H"},
                    {"text": "2", "script": "sub"},
                    {"text": "O と 10"},
                    {"text": "3", "script": "super", "bold": True, "color": "C86337"},
                    {"text": " Pa", "font_pt": 14, "font": "Arial"},
                ]
            },
            {"text": "親項目", "bullet": True, "level": 0},
            {"text": "子項目", "bullet": "▪", "level": 1, "align": "right"},
            {"text": "番号項目", "bullet": {"type": "number", "start": 2}, "level": 2},
            {"runs": [{"text": "改行1\n改行2"}]},
        ],
    }
    bottom_obj = {
        "id": "btm",
        "type": "rect",
        "box": [15, 145, 100, 30],
        "text": "下揃え",
        "valign": "bottom",
    }
    slide = xml(build(spec(obj, bottom_obj), tmp_path / "rich.pptx"))
    shapes = slide.findall(".//p:sp", NS)
    assert len(shapes) == 2
    assert len(slide.findall(".//a:noAutofit", NS)) == 2
    assert element(shapes[0], ".//a:bodyPr").get("anchor") == "t"
    assert element(shapes[1], ".//a:bodyPr").get("anchor") == "b"

    paras = shapes[0].findall(".//p:txBody/a:p", NS)
    assert len(paras) == 5
    rprs = paras[0].findall("a:r/a:rPr", NS)
    assert rprs[1].get("baseline") == "-25000"
    assert rprs[3].get("baseline") == "30000"
    assert rprs[3].get("b") == "1"
    assert element(rprs[3], "a:solidFill/a:srgbClr").get("val") == "C86337"
    assert rprs[4].get("sz") == "1400"
    assert element(rprs[4], "a:latin").get("typeface") == "Arial"

    p1 = element(paras[1], "a:pPr")
    assert p1.get("marL") == "228600" and p1.get("indent") == "-228600"
    assert element(p1, "a:buChar").get("char") == "•"

    p2 = element(paras[2], "a:pPr")
    assert p2.get("lvl") == "1" and p2.get("algn") == "r"
    assert element(p2, "a:buChar").get("char") == "▪"

    p3 = element(paras[3], "a:pPr")
    assert p3.get("lvl") == "2" and p3.get("marL") == "685800"
    auto = element(p3, "a:buAutoNum")
    assert auto.get("type") == "arabicPeriod" and auto.get("startAt") == "2"

    assert len(paras[4].findall("a:br", NS)) == 1
    assert [t.text for t in paras[4].findall("a:r/a:t", NS)] == ["改行1", "改行2"]


def test_links_notes_footer_and_slide_number(tmp_path):
    from pptx_forge import reverse

    deck = {
        "version": 1,
        "footer": "社外秘ドラフト",
        "slide_number": {"show_total": True},
        "slides": [
            {
                "notes": "1枚目の原稿\n2行目の補足",
                "objects": [
                    {
                        "id": "nav",
                        "type": "textbox",
                        "box": [20, 20, 200, 40],
                        "paragraphs": [
                            {
                                "runs": [
                                    {
                                        "text": "仕様書",
                                        "link": "https://example.com/spec?v=1&lang=ja",
                                    },
                                    {"text": " / "},
                                    {"text": "付録へ", "link": {"slide": 2}},
                                    {"text": " / "},
                                    {"text": "文字列指定", "link": "slide:2"},
                                ]
                            }
                        ],
                    }
                ],
            },
            {
                "footer": "",
                "slide_number": False,
                "notes": "2枚目の原稿",
                "objects": [
                    {"id": "p2", "type": "rect", "box": [20, 20, 80, 30], "text": "付録"}
                ],
            },
        ],
    }
    path = build(deck, tmp_path / "links_notes.pptx")
    with ZipFile(path) as z:
        assert not z.testzip()
        names = set(z.namelist())
        assert "ppt/notesSlides/notesSlide1.xml" in names
        assert "ppt/notesSlides/notesSlide2.xml" in names
        assert "ppt/notesMasters/notesMaster1.xml" in names
        types = z.read("[Content_Types].xml")
        assert b"presentationml.notesSlide+xml" in types
        assert b"presentationml.notesMaster+xml" in types

        slide1 = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        clicks = slide1.findall(".//a:hlinkClick", NS)
        assert len(clicks) == 3
        rid_attr = f"{{{NS['r']}}}id"
        assert clicks[0].get("action") is None
        assert clicks[1].get("action") == "ppaction://hlinksldjump"
        assert clicks[2].get("action") == "ppaction://hlinksldjump"

        rels1 = {
            rel.attrib["Id"]: rel.attrib
            for rel in ET.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        }
        ext_rel = rels1[clicks[0].attrib[rid_attr]]
        assert ext_rel["Target"] == "https://example.com/spec?v=1&lang=ja"
        assert ext_rel["TargetMode"] == "External"
        assert ext_rel["Type"].endswith("/hyperlink")

        int_rel1 = rels1[clicks[1].attrib[rid_attr]]
        assert int_rel1["Target"] == "slide2.xml"
        assert "TargetMode" not in int_rel1
        assert int_rel1["Type"].endswith("/slide")

        int_rel2 = rels1[clicks[2].attrib[rid_attr]]
        assert int_rel2["Target"] == "slide2.xml"

        note_rels = ET.fromstring(z.read("ppt/notesSlides/_rels/notesSlide1.xml.rels"))
        note_targets = {rel.attrib["Target"] for rel in note_rels}
        assert "../slides/slide1.xml" in note_targets
        assert "../notesMasters/notesMaster1.xml" in note_targets

        assert any(
            rel["Target"] == "../notesSlides/notesSlide1.xml" for rel in rels1.values()
        )

        # Footer and dynamic slide number field on slide 1, suppressed on slide 2
        texts1 = [t.text for t in slide1.findall(".//a:t", NS)]
        assert "社外秘ドラフト" in texts1
        fld = element(slide1, ".//a:fld[@type='slidenum']")
        assert element(fld, "a:t").text == "1"
        assert " / 2" in texts1
        assert len(slide1.findall(".//a:noAutofit", NS)) == 3

        slide2 = ET.fromstring(z.read("ppt/slides/slide2.xml"))
        assert slide2.find(".//a:fld[@type='slidenum']", NS) is None
        assert "社外秘ドラフト" not in [t.text for t in slide2.findall(".//a:t", NS)]

    # Round-trip notes reading and rebuild via reverse()
    rev_dir = tmp_path / "rev"
    report = reverse(path, rev_dir, "none")
    assert report["changed_parts"] == []
    assert (rev_dir / "notes" / "slide_01.txt").read_text(
        encoding="utf-8"
    ) == "1枚目の原稿\n2行目の補足"
    assert (rev_dir / "notes" / "slide_02.txt").read_text(
        encoding="utf-8"
    ) == "2枚目の原稿"
    rev_spec = json.loads((rev_dir / "spec.json").read_text(encoding="utf-8"))
    rebuilt = build(rev_spec, tmp_path / "rebuilt.pptx", base_dir=rev_dir)
    assert rebuilt.exists()


def test_mixed_assets_rid_integrity(tmp_path):
    import base64

    png = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
    )
    (tmp_path / "dot.png").write_bytes(png)
    deck = {
        "version": 1,
        "slides": [
            {
                "notes": "混在アセットのノート",
                "objects": [
                    {
                        "id": "link1",
                        "type": "textbox",
                        "box": [10, 10, 100, 20],
                        "paragraphs": [
                            {
                                "runs": [
                                    {"text": "外部", "link": "https://example.com"},
                                    {"text": "次", "link": {"slide": 2}},
                                ]
                            }
                        ],
                    },
                    {
                        "id": "pic",
                        "type": "image",
                        "source": "dot.png",
                        "box": [10, 40, 40, 30],
                    },
                    {
                        "id": "ch",
                        "type": "chart",
                        "kind": "histogram",
                        "box": [60, 40, 150, 90],
                        "rows": [["項目", "値"], ["A", 1], ["B", 3], ["C", 2]],
                    },
                ],
            },
            {
                "objects": [
                    {"id": "p2", "type": "rect", "box": [10, 10, 50, 20], "text": "P2"}
                ]
            },
        ],
    }
    path = build(deck, tmp_path / "mixed.pptx", base_dir=tmp_path)
    with ZipFile(path) as z:
        assert not z.testzip()
        slide1 = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        rels = {
            rel.attrib["Id"]: rel.attrib
            for rel in ET.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        }
        rid_attr = f"{{{NS['r']}}}id"
        embed_attr = f"{{{NS['r']}}}embed"
        clicks = slide1.findall(".//a:hlinkClick", NS)
        assert rels[clicks[0].attrib[rid_attr]]["Target"] == "https://example.com"
        assert rels[clicks[1].attrib[rid_attr]]["Target"] == "slide2.xml"
        blip = element(slide1, ".//a:blip")
        assert rels[blip.attrib[embed_attr]]["Target"].startswith("../media/image1_")
        cx = element(slide1, ".//cx:chart")
        assert rels[cx.attrib[rid_attr]]["Target"].startswith("../charts/chart1_")
        assert any(
            rel["Target"] == "../notesSlides/notesSlide1.xml" for rel in rels.values()
        )


def test_template_mode_notes_links_and_collision(tmp_path):
    from pptx_forge.template import Template

    base = build(
        {
            "version": 1,
            "slides": [
                {
                    "notes": "原本ノート",
                    "objects": [
                        {
                            "id": "cover",
                            "type": "rect",
                            "box": [10, 10, 80, 30],
                            "text": "表紙",
                        }
                    ],
                }
            ],
        },
        tmp_path / "base.pptx",
    )
    # Inject a pre-existing notesSlide2.xml to verify case-insensitive collision avoidance
    collision_base = tmp_path / "collision_base.pptx"
    with ZipFile(base) as src, ZipFile(collision_base, "w") as dst:
        for name in src.namelist():
            dst.writestr(name, src.read(name))
        dst.writestr(
            "ppt/notesSlides/notesSlide2.xml",
            src.read("ppt/notesSlides/notesSlide1.xml"),
        )

    addon = {
        "version": 1,
        "footer": "テンプレ追記",
        "slide_number": True,
        "slides": [
            {
                "notes": "追記ページ1ノート",
                "objects": [
                    {
                        "id": "jump",
                        "type": "textbox",
                        "box": [20, 20, 180, 30],
                        "paragraphs": [
                            {
                                "runs": [
                                    {"text": "表紙へ", "link": {"slide": 1}},
                                    {"text": " / "},
                                    {"text": "次へ", "link": "slide:3"},
                                    {"text": " / "},
                                    {"text": "外部", "link": "https://example.org"},
                                ]
                            }
                        ],
                    }
                ],
            },
            {
                "notes": "追記ページ2ノート",
                "objects": [
                    {"id": "end", "type": "rect", "box": [20, 20, 80, 30], "text": "終"}
                ],
            },
        ],
    }
    out = build(addon, tmp_path / "out.pptx", template=Template(collision_base))
    with ZipFile(out) as z:
        assert not z.testzip()
        names = set(z.namelist())
        assert "ppt/notesSlides/notesSlide2x.xml" in names
        assert "ppt/notesSlides/notesSlide3.xml" in names
        for rel_name in (n for n in names if n.endswith(".rels")):
            base_dir = posixpath.dirname(posixpath.dirname(rel_name))
            for link in ET.fromstring(z.read(rel_name)):
                if link.get("TargetMode") != "External":
                    resolved = posixpath.normpath(
                        posixpath.join(base_dir, link.attrib["Target"])
                    ).lstrip("/")
                    assert resolved in names, (rel_name, link.attrib["Target"])

        rels2 = {
            rel.attrib["Id"]: rel.attrib
            for rel in ET.fromstring(z.read("ppt/slides/_rels/slide2.xml.rels"))
        }
        targets2 = {r["Target"] for r in rels2.values()}
        assert "slide1.xml" in targets2
        assert "slide3.xml" in targets2
        assert "https://example.org" in targets2
        assert "../notesSlides/notesSlide2x.xml" in targets2
        slide2 = ET.fromstring(z.read("ppt/slides/slide2.xml"))
        assert element(slide2, ".//a:fld[@type='slidenum']/a:t").text == "2"


@pytest.mark.parametrize(
    "bad_spec",
    [
        spec({"id": "a", "type": "textbox", "box": [0, 0, 50, 20], "valign": "mid"}),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "text": "x",
                "paragraphs": [{"text": "y"}],
            }
        ),
        spec({"id": "a", "type": "textbox", "box": [0, 0, 50, 20], "paragraphs": []}),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"text": "x", "level": 9}],
            }
        ),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"text": "x", "bullet": "bad_bullet"}],
            }
        ),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"runs": [{"text": "x", "script": "mega"}]}],
            }
        ),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"runs": [{"text": "x", "link": "javascript:alert(1)"}]}],
            }
        ),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"runs": [{"text": "x", "link": {"slide": 2}}]}],
            }
        ),
        spec(
            {
                "id": "a",
                "type": "textbox",
                "box": [0, 0, 50, 20],
                "paragraphs": [{"runs": [{"text": "x", "link": "slide:0"}]}],
            }
        ),
        {"version": 1, "slides": [{"objects": [], "notes": 123}]},
        {"version": 1, "slides": [{"objects": [], "footer": 123}]},
        {"version": 1, "slides": [{"objects": [], "slide_number": "yes"}]},
    ],
)
def test_reject_invalid_rich_text_and_notes(bad_spec):
    with pytest.raises(ValueError):
        validate(bad_spec)


def test_build_with_notes_separates_slide_and_notes_master_themes(tmp_path):
    from pptx_forge.package import R

    out = build(
        {
            "version": 1,
            "slides": [
                {
                    "notes": "発表メモ",
                    "objects": [
                        {
                            "id": "title",
                            "type": "textbox",
                            "box": [10, 10, 100, 20],
                            "text": "テスト",
                        }
                    ],
                }
            ],
        },
        tmp_path / "notes-themes.pptx",
    )
    with ZipFile(out) as z:
        assert not z.testzip()
        names = set(z.namelist())
        assert "ppt/theme/theme1.xml" in names
        assert "ppt/theme/theme2.xml" in names
        ct = z.read("[Content_Types].xml").decode("utf-8")
        assert 'PartName="/ppt/theme/theme1.xml"' in ct
        assert 'PartName="/ppt/theme/theme2.xml"' in ct
        sm_rels = {
            r.attrib["Type"]: r.attrib["Target"]
            for r in ET.fromstring(z.read("ppt/slideMasters/_rels/slideMaster1.xml.rels"))
        }
        nm_rels = {
            r.attrib["Type"]: r.attrib["Target"]
            for r in ET.fromstring(z.read("ppt/notesMasters/_rels/notesMaster1.xml.rels"))
        }
        assert sm_rels[R + "/theme"] == "../theme/theme1.xml"
        assert nm_rels[R + "/theme"] == "../theme/theme2.xml"
        ns_rels = {
            r.attrib["Type"]: r.attrib["Target"]
            for r in ET.fromstring(z.read("ppt/notesSlides/_rels/notesSlide1.xml.rels"))
        }
        assert ns_rels[R + "/notesMaster"] == "../notesMasters/notesMaster1.xml"
