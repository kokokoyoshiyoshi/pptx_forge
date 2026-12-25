import base64
import importlib
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, reverse, validate
from pptx_forge.cli import main as cli_main
from pptx_forge.cli import review, snapshot
from pptx_forge.drawing import normalize_svg
from pptx_forge.hygiene import inspect_hygiene
from pptx_forge.molecule import (
    RDKIT_PYTHON_ENV,
    _pixel_dimensions,
    render_mol_files,
    render_molecule,
)
from pptx_forge.package import ASVG, NS, SVG_BLIP_URI, R
from pptx_forge.preflight import inspect_deck
from pptx_forge.template import Template

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
)
SAMPLE_SVG = (
    b"<?xml version='1.0' encoding='iso-8859-1'?>\n"
    b"<svg xmlns='http://www.w3.org/2000/svg' width='120' height='80' viewBox='0 0 120 80'>"
    b"<rect width='120' height='80' fill='#ffffff'/>"
    b"<line x1='20' y1='40' x2='100' y2='40' stroke='#000000' stroke-width='2'/>"
    b"</svg>"
)


def _has_rdkit() -> bool:
    if os.environ.get(RDKIT_PYTHON_ENV, "").strip():
        return True
    try:
        importlib.import_module("rdkit.Chem")
        return True
    except ImportError:
        return False


requires_rdkit = pytest.mark.skipif(
    not _has_rdkit(),
    reason="RDKit is not installed and PPTX_FORGE_RDKIT_PYTHON is not set",
)


def _deck(objects):
    return {"version": 1, "unit": "mm", "aspect": "16:9", "slides": [{"objects": objects}]}


def _make_template_with_slot(path: Path) -> Path:
    base_pptx = build(
        _deck([{"id": "seed", "type": "textbox", "box": [20, 20, 100, 20], "text": "seed"}]),
        path.with_name("seed.pptx"),
    )
    with ZipFile(base_pptx) as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            raw = src.read(name)
            if name == "ppt/slideLayouts/slideLayout1.xml":
                root = ET.fromstring(raw)
                sp_tree = root.find(".//p:spTree", NS)
                assert sp_tree is not None
                sp = ET.SubElement(sp_tree, f"{{{NS['p']}}}sp")
                nv = ET.SubElement(sp, f"{{{NS['p']}}}nvSpPr")
                ET.SubElement(nv, f"{{{NS['p']}}}cNvPr", id="10", name="Content Slot")
                ET.SubElement(nv, f"{{{NS['p']}}}cNvSpPr")
                nv_pr = ET.SubElement(nv, f"{{{NS['p']}}}nvPr")
                ET.SubElement(nv_pr, f"{{{NS['p']}}}ph", type="obj", idx="1")
                sp_pr = ET.SubElement(sp, f"{{{NS['p']}}}spPr")
                xfrm = ET.SubElement(sp_pr, f"{{{NS['a']}}}xfrm")
                ET.SubElement(xfrm, f"{{{NS['a']}}}off", x="720000", y="1080000")
                ET.SubElement(xfrm, f"{{{NS['a']}}}ext", cx="4320000", cy="2880000")
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            dst.writestr(name, raw)
    return path


# ---------------------------------------------------------------------------
# Tests that must pass WITHOUT RDKit
# ---------------------------------------------------------------------------


def test_image_without_svg_source_backward_compatible(tmp_path):
    (tmp_path / "photo.png").write_bytes(PNG)
    out = build(
        _deck(
            [
                {
                    "id": "pic1",
                    "type": "image",
                    "source": "photo.png",
                    "box": [20, 20, 80, 60],
                }
            ]
        ),
        tmp_path / "plain.pptx",
        base_dir=tmp_path,
    )
    with ZipFile(out) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        blip = slide.find(".//p:pic/p:blipFill/a:blip", NS)
        assert blip is not None
        assert blip.get(f"{{{R}}}embed") == "rId2"
        assert blip.find("a:extLst", NS) is None
        c_nv_pr = slide.find(".//p:pic/p:nvPicPr/p:cNvPr", NS)
        assert c_nv_pr is not None
        assert c_nv_pr.get("descr") is None
        types_xml = z.read("[Content_Types].xml").decode("utf-8")
        assert "image/svg+xml" not in types_xml


def test_image_with_svg_source_ooxml_preflight_hygiene_reverse(tmp_path):
    (tmp_path / "mol.png").write_bytes(PNG)
    (tmp_path / "mol.svg").write_bytes(SAMPLE_SVG)
    spec = _deck(
        [
            {
                "id": "mol_pic",
                "name": "構造式サンプル",
                "type": "image",
                "source": "mol.png",
                "svg_source": "mol.svg",
                "alt_text": "アスピリンの2次元構造式",
                "box": [20, 25, 120, 80],
            }
        ]
    )
    out = build(spec, tmp_path / "svgblip.pptx", base_dir=tmp_path)

    with ZipFile(out) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        c_nv_pr = slide.find(".//p:pic/p:nvPicPr/p:cNvPr", NS)
        assert c_nv_pr is not None
        assert c_nv_pr.get("descr") == "アスピリンの2次元構造式"

        blip = slide.find(".//p:pic/p:blipFill/a:blip", NS)
        assert blip is not None
        png_rid = blip.get(f"{{{R}}}embed")
        ext = blip.find(f"a:extLst/a:ext[@uri='{SVG_BLIP_URI}']", NS)
        assert ext is not None
        svg_blip = ext.find(f"{{{ASVG}}}svgBlip")
        assert svg_blip is not None
        svg_rid = svg_blip.get(f"{{{R}}}embed")
        assert png_rid == "rId2"
        assert svg_rid == "rId3"

        rels = ET.fromstring(z.read("ppt/slides/_rels/slide1.xml.rels"))
        rel_map = {el.attrib["Id"]: (el.attrib["Type"], el.attrib["Target"]) for el in rels}
        assert rel_map["rId2"] == (R + "/image", "../media/image1_1.png")
        assert rel_map["rId3"] == (R + "/image", "../media/image1_2.svg")

        types = ET.fromstring(z.read("[Content_Types].xml"))
        overrides = {
            el.get("PartName"): el.get("ContentType")
            for el in types
            if el.get("PartName")
        }
        assert overrides["/ppt/media/image1_1.png"] == "image/png"
        assert overrides["/ppt/media/image1_2.svg"] == "image/svg+xml"

        stored_svg = z.read("ppt/media/image1_2.svg").decode("utf-8")
        assert "encoding='utf-8'" in stored_svg
        assert "iso-8859-1" not in stored_svg.lower()

    preflight_report = inspect_deck(out)
    page = preflight_report["pages"][0]
    assert page["issues"] == []
    assert not any(item["code"] == "alt_text" for item in page["visual_review"])

    hygiene_report = inspect_hygiene(out)
    assert hygiene_report["unreferenced_media"] == []

    rev_report = reverse(out, tmp_path / "reversed", renderer="none")
    assert rev_report["changed_parts"] == []
    assert "ppt/media/image1_2.svg" in rev_report["assets"]


def test_normalize_svg_encodings_and_security():
    iso_svg = (
        b"<?xml version='1.0' encoding='iso-8859-1'?>"
        b"<svg xmlns='http://www.w3.org/2000/svg'><text>caf\xe9</text></svg>"
    )
    normalized = normalize_svg(iso_svg)
    text = normalized.decode("utf-8")
    assert "encoding='utf-8'" in text
    assert "café" in text

    utf8_bom_svg = "\ufeff<svg xmlns='http://www.w3.org/2000/svg'><text>化学</text></svg>".encode(
        "utf-8"
    )
    assert normalize_svg(utf8_bom_svg).decode("utf-8").startswith("<svg")


@pytest.mark.parametrize(
    "bad_svg, match",
    [
        (b"<!DOCTYPE svg PUBLIC '-//W3C//DTD SVG 1.1//EN' 'x'><svg/>", "DOCTYPE"),
        (
            b"<?xml version='1.0'?><?xml-stylesheet type='text/css' href='a.css'?><svg/>",
            "xml-stylesheet",
        ),
        (b"<svg xmlns='http://www.w3.org/2000/svg'><script>alert(1)</script></svg>", "script"),
        (b"<svg xmlns='http://www.w3.org/2000/svg'><SCRIPT/></svg>", "script"),
        (
            b"<svg:svg xmlns:svg='http://www.w3.org/2000/svg'><svg:script/></svg:svg>",
            "script",
        ),
        (b"<html><body>not svg</body></html>", "SVG"),
        (b"<svg><unclosed></svg>", "XML"),
        (b"<?xml version='1.0' encoding='shift_jis'?><svg/>", "文字コード"),
        (b"", "空"),
    ],
)
def test_normalize_svg_rejects_unsafe_or_invalid(bad_svg, match):
    with pytest.raises(ValueError, match=match):
        normalize_svg(bad_svg)


def test_image_svg_source_rejects_unsafe_svg(tmp_path):
    (tmp_path / "mol.png").write_bytes(PNG)
    (tmp_path / "bad.svg").write_bytes(
        b"<svg xmlns='http://www.w3.org/2000/svg'><script>evil()</script></svg>"
    )
    spec = _deck(
        [
            {
                "id": "bad_pic",
                "type": "image",
                "source": "mol.png",
                "svg_source": "bad.svg",
                "box": [20, 20, 80, 60],
            }
        ]
    )
    with pytest.raises(ValueError, match="script"):
        validate(spec, base_dir=tmp_path)


def test_pixel_dimensions_preserve_aspect_and_clamp():
    assert _pixel_dimensions(100, 50, 300) == (1181, 591)
    w_small, h_small = _pixel_dimensions(10, 5, 150)
    assert (w_small, h_small) == (240, 120)
    w_big, h_big = _pixel_dimensions(500, 250, 600)
    assert (w_big, h_big) == (4096, 2048)
    w_ribbon, h_ribbon = _pixel_dimensions(1000, 1, 300)
    assert w_ribbon == 4096 and h_ribbon == 120


def test_molecule_mocked_build_group_and_template_slot(tmp_path, monkeypatch):
    calls = []

    def fake_render(obj, width_mm, height_mm):
        calls.append((obj.get("id"), round(width_mm, 2), round(height_mm, 2)))
        return SAMPLE_SVG, PNG

    monkeypatch.setattr("pptx_forge.molecule.render_molecule", fake_render)

    spec = _deck(
        [
            {
                "id": "mol_top",
                "name": "エタノール",
                "type": "molecule",
                "box": [20, 20, 100, 70],
                "smiles": "CCO",
                "style": "acs1996",
            },
            {
                "id": "mol_group",
                "type": "group",
                "children": [
                    {
                        "id": "mol_child",
                        "type": "molecule",
                        "box": [140, 20, 120, 70],
                        "reaction": "CC(=O)O.CCO>>CC(=O)OCC.O",
                    }
                ],
            },
        ]
    )
    out = build(spec, tmp_path / "mock_mol.pptx")
    assert calls == [("mol_top", 100.0, 70.0), ("mol_child", 120.0, 70.0)]

    with ZipFile(out) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        pics = slide.findall(".//p:pic", NS)
        assert len(pics) == 2
        descrs = [
            c_nv_pr.attrib.get("descr")
            for pic in pics
            if (c_nv_pr := pic.find("p:nvPicPr/p:cNvPr", NS)) is not None
        ]
        assert descrs == ["エタノール", "CC(=O)O.CCO>>CC(=O)OCC.O"]
        svg_blips = slide.findall(f".//{{{ASVG}}}svgBlip")
        assert len(svg_blips) == 2

    preflight_report = inspect_deck(out)
    assert preflight_report["pages"][0]["issues"] == []
    assert not any(
        item["code"] == "alt_text" for item in preflight_report["pages"][0]["visual_review"]
    )

    # Template slot placement
    tpl_path = _make_template_with_slot(tmp_path / "tpl.pptx")
    tpl = Template(tpl_path)
    slot_spec = _deck(
        [
            {
                "id": "mol_slot",
                "type": "molecule",
                "slot": 1,
                "smiles": "c1ccccc1",
            }
        ]
    )
    slot_out = build(slot_spec, tmp_path / "slot_mol.pptx", template=tpl)
    with ZipFile(slot_out) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide2.xml"))
        assert slide.find(f".//{{{ASVG}}}svgBlip") is not None


@pytest.mark.parametrize(
    "obj, match",
    [
        ({"id": "m", "type": "molecule", "box": [10, 10, 80, 60]}, "いずれか一方"),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "reaction": "A>>B",
            },
            "いずれか一方",
        ),
        (
            {"id": "m", "type": "molecule", "box": [10, 10, 80, 60], "smiles": "   "},
            "smiles が空",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "style": "fancy",
            },
            "style",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "dpi": 50,
            },
            "dpi",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "dpi": 1200,
            },
            "dpi",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "transparent": "yes",
            },
            "transparent",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "highlight_color": "red",
            },
            "不正な色",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "highlight_atoms": [-1],
            },
            "highlight_atoms",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "highlight_atoms": [True],
            },
            "highlight_atoms",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "reaction": "A>>B",
                "highlight_smarts": "C",
            },
            "reaction では highlight_smarts",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "reaction": "A>>B",
                "legend": "rxn",
            },
            "reaction では legend",
        ),
        (
            {
                "id": "m",
                "type": "molecule",
                "box": [10, 10, 80, 60],
                "smiles": "CCO",
                "unknown_key": 1,
            },
            "未対応の項目",
        ),
    ],
)
def test_molecule_validation_errors_without_rdkit(obj, match):
    with pytest.raises(ValueError, match=match):
        validate(_deck([obj]))


def test_missing_rdkit_error_message(monkeypatch):
    monkeypatch.delenv(RDKIT_PYTHON_ENV, raising=False)

    def raise_import_error(_payload):
        raise ImportError("No module named 'rdkit'")

    monkeypatch.setattr("pptx_forge.molecule._render_payload_with_rdkit", raise_import_error)
    with pytest.raises(ValueError) as exc_info:
        render_molecule({"smiles": "CCO"}, 100, 60)
    message = str(exc_info.value)
    assert 'pptx-forge[chem]' in message
    assert "pip install rdkit" in message
    assert RDKIT_PYTHON_ENV in message


def test_snapshot_freezes_image_svg_source_and_molecule_for_rdkit_free_rebuild(
    tmp_path, monkeypatch
):
    (tmp_path / "fig.png").write_bytes(PNG)
    (tmp_path / "fig.svg").write_bytes(SAMPLE_SVG)

    monkeypatch.setattr(
        "pptx_forge.molecule.render_molecule", lambda obj, w, h: (SAMPLE_SVG, PNG)
    )
    monkeypatch.setattr(
        "pptx_forge.cli.render_molecule", lambda obj, w, h: (SAMPLE_SVG, PNG)
    )
    monkeypatch.setattr("pptx_forge.cli.preview", lambda *args: {"renderer": "none"})

    spec_data = _deck(
        [
            {
                "id": "img1",
                "type": "image",
                "source": "fig.png",
                "svg_source": "fig.svg",
                "alt_text": "既存SVG図",
                "box": [15, 20, 120, 80],
            },
            {
                "id": "mol1",
                "name": "凍結分子",
                "type": "molecule",
                "smiles": "CC(=O)Oc1ccccc1C(=O)O",
                "rdkit_python": "dummy-python",
                "box": [160, 20, 120, 80],
            },
        ]
    )
    spec_file = tmp_path / "deck.json"
    spec_file.write_text(json.dumps(spec_data, ensure_ascii=False), encoding="utf-8")

    report = review(spec_file, tmp_path / "proj", "auto")
    rev_dir = Path(report["deck"]).parent
    frozen_spec = json.loads((rev_dir / "spec.json").read_text(encoding="utf-8"))

    # Original files can be deleted and RDKit disabled; frozen spec must rebuild cleanly
    (tmp_path / "fig.png").unlink()
    (tmp_path / "fig.svg").unlink()
    objs = frozen_spec["slides"][0]["objects"]
    assert objs[0]["type"] == "image"
    assert objs[0]["svg_source"] == "image_001.svg"
    assert objs[1]["type"] == "image"
    assert objs[1]["source"] == "image_002.png"
    assert objs[1]["svg_source"] == "image_002.svg"
    assert objs[1]["alt_text"] == "凍結分子"
    assert "smiles" not in objs[1]
    assert "rdkit_python" not in objs[1]

    def fail_render(*_args, **_kwargs):
        raise AssertionError("render_molecule must not be called when rebuilding frozen spec")

    monkeypatch.delenv(RDKIT_PYTHON_ENV, raising=False)
    monkeypatch.setattr("pptx_forge.molecule.render_molecule", fail_render)
    rebuilt = build(frozen_spec, tmp_path / "rebuilt.pptx", base_dir=rev_dir)
    with ZipFile(rebuilt) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert len(slide.findall(f".//{{{ASVG}}}svgBlip")) == 2


def test_snapshot_direct_molecule_inside_group(tmp_path, monkeypatch):
    monkeypatch.setattr(
        "pptx_forge.cli.render_molecule", lambda obj, w, h: (SAMPLE_SVG, PNG)
    )
    spec = _deck(
        [
            {
                "id": "g",
                "type": "group",
                "children": [
                    {
                        "id": "m1",
                        "type": "molecule",
                        "smiles": "CCO",
                        "box": [20, 20, 90, 60],
                    }
                ],
            }
        ]
    )
    rev = tmp_path / "rev"
    rev.mkdir()
    snapshot(spec, tmp_path, rev)
    child = spec["slides"][0]["objects"][0]["children"][0]
    assert child["type"] == "image"
    assert child["alt_text"] == "CCO"
    assert (rev / child["source"]).is_file()
    assert (rev / child["svg_source"]).is_file()


# ---------------------------------------------------------------------------
# Real RDKit integration tests (skipped when RDKit is unavailable)
# ---------------------------------------------------------------------------


@requires_rdkit
def test_rdkit_aspirin_chiral_highlights_and_reaction_roundtrip(tmp_path):
    spec = _deck(
        [
            {
                "id": "aspirin",
                "name": "アスピリン",
                "type": "molecule",
                "box": [15, 20, 95, 70],
                "smiles": "CC(=O)Oc1ccccc1C(=O)O",
                "style": "acs1996",
                "highlight_smarts": [
                    {"smarts": "C(=O)O", "color": "#F4A261"},
                    {"smarts": "c1ccccc1", "color": "#A8DADC"},
                ],
                "legend": "Aspirin",
                "transparent": True,
                "dpi": 300,
            },
            {
                "id": "l_alanine",
                "name": "L-アラニン",
                "type": "molecule",
                "box": [120, 20, 90, 70],
                "smiles": "C[C@H](N)C(=O)O",
                "style": "standard",
                "highlight_atoms": [1, 2],
                "highlight_color": "E76F51",
                "legend": "L-Alanine",
            },
            {
                "id": "ester_rxn",
                "name": "エステル化反応",
                "type": "molecule",
                "box": [15, 105, 290, 65],
                "reaction": "CC(=O)O.CCO>>CC(=O)OCC.O",
                "dpi": 200,
            },
        ]
    )
    out = build(spec, tmp_path / "chem_deck.pptx")

    with ZipFile(out) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        assert len(slide.findall(f".//{{{ASVG}}}svgBlip")) == 3
        svg_parts = [n for n in z.namelist() if n.startswith("ppt/media/") and n.endswith(".svg")]
        png_parts = [n for n in z.namelist() if n.startswith("ppt/media/") and n.endswith(".png")]
        assert len(svg_parts) == 3
        assert len(png_parts) == 3
        for part in svg_parts:
            text = z.read(part).decode("utf-8")
            assert "<svg" in text
            assert "iso-8859-1" not in text.lower()
        # Highlight colors should appear in aspirin SVG
        aspirin_svg = z.read("ppt/media/image1_2.svg").decode("utf-8")
        assert "#F4A261" in aspirin_svg.upper()
        assert "#A8DADC" in aspirin_svg.upper()
        assert "<rect" not in aspirin_svg  # transparent=True

    preflight_report = inspect_deck(out)
    assert preflight_report["pages"][0]["issues"] == []
    assert not any(
        item["code"] == "alt_text" for item in preflight_report["pages"][0]["visual_review"]
    )

    hygiene_report = inspect_hygiene(out)
    assert hygiene_report["unreferenced_media"] == []

    rev_report = reverse(out, tmp_path / "reversed", renderer="none")
    assert rev_report["changed_parts"] == []


@requires_rdkit
def test_rdkit_invalid_chemistry_raises_value_error():
    with pytest.raises(ValueError, match="SMILES"):
        render_molecule({"smiles": "not_a_valid_smiles!!!"}, 100, 70)
    with pytest.raises(ValueError, match="SMARTS"):
        render_molecule({"smiles": "CCO", "highlight_smarts": "[invalid"}, 100, 70)
    with pytest.raises(ValueError, match="反応式"):
        render_molecule({"reaction": "not_a_reaction"}, 140, 60)
    with pytest.raises(ValueError, match="原子番号"):
        render_molecule({"smiles": "CCO", "highlight_atoms": [99]}, 100, 70)


@requires_rdkit
def test_rdkit_render_mol_cli_and_no_overwrite(tmp_path, monkeypatch, capsys):
    svg_out = tmp_path / "aspirin.svg"
    png_out = tmp_path / "aspirin.png"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "render-mol",
            "--smiles",
            "CC(=O)Oc1ccccc1C(=O)O",
            "-o",
            str(svg_out),
            "--png",
            str(png_out),
            "--width-mm",
            "110",
            "--height-mm",
            "75",
            "--style",
            "acs1996",
            "--highlight-smarts",
            "C(=O)O",
            "--legend",
            "Aspirin",
            "--transparent",
            "--dpi",
            "200",
        ],
    )
    assert cli_main() == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["svg"] == str(svg_out)
    assert payload["png"] == str(png_out)
    assert "<svg" in svg_out.read_text(encoding="utf-8")
    assert png_out.read_bytes().startswith(b"\x89PNG\r\n\x1a\n")

    # Overwrite must be rejected
    with pytest.raises(ValueError, match="既に存在"):
        render_mol_files({"smiles": "CCO"}, svg_out)

    # Reaction CLI
    rxn_svg = tmp_path / "rxn.svg"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "render-mol",
            "--reaction",
            "CC(=O)O.CCO>>CC(=O)OCC.O",
            "-o",
            str(rxn_svg),
        ],
    )
    assert cli_main() == 0
    assert "<svg" in rxn_svg.read_text(encoding="utf-8")


@requires_rdkit
@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice not available")
def test_rdkit_libreoffice_pdf_smoke(tmp_path):
    spec = _deck(
        [
            {
                "id": "aspirin",
                "name": "Aspirin",
                "type": "molecule",
                "box": [25, 30, 120, 80],
                "smiles": "CC(=O)Oc1ccccc1C(=O)O",
                "legend": "Aspirin",
            },
            {
                "id": "rxn",
                "name": "Esterification",
                "type": "molecule",
                "box": [160, 30, 155, 80],
                "reaction": "CC(=O)O.CCO>>CC(=O)OCC.O",
            },
        ]
    )
    pptx_path = build(spec, tmp_path / "lo_chem.pptx")
    subprocess.run(
        [
            "soffice",
            "-env:UserInstallation=" + (tmp_path / "lo_profile").as_uri(),
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_path),
            str(pptx_path),
        ],
        check=True,
        timeout=60,
    )
    pdf_path = pptx_path.with_suffix(".pdf")
    assert pdf_path.is_file() and pdf_path.stat().st_size > 1000


def _svg_metrics(svg_bytes: bytes, width_px: int, height_px: int) -> tuple[float, float, float]:
    text = svg_bytes.decode("utf-8")
    pts = re.findall(r"M\s+([0-9.]+),([0-9.]+)", text)
    assert pts, "SVGに描画パスが見つかりません"
    xs = [float(x) for x, _ in pts]
    ys = [float(y) for _, y in pts]
    x_fill = (max(xs) - min(xs)) / width_px
    y_fill = (max(ys) - min(ys)) / height_px
    stroke_widths = [float(v) for v in re.findall(r"stroke-width:([0-9.]+)px", text)]
    return x_fill, y_fill, max(stroke_widths, default=0.0)


@requires_rdkit
def test_rdkit_acs1996_and_reaction_fill_canvas_at_300_dpi():
    aspirin_300, _ = render_molecule(
        {
            "smiles": "CC(=O)Oc1ccccc1C(=O)O",
            "style": "acs1996",
            "highlight_smarts": "C(=O)O",
            "legend": "Aspirin",
            "dpi": 300,
        },
        130.0,
        90.0,
    )
    w300, h300 = _pixel_dimensions(130.0, 90.0, 300.0)
    x300, y300, sw300 = _svg_metrics(aspirin_300, w300, h300)
    assert x300 >= 0.40
    assert y300 >= 0.40
    assert sw300 >= 4.0

    aspirin_72, _ = render_molecule(
        {
            "smiles": "CC(=O)Oc1ccccc1C(=O)O",
            "style": "acs1996",
            "highlight_smarts": "C(=O)O",
            "legend": "Aspirin",
            "dpi": 72,
        },
        130.0,
        90.0,
    )
    w72, h72 = _pixel_dimensions(130.0, 90.0, 72.0)
    x72, y72, _ = _svg_metrics(aspirin_72, w72, h72)
    assert abs(x300 - x72) <= 0.10
    assert abs(y300 - y72) <= 0.10

    rxn_300, _ = render_molecule(
        {
            "reaction": "CC(=O)O.CCO>>CC(=O)OCC.O",
            "style": "acs1996",
            "dpi": 300,
        },
        155.0,
        70.0,
    )
    rw300, rh300 = _pixel_dimensions(155.0, 70.0, 300.0)
    rx_fill, _, rsw300 = _svg_metrics(rxn_300, rw300, rh300)
    assert rx_fill >= 0.50
    assert rsw300 >= 4.0
