import json
import sys
from pathlib import Path

import pytest

from pptx_forge import build, validate
from pptx_forge.cli import main
from pptx_forge.office import slide_parts
from pptx_forge.package import NS
from pptx_forge.patch import patch
from pptx_forge.svg import convert_svg
from pptx_forge.sync import sync
from pptx_forge.template import Template

TOWER = Path(__file__).resolve().parents[1] / "examples/tower.svg"


def convert(tmp_path, body):
    path = tmp_path / "input.svg"
    path.write_text(f'<svg viewBox="10 10 100 100">{body}</svg>', encoding="utf8")
    spec = convert_svg(path, [0, 0, 100, 100])
    validate(spec)
    return spec["slides"][0]["objects"][0]["children"]


def test_tower_cli(tmp_path, monkeypatch):
    out = tmp_path / "tower.json"
    monkeypatch.setattr(
        sys, "argv", ["pptx-forge", "import-svg", str(TOWER), "-o", str(out)]
    )
    with pytest.warns(UserWarning):
        assert main() == 0
    spec = json.loads(out.read_text(encoding="utf8"))
    source = build(spec, tmp_path / "tower.pptx")
    xml = slide_parts(source)[0]
    assert len(xml.findall(".//a:cubicBezTo", NS)) == 2
    assert len(xml.findall(".//a:tailEnd[@type='triangle']", NS)) == 3
    assert len(xml.findall(".//a:noAutofit", NS)) >= 4
    assert len(xml.findall(".//p:grpSp", NS)) == 5
    assert not any(n.startswith("ppt/media") for n in Template(source).parts)
    live = tmp_path / "live.json"
    sync(source, live)
    edits = tmp_path / "changes.json"
    edits.write_text(
        '[{"slide":1,"id":"feed","points_mm":[[140,90],[80,90]]}]', encoding="utf8"
    )
    dest = tmp_path / "edited.pptx"
    report = patch(source, live, edits, dest)
    assert len(report["changes"]) == 1
    assert report["changes"][0]["changes"]["points_mm"][1] == [[140, 90], [80, 90]]
    assert len(slide_parts(dest)[0].findall(".//a:tailEnd[@type='triangle']", NS)) == 3


def test_path(tmp_path):
    obj = convert(tmp_path, '<path d="m10 10 5 5h20v10q5 5 10 10z m10 20 L90 90"/>')[0]
    assert obj["commands"] == [
        ["M", 0, 0],
        ["L", 5, 5],
        ["L", 25, 5],
        ["L", 25, 15],
        ["Q", 30, 20, 35, 25],
        ["Z"],
        ["M", 10, 20],
        ["L", 80, 80],
    ]


def test_nested(tmp_path):
    group = convert(
        tmp_path,
        '<g transform="translate(10 20) scale(2)" fill="#abc"><circle cx="10" cy="10" r="5"/><ellipse cx="6" cy="8" rx="3" ry="2" style="fill:red"/><polyline points="1 2 3 4" fill="none" stroke="blue"/></g>',
    )[0]
    a, b, c = group["children"]
    assert a["box"] == [10, 20, 20, 20]
    assert a["fill"] == "aabbcc"
    assert b["fill"] == "FF0000"
    assert c["commands"] == [["M", 2, 14], ["L", 6, 18]]


@pytest.mark.parametrize(
    "bad",
    [
        '<path d="M10 10 A1 2 3 4 5 6 7"/>',
        '<path d="M10 10 C10"/>',
        '<use href="#foo"/>',
        '<rect transform="rotate(90)"/>',
        "<text><tspan>abc</tspan></text>",
        '<rect fill="url(#grad)"/>',
        '<image href="abc"/>',
        '<line marker-end="url(#none)"/>',
        '<g opacity="0.3"/>',
        "<defs><filter/></defs>",
    ],
)
def test_unsupported(tmp_path, bad):
    with pytest.raises(ValueError):
        convert(tmp_path, bad)


def test_multiple_errors(tmp_path):
    with pytest.raises(ValueError, match="first.*second"):
        convert(tmp_path, '<use id="first"/><image id="second"/>')
