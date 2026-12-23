import base64
import json
import shutil
import sys
from pathlib import Path
from zipfile import ZipFile

import pytest
import windows_check

from pptx_forge import build, office
from pptx_forge.cli import main, review

FLOW = Path(__file__).resolve().parents[1] / "examples/flow.json"


@pytest.fixture
def deck(tmp_path):
    return build(
        json.loads(FLOW.read_text(encoding="utf-8")), tmp_path / "試験 資料.pptx"
    )


def test_copy_command_removed(monkeypatch, deck):
    monkeypatch.setattr(sys, "argv", ["pptx-forge", "copy", str(deck), "--id", "flow"])
    with pytest.raises(SystemExit) as exc:
        main()
    assert exc.value.code == 2


def test_windows_copy_option_removed(monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", ["windows_check.py", "--copy"])
    with pytest.raises(SystemExit) as exc:
        windows_check.main()
    assert exc.value.code == 2
    assert "--copy" in capsys.readouterr().err


def test_presentation_order(tmp_path):
    item = {"type": "rect", "id": "first", "box": [1, 1, 2, 2]}
    second = {**item, "id": "second"}
    data = {"version": 1, "slides": [{"objects": [item]}, {"objects": [item, second]}]}
    path = build(data, tmp_path / "test.pptx")
    reordered = tmp_path / "reordered.pptx"
    with ZipFile(path) as z, ZipFile(reordered, "w") as out:
        for name in z.namelist():
            raw = z.read(name)
            if name == "ppt/_rels/presentation.xml.rels":
                raw = (
                    raw.replace(b"slide1.xml", b"swap")
                    .replace(b"slide2.xml", b"slide1.xml")
                    .replace(b"swap", b"slide2.xml")
                )
            out.writestr(name, raw)
    first_slide, second_slide = office.slide_parts(reordered)
    assert len(first_slide.findall(".//p:sp", office.NS)) == 2
    assert len(second_slide.findall(".//p:sp", office.NS)) == 1


def test_windows_command_arguments(monkeypatch, deck):
    monkeypatch.setattr(office, "sys", type("Platform", (), {"platform": "win32"}))
    cmd = []

    def record(args):
        cmd.extend(args)
        return "PowerPoint 16.0 preview OK"

    monkeypatch.setattr(office, "run_command", record)
    office.powerpoint("preview", deck, "-Destination", str(deck.parent))
    assert "-STA" in cmd and cmd[cmd.index("-Source") + 1] == str(deck)
    assert Path(cmd[cmd.index("-File") + 1]).is_file()
    assert cmd[-2:] == ["-Destination", str(deck.parent)]


def fail(*args):
    raise ValueError("offline")


PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
)


@pytest.mark.parametrize("raw", [PNG[:8], PNG[:-2], PNG.replace(b"IDAT", b"IDAX")])
def test_invalid_export(tmp_path, raw):
    image = tmp_path / "broken.png"
    image.write_bytes(raw)
    with pytest.raises(ValueError, match="PNG"):
        office.png_dimensions(image)


def test_auto_fallback_and_no_stale_output(tmp_path, deck, monkeypatch):
    monkeypatch.setattr(office, "powerpoint", fail)

    def render(source, folder):
        (folder / "slide_01.png").write_bytes(PNG)

    monkeypatch.setattr(office, "libreoffice", render)
    dest = tmp_path / "preview"
    with pytest.raises(ValueError, match="offline"):
        office.preview(deck, dest, "powerpoint")
    report = office.preview(deck, dest)
    assert report["renderer"] == "libreoffice" and report["warnings"]
    with pytest.raises(ValueError):
        office.preview(deck, dest)


def test_no_render_and_history(tmp_path, monkeypatch):
    monkeypatch.setattr(office, "powerpoint", fail)
    monkeypatch.setattr(office, "libreoffice", fail)
    monkeypatch.setattr(
        sys, "argv", ["pptx-forge", "review", str(FLOW), "-o", str(tmp_path)]
    )
    assert main() == 3
    first = tmp_path / "history/v001"
    assert (first / "output.pptx").exists()
    assert (first / "spec.json").read_bytes() == FLOW.read_bytes()
    assert not (first / "preview").exists()
    before = (first / "metadata.json").read_bytes()
    with pytest.raises(ValueError):
        review(FLOW, tmp_path, "powerpoint")
    assert (first / "metadata.json").read_bytes() == before
    assert "error" in json.loads((tmp_path / "history/v002/metadata.json").read_bytes())


@pytest.mark.skipif(
    not (shutil.which("soffice") and shutil.which("pdftoppm")), reason="No renderer"
)
def test_real_render(tmp_path, deck):
    output = tmp_path / "rendered"
    result = office.preview(deck, output, "libreoffice")
    assert result["pages"] == 1
    assert (output / "slide_01.png").stat().st_size > 1000


def test_preview_requires_ack(monkeypatch, deck):
    monkeypatch.setattr(office, "sys", type("Platform", (), {"platform": "win32"}))
    monkeypatch.setattr(office, "run_command", lambda args: "")
    with pytest.raises(ValueError, match="成功応答"):
        office.powerpoint("preview", deck, "-Destination", str(deck.parent))
