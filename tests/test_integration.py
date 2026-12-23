import json
import shutil
import warnings
from pathlib import Path

import integration as diagnostics
import pytest

from pptx_forge import office


@pytest.mark.parametrize("name", diagnostics.CASES)
def test_sample_contract(name, tmp_path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        deck = diagnostics.generate(name, tmp_path)
    state = diagnostics.inspect_deck(deck)
    diagnostics.check_case(name, state)
    assert any(page["ids"] for page in state["slides"])


def test_suite_isolates_errors(tmp_path, monkeypatch):
    def simulate(name, folder, engine, row):
        if name == "flow":
            row["stage"] = "save-reopen"
            raise ValueError("<not-saved>")

    monkeypatch.setattr(diagnostics, "run_case", simulate)
    assert diagnostics.suite("libreoffice", tmp_path) == 1
    folder = next(tmp_path.iterdir())
    report = json.loads((folder / "report.json").read_text(encoding="utf8"))
    assert report["summary"] == {
        "FAIL": 1,
        "PASS": len(diagnostics.CASES) - 1,
        "SKIP": 1,
    }
    assert report["results"][0]["stage"] == "save-reopen"
    assert "&lt;not-saved&gt;" in (folder / "report.html").read_text(encoding="utf8")


def test_roundtrip_simulated(tmp_path, monkeypatch):
    def save(action, source, flag, path):
        assert action == "roundtrip" and flag == "-Destination"
        shutil.copyfile(source, path)
        return "PowerPoint mock roundtrip OK"

    def render(source, output, engine):
        assert source.name == "saved.pptx"
        assert engine == "powerpoint"
        return {"pages": 1, "renderer": engine}

    monkeypatch.setattr(office, "powerpoint", save)
    monkeypatch.setattr(office, "preview", render)
    monkeypatch.setattr(office, "png_dimensions", lambda _: (1600, 900))
    row = {}
    diagnostics.run_case("flow", tmp_path / "flow", "powerpoint", row)
    assert (tmp_path / "flow/changes.json").exists()
    row["after"]["slides"][0]["ids"].pop()
    with pytest.raises(ValueError, match="Tracking"):
        diagnostics.compare(row["before"], row["after"])


def test_connector_missing_ack(tmp_path, monkeypatch):
    def unconfirmed(args):
        assert "-OutputRoot" in args and Path(args[-1]) == tmp_path
        return ""

    monkeypatch.setattr(office, "run_command", unconfirmed)
    with pytest.raises(ValueError, match="Missing"):
        diagnostics.check_movement(tmp_path)
