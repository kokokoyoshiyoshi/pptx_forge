import json
import sys
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import build, validate
from pptx_forge import preferences as prefs
from pptx_forge.cli import main, review
from pptx_forge.learning import infer
from pptx_forge.office import slide_parts
from pptx_forge.package import NS

EXAMPLE = Path(__file__).resolve().parents[1] / "examples/audience.json"


def approve(profile, **changes):
    for candidate in prefs.propose(profile, changes, "test"):
        prefs.decide(profile, candidate["id"], True)


def diagram():
    return json.loads(EXAMPLE.read_text(encoding="utf-8"))


def test_approval_and_inheritance():
    assert prefs.read_profile() == {} and not prefs.location().exists()
    approve("default", **{"heading.font_pt": 19, "guidance": ["影を控える"]})
    candidate = prefs.propose("役員", {"heading.font_pt": 21}, "見出しを大きく")[0]
    assert candidate["before"] == 19
    assert prefs.read_profile("役員") == prefs.read_profile()
    with pytest.raises(ValueError):
        prefs.decide("default", candidate["id"], True)
    prefs.decide("役員", candidate["id"], True)
    assert prefs.read_profile("役員") == {
        "heading.font_pt": 21,
        "guidance": ["影を控える"],
    }
    assert prefs.read_profile()["heading.font_pt"] == 19
    approve("役員", **{"heading.font_pt": None})
    assert prefs.read_profile("役員") == prefs.read_profile()


def test_reject_and_stale():
    first, second = prefs.propose(
        "研究", {"heading.fill": "112233", "aspect": "4:3"}, "A"
    )
    prefs.decide("研究", first["id"], False)
    with pytest.raises(ValueError):
        prefs.decide("研究", first["id"], True)
    approve("default", aspect="16:9")
    with pytest.raises(ValueError, match="再確認"):
        prefs.decide("研究", second["id"], True)
    assert prefs.read_profile("研究") == {"aspect": "16:9"}
    assert prefs.decisions("研究", True)[0]["status"] == "rejected"


@pytest.mark.parametrize(
    "field,value",
    [
        ("body.foo", 1),
        ("body.font_pt", 0),
        ("chart.colors", ["xyz"]),
        ("route.end", "star"),
        ("guidance", "単一文字列"),
        ("aspect", "5:4"),
        ("title.font", ""),
    ],
)
def test_rollback(field, value):
    with pytest.raises(ValueError):
        prefs.propose("test", {"body.bold": True, field: value}, "test")
    assert prefs.decisions("test") == []


def test_explicit_wins_and_source_untouched():
    data = diagram()
    resolved = prefs.apply_settings(
        data, {"heading.fill": "ffffff", "heading.bold": False, "aspect": "4:3"}
    )
    item = resolved["slides"][0]["objects"][0]["children"][2]
    assert item["fill"] == "ffffff" and item["bold"] is True
    assert data == diagram()
    with pytest.raises(ValueError, match="領域外"):
        validate(resolved)


def test_inference_is_opt_in_and_idempotent(tmp_path):
    data = diagram()
    a = build(data, tmp_path / "original.pptx")
    edited = prefs.apply_settings(data, {"heading.font_pt": 21})
    edited["slides"][0]["objects"][0]["children"][2]["text"] = "内容変更"
    b = build(edited, tmp_path / "edited.pptx")
    for _ in range(2):
        report = infer("公開", a, b)
        assert report["unmatched_or_changed"] == 1
        assert len(report["candidates"]) == 1
        assert report["candidates"][0]["observations"] == 2
        assert "内容変更" not in json.dumps(report, ensure_ascii=False)
    assert prefs.read_profile("公開") == {}
    entry = prefs.decisions("公開")[0]
    assert entry["key"] == "heading.font_pt"
    prefs.decide("公開", entry["id"], True)
    assert prefs.read_profile("公開") == {"heading.font_pt": 21}


def test_untracked(tmp_path):
    path = build(diagram(), tmp_path / "before.pptx")
    after = tmp_path / "after.pptx"
    with ZipFile(path) as src, ZipFile(after, "w") as dest:
        for name in src.namelist():
            dest.writestr(
                name,
                src.read(name).replace(b"urn:pptx-forge:identity:v1", b"urn:removed"),
            )
    report = infer("外部", path, after)
    assert report["untracked_after"] > 0 and not report["candidates"]


def test_cli_and_review(tmp_path, monkeypatch):
    approve("default", **{"heading.font_pt": 19})
    approve("役員", **{"heading.font_pt": 21})
    for i, (args, expected) in enumerate(
        [([], 1900), (["--profile", "役員"], 2100), (["--no-profile"], 1800)]
    ):
        out = tmp_path / f"{i}.pptx"
        monkeypatch.setattr(
            sys, "argv", ["pptx-forge", "build", str(EXAMPLE), "-o", str(out), *args]
        )
        assert main() == 0
        slide = slide_parts(out)[0]
        assert len(slide.findall(f".//a:rPr[@sz='{expected}']", NS)) == 3
    monkeypatch.setattr("pptx_forge.cli.preview", lambda *a: {"renderer": "none"})
    result = review(EXAMPLE, tmp_path, "auto", "役員")
    assert result["settings"] == {"heading.font_pt": 21}
    assert result["profile"] == "役員"
    assert "役員" not in Path(result["deck"]).with_name("spec.json").read_text(
        encoding="utf-8"
    )
