import json
from pathlib import Path
from zipfile import ZipFile

import pytest

from pptx_forge import build
from pptx_forge.package import A
from pptx_forge.patch import patch
from pptx_forge.sync import Slide, child, inventory, sync, transform
from pptx_forge.template import Template

EX = Path(__file__).resolve().parents[1] / "examples"


def sample(tmp_path, name="flow"):
    return build(
        json.loads((EX / (name + ".json")).read_text(encoding="utf8")),
        tmp_path / (name + ".pptx"),
        base_dir=EX,
    )


def modify(path, *edits):
    snapshot = path.with_suffix(".json")
    sync(path, snapshot)
    changes = path.with_suffix(".edits")
    changes.write_text(json.dumps([{"slide": 1, **e} for e in edits]), encoding="utf8")
    output = path.with_suffix(".out.pptx")
    patch(path, snapshot, changes, output)
    return output


def objects(path):
    return {
        o["id"]: o
        for o in inventory(Template(path))["slides"][0]["objects"]
        if not o["segment"]
    }


def test_partial(tmp_path):
    path = sample(tmp_path)
    raw = path.read_bytes()
    edited = modify(
        path, {"id": "title", "font_pt": 25}, {"id": "mix-info", "move_mm": [0.5, 0]}
    )
    live = tmp_path / "live.json"
    assert sync(edited, live, path)["changes"] == 2
    delta = json.loads(live.read_text(encoding="utf8"))["changes"]
    assert delta[0]["changes"]["font_pt"] == [[28], [25]]
    assert delta[1]["changes"]["box_mm"][1][0] == 25.5
    out = tmp_path / "after.pptx"
    report = patch(edited, live, EX / "changes.json", out)
    assert len(report["changes"]) == 5
    assert objects(out)["mix-info"] == objects(edited)["mix-info"]
    assert objects(out)["title"]["font_pt"] == [25]
    assert path.read_bytes() == raw
    with pytest.raises(ValueError, match="再同期"):
        patch(path, live, EX / "changes.json", out)
    with pytest.raises(FileExistsError):
        patch(edited, live, EX / "changes.json", edited)


def test_chart(tmp_path):
    path = sample(tmp_path, "research")
    out = modify(path, {"id": "plot", "box_mm": [14, 60, 175, 105]})
    assert objects(out)["plot"]["box_mm"] == [14, 60, 175, 105]
    a, b = Template(path), Template(out)
    assert any(n.endswith(".xlsx") for n in a.parts)
    assert [n for n in a.parts if a.parts[n] != b.parts[n]] == a.slide_paths


def rewrite(path, fn):
    deck = Template(path)
    name = deck.slide_paths[0]
    slide = Slide(deck.parts[name])
    nodes = {o["id"]: node for o, node, _ in slide.items if not o["segment"]}
    fn(nodes)
    deck.parts[name] = slide.doc.toxml(encoding="utf-8")
    out = path.with_suffix(".manual.pptx")
    with ZipFile(out, "w") as z:
        for n, b in deck.parts.items():
            z.writestr(n, b)
    return out


def test_nested_flip(tmp_path):
    def flip(nodes):
        xf = transform(nodes["mix"])
        assert xf is not None
        xf.setAttribute("flipH", "1")
        ext = child(xf, A, "ext")
        assert ext is not None
        ext.setAttribute("cx", str(144 * 36000))

    path = rewrite(sample(tmp_path), flip)
    out = modify(path, {"id": "mix-info", "move_mm": [0.5, 2]})
    assert objects(out)["mix-info"]["box_mm"] == [25.5, 94, 144, 16]


def test_duplicate(tmp_path):
    def duplicate(nodes):
        nodes["flow"].appendChild(nodes["title"].cloneNode(True))

    path = rewrite(sample(tmp_path), duplicate)
    assert objects(path)["title"]["conflict"]
    with pytest.raises(ValueError):
        modify(path, {"id": "title", "text": "x"})


def test_native_and_hierarchy(tmp_path):
    def regroup(nodes):
        nodes["flow"].appendChild(nodes["mix-info"])
        nodes["flow"].removeChild(nodes["note"])
        copy = nodes["title"].cloneNode(True)
        meta = copy.getElementsByTagNameNS("*", "cNvPr")[0]
        meta.setAttribute("id", "200")
        meta.removeChild(meta.firstChild)
        nodes["flow"].appendChild(copy)

    base = sample(tmp_path)
    path = rewrite(base, regroup)
    live = tmp_path / "live.json"
    assert sync(path, live, base)["warnings"]
    delta = json.loads(live.read_text(encoding="utf8"))["changes"]
    assert {"added", "removed", "changed"} <= {d["field"] for d in delta}
    assert any("parent" in d.get("changes", {}) for d in delta)
    out = modify(path, {"shape_id": 200, "expected_name": "タイトル", "text": "追加"})
    assert objects(out)[None]["text"] == "追加"


@pytest.mark.parametrize(
    "bad",
    [
        {"id": "flow", "move_mm": [1, 0]},
        {"id": "title", "text": "x\ny"},
        {"id": "missing", "name": "abc"},
        {"id": "note", "move_mm": [0, 999]},
        {"id": "mix-info", "font_pt": 0},
    ],
)
def test_batch_failure(tmp_path, bad):
    path = sample(tmp_path)
    with pytest.raises(ValueError):
        modify(path, {"id": "heat", "move_mm": [0, 1]}, bad)
    assert not path.with_suffix(".out.pptx").exists()
