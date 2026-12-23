import json
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest
from integration import CHART_KINDS, chart_example

from pptx_forge import (
    AmbiguousShapeError,
    Presentation,
    ShapeNotFoundError,
    SourceChangedError,
    build,
)
from pptx_forge.data import read_excel
from pptx_forge.package import CX, OPC, A, C, P, R, opc_xml
from pptx_forge.patch import patch
from pptx_forge.sync import (
    Slide,
    child,
    children,
    inventory,
    sync,
    text_content,
    transform,
)
from pptx_forge.template import P14, PRESENTATION, TYPES, Template, _relationships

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
    batch = [e if "slide_order" in e else {"slide": 1, **e} for e in edits]
    changes.write_text(json.dumps(batch), encoding="utf8")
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


def test_python_api_plan_and_save(tmp_path):
    path = sample(tmp_path, "research")
    raw = path.read_bytes()
    deck = Presentation(str(path))
    title = deck.find_shape(1, id="title")
    assert deck.find_shape(1, name=title["name"]) == title
    assert deck.find_shape(1, shape_id=int(title["shape_id"])) == title
    edit = {"slide": 1, "id": title["id"], "text": "測定結果"}
    plan = deck.plan([edit])
    edit["text"] = "別のタイトル"
    delta = plan.changes
    assert delta[0]["changes"]["text"] == [title["text"], "測定結果"]
    assert deck.find_shape(1, id="title") == title
    deck.slides[0]["objects"].clear()
    plan.changes.clear()
    output = tmp_path / "api.pptx"
    assert not output.exists()
    assert plan.save_as(output)["changes"] == delta
    assert Presentation(output).find_shape(1, id="title")["text"] == "測定結果"
    before, after = Template(path), Template(output)
    assert [name for name in before.parts if before.parts[name] != after.parts[name]] == [
        before.slide_paths[0]
    ]
    with pytest.raises(FileExistsError):
        plan.save_as(output)
    with pytest.raises(FileExistsError):
        plan.save_as(path)
    assert path.read_bytes() == raw


@pytest.fixture
def mixed_text(tmp_path):
    def style(nodes):
        title = nodes["title"]
        paragraph = title.getElementsByTagNameNS(A, "p")[0]
        original = children(paragraph, A, "r")[0]
        for value, bold, color in [
            ("前", "0", "000000"),
            ("太字10", "1", "000000"),
            ("", "0", "000000"),
            ("0", "0", "0000FF"),
            ("秒後", "0", "FF0000"),
        ]:
            run = paragraph.appendChild(original.cloneNode(True))
            run.getElementsByTagNameNS(A, "rPr")[0].setAttribute("b", bold)
            run.getElementsByTagNameNS(A, "srgbClr")[0].setAttribute("val", color)
            text = run.getElementsByTagNameNS(A, "t")[0]
            text.replaceChild(title.ownerDocument.createTextNode(value), text.firstChild)
        paragraph.removeChild(original)
        other = title.getElementsByTagNameNS(A, "p")[1]
        text = other.getElementsByTagNameNS(A, "t")[0]
        text.replaceChild(title.ownerDocument.createTextNode("あああ秒"), text.firstChild)

    spec = json.loads((EX / "flow.json").read_text(encoding="utf8"))
    spec["slides"][0]["objects"][0]["children"][0]["text"] = "仮\n別段落"
    path = build(spec, tmp_path / "mixed.pptx", base_dir=EX)
    return rewrite(path, style)


@pytest.mark.parametrize(
    ("source", "target", "expected_runs"),
    [
        ("100秒", "2分30秒", ["前", "太字2分30秒", "", "", "後"]),
        ("太字", "", ["前", "10", "", "0", "秒後"]),
        ("100秒", "", ["前", "太字", "", "", "後"]),
        ("100秒", "100秒", ["前", "太字10", "", "0", "秒後"]),
    ],
)
def test_replace_text_preserves_mixed_format(mixed_text, source, target, expected_runs):
    before = Presentation(mixed_text)
    edit = {"id": "title", "replace_text": {"from": source, "to": target}}
    plan = before.plan([{"slide": 1, **edit}])
    api_out = mixed_text.with_suffix(".api.pptx")
    plan.save_as(api_out)
    patch_out = modify(mixed_text, edit)

    original = before.find_shape(1, id="title")
    revised = Presentation(api_out).find_shape(1, id="title")
    assert revised == {**original, "text": "".join(expected_runs) + "\nあああ秒"}
    if source != target:
        assert plan.changes[0]["changes"] == {"text": [original["text"], revised["text"]]}
    else:
        assert plan.changes == []

    output = Template(patch_out)
    assert output.parts == Template(api_out).parts
    slide = Slide(output.parts[output.slide_paths[0]])
    title = next(node for obj, node, _ in slide.items if obj["id"] == "title")
    paragraph = title.getElementsByTagNameNS(A, "p")[0]
    assert [text_content(t) for t in paragraph.getElementsByTagNameNS(A, "t")] == expected_runs


@pytest.mark.parametrize(
    ("operation", "message"),
    [
        ({"replace_text": {"from": "欠落", "to": "x"}}, "見つかりません"),
        ({"replace_text": {"from": "秒", "to": "x"}}, "複数"),
        ({"replace_text": {"from": "ああ", "to": "x"}}, "複数"),
        ({"replace_text": {"from": "", "to": "x"}}, "空"),
        ({"replace_text": {"from": "100秒", "to": "x\ny"}}, "改行"),
        ({"replace_text": {"from": "後\nあ", "to": "x"}}, "改行"),
        ({"replace_text": {"from": "100秒"}}, "文字列"),
        ({"replace_text": {"from": "100秒", "to": "x"}, "text": "y"}, "同時"),
    ],
)
def test_invalid_replace_text_creates_no_output(mixed_text, operation, message):
    with pytest.raises(ValueError, match=message):
        modify(mixed_text, {"id": "title", **operation})
    assert not mixed_text.with_suffix(".out.pptx").exists()


def test_python_api_missing_conflict_and_stale_source(tmp_path):
    path = sample(tmp_path)
    deck = Presentation(path)
    with pytest.raises(ShapeNotFoundError):
        deck.find_shape(1, name="存在しない図形")

    def duplicate(nodes):
        nodes["flow"].appendChild(nodes["title"].cloneNode(True))

    duplicate_path = rewrite(path, duplicate)
    with pytest.raises(AmbiguousShapeError):
        Presentation(duplicate_path).find_shape(1, id="title")
    with pytest.raises(AmbiguousShapeError):
        Presentation(duplicate_path).find_shape(1, name="タイトル")

    changes = [{"slide": 1, "id": "title", "text": "測定結果"}]
    plan = deck.plan(changes)
    duplicate_path.replace(path)
    output = tmp_path / "stale.pptx"
    with pytest.raises(SourceChangedError):
        deck.plan(changes)
    with pytest.raises(SourceChangedError):
        plan.save_as(output)
    assert not output.exists()


def embedded_rows(deck):
    book = next(raw for path, raw in deck.parts.items() if path.endswith(".xlsx"))
    with ZipFile(BytesIO(book)) as archive:
        return read_excel(archive, None)


def test_update_table_and_chart(tmp_path):
    source = sample(tmp_path, "research")
    original = source.read_bytes()
    deck = Presentation(source)
    assert deck.find_shape(1, id="results")["table_cells"]["B2"] == "32"
    assert deck.find_shape(1, id="plot")["chart_cells"]["B2"] == 32
    changes = {"B1": "条件 A & B", "A2": 45, "B2": 34.5}
    edits = [
        {"id": "results", "table_cells": changes},
        {"id": "plot", "chart_cells": changes},
    ]
    plan = deck.plan([{"slide": 1, **item} for item in edits])
    assert [list(d["changes"]) for d in plan.changes] == [
        ["chart_cells"],
        ["table_cells"],
    ]
    output = tmp_path / "api.pptx"
    plan.save_as(output)
    checked = Template(output)
    assert Template(modify(source, *edits)).parts == checked.parts
    assert source.read_bytes() == original
    assert embedded_rows(checked)[:2] == [
        ["温度 (℃)", "条件 A & B", "B (%)"],
        ["45", "34.5", "41.0"],
    ]
    for key, field in [("plot", "chart_cells"), ("results", "table_cells")]:
        before = deck.find_shape(1, id=key)
        expected = changes if key == "plot" else {k: str(v) for k, v in changes.items()}
        after = Presentation(output).find_shape(1, id=key)
        assert after == {**before, field: {**before[field], **expected}}


@pytest.mark.parametrize("kind", CHART_KINDS)
def test_edit_chart_family(tmp_path, kind):
    source = build(
        {"version": 1, "slides": [chart_example(kind)]}, tmp_path / "chart.pptx"
    )
    hierarchy = kind in ("treemap", "sunburst")
    series = "C" if hierarchy else "B"
    changes = {series + "1": "新系列", series + "2": 12}
    if hierarchy:
        changes.update(A2="地域A", B2="分類B")
    elif kind in ("bubble", "scatter"):
        changes.update(A2=1.5)
    elif kind != "histogram":
        changes.update(A2="新項目")
    out = modify(source, {"id": "plot", "chart_cells": changes})
    deck = Template(out)
    rows = embedded_rows(deck)
    revised = objects(out)["plot"]["chart_cells"]
    assert revised == {**objects(source)["plot"]["chart_cells"], **changes}
    for address, value in changes.items():
        assert rows[int(address[1]) - 1][ord(address[0]) - ord("A")] == str(value)
    before = Template(source)
    chart = next(n for n in deck.parts if n.startswith("ppt/charts/chart"))

    def without_values(raw):
        root = ET.fromstring(raw)
        for element in root.iter():
            if element.tag in (f"{{{C}}}v", f"{{{CX}}}v", f"{{{CX}}}pt"):
                element.text = None
        return ET.tostring(root)

    assert without_values(deck.parts[chart]) == without_values(before.parts[chart])


def test_shared_category_and_error_caches(tmp_path):
    source = sample(tmp_path, "combo")
    out = modify(source, {"id": "plot", "chart_cells": {"A2": "新版", "D3": 2.8}})
    deck = Template(out)
    chart = ET.fromstring(
        next(v for k, v in deck.parts.items() if k.startswith("ppt/charts/chart"))
    )
    values = [v.text for v in chart.iter(f"{{{C}}}v")]
    assert values.count("新版") == values.count("2.8") == 2
    assert embedded_rows(deck)[2][3] == "2.8"


@pytest.mark.parametrize(
    "bad",
    [
        {"id": "plot", "chart_cells": {"B2": True}},
        {"id": "plot", "chart_cells": {"B2": float("nan")}},
        {"id": "plot", "chart_cells": {"A2": "abc"}},
        {"id": "plot", "chart_cells": {"Z99": 1}},
        {"id": "plot", "chart_cells": {"B1": 123}},
        {"id": "plot", "table_cells": {"A2": "abc"}},
        {"id": "results", "table_cells": {"A9": "abc"}},
        {"id": "results", "table_cells": {"B3": None}},
        {"id": "results", "chart_cells": {"B2": 1}},
    ],
)
def test_invalid_data_edits_are_atomic(tmp_path, bad):
    source = sample(tmp_path, "research")
    with pytest.raises(ValueError):
        modify(source, {"id": "title", "text": "仮"}, bad)
    assert not source.with_suffix(".out.pptx").exists()


@pytest.mark.parametrize(
    ("kind", "changes"),
    [
        ("pie", {"B2": -1}),
        ("doughnut", {"B2": 0, "B3": 0, "B4": 0}),
        ("stock", {"D2": 25}),
        ("bubble", {"C2": 0}),
        ("treemap", {"C2": 0}),
    ],
)
def test_chart_value_constraints(tmp_path, kind, changes):
    path = build({"version": 1, "slides": [chart_example(kind)]}, tmp_path / "test.pptx")
    with pytest.raises(ValueError):
        modify(path, {"id": "plot", "chart_cells": changes})


def test_empty_and_mixed_table_cells(tmp_path):
    def prepare(nodes):
        cells = nodes["results"].getElementsByTagNameNS(A, "tc")
        paragraph = cells[3].getElementsByTagNameNS(A, "p")[0]
        paragraph.removeChild(children(paragraph, A, "r")[0])
        paragraph = cells[4].getElementsByTagNameNS(A, "p")[0]
        unit = paragraph.appendChild(children(paragraph, A, "r")[0].cloneNode(True))
        unit.getElementsByTagNameNS(A, "rPr")[0].setAttribute("b", "1")
        unit.getElementsByTagNameNS(A, "t")[0].firstChild.data = "%"

    source = rewrite(sample(tmp_path, "research"), prepare)
    changes = {"A2": 55, "B2": {"replace_text": {"from": "32", "to": "35"}}}
    out = modify(source, {"id": "results", "table_cells": changes})
    cells = objects(out)["results"]["table_cells"]
    assert (cells["A2"], cells["B2"]) == ("55", "35%")


def test_stale_workbook_rejected(tmp_path):
    deck = Template(sample(tmp_path, "research"))
    name = next(path for path in deck.parts if path.endswith(".xlsx"))
    buffer = BytesIO()
    with ZipFile(BytesIO(deck.parts[name])) as original, ZipFile(buffer, "w") as updated:
        for part in original.namelist():
            data = original.read(part)
            if part.endswith("sheet1.xml"):
                data = data.replace(b"<v>41.0</v>", b"<v>42.0</v>")
            updated.writestr(part, data)
    deck.parts[name] = buffer.getvalue()
    source = tmp_path / "stale.pptx"
    with ZipFile(source, "w") as output:
        for path, raw in deck.parts.items():
            output.writestr(path, raw)
    with pytest.raises(ValueError, match="C2"):
        modify(source, {"id": "plot", "chart_cells": {"B2": 99}})


@pytest.fixture
def two_pages(tmp_path):
    slides = [
        json.loads((EX / f"{name}.json").read_text(encoding="utf8"))["slides"][0]
        for name in ("flow", "research")
    ]
    return build({"version": 1, "slides": slides}, tmp_path / "two.pptx", base_dir=EX)


def test_reorder_preserves_slide_parts(two_pages):
    deck = Template(two_pages)
    out = Template(modify(two_pages, {"slide_order": [2, 1]}))
    assert out.ids == deck.ids[::-1]
    assert out.slide_paths == deck.slide_paths[::-1]
    assert [key for key, raw in deck.parts.items() if raw != out.parts[key]] == [
        PRESENTATION
    ]


def test_duplicate_edit_and_repeat(two_pages, tmp_path):
    original = two_pages.read_bytes()
    deck = Presentation(two_pages)
    edits = [
        {"slide_order": [2, 1, 2, 2]},
        {"slide": 3, "id": "plot", "chart_cells": {"B2": 99}},
        {"slide": 1, "id": "title", "text": "元ページだけ変更"},
    ]
    plan = deck.plan(edits)
    assert [d["field"] for d in plan.changes].count("slide_copy") == 2
    assert any("chart_cells" in d.get("changes", {}) for d in plan.changes)
    api = tmp_path / "api.pptx"
    plan.save_as(api)
    output = modify(two_pages, *edits)
    assert two_pages.read_bytes() == original
    checked = Template(output)
    assert checked.parts == Template(api).parts
    assert len(set(checked.ids)) == len(set(checked.slide_paths)) == 4
    assert checked.ids[:2] == Template(two_pages).ids[::-1]
    copy = Presentation(output)
    assert copy.find_shape(1, id="title")["text"] == "元ページだけ変更"
    assert copy.find_shape(3, id="title") == deck.find_shape(2, id="title")
    assert copy.slides[3]["objects"] == deck.slides[1]["objects"]
    assert [copy.find_shape(i, id="plot")["chart_cells"]["B2"] for i in (1, 3, 4)] == [
        32,
        99,
        32,
    ]
    assert len([name for name in checked.parts if name.endswith(".xlsx")]) == 3
    layouts = [
        [
            path
            for kind, path in _relationships(checked.parts, slide).values()
            if kind == R + "/slideLayout"
        ]
        for slide in checked.slide_paths
    ]
    assert layouts[0] == layouts[2] == layouts[3] and len(layouts[0]) == 1
    repeated = modify(output, {"slide_order": [3, 3, 4, 1, 2]})
    assert Presentation(repeated).find_shape(2, id="plot")["chart_cells"]["B2"] == 99


@pytest.mark.parametrize(
    "edits",
    [
        [{"slide_order": []}],
        [{"slide_order": [1]}],
        [{"slide_order": [1, 2, 3]}],
        [{"slide_order": [True, 2]}],
        [{"slide_order": [1, 2], "slide": 1}],
        [{"slide_order": [1, 2]}, {"slide_order": [2, 1]}],
        [{"slide_order": [2, 1, 2]}, {"slide": 3, "id": "missing", "name": "X"}],
    ],
)
def test_invalid_order_is_atomic(two_pages, edits):
    with pytest.raises(ValueError):
        modify(two_pages, *edits)
    assert not two_pages.with_suffix(".out.pptx").exists()


def test_duplicate_notes_and_sections(two_pages, tmp_path):
    deck = Template(two_pages)
    parts = deck.parts
    presentation = ET.fromstring(parts[PRESENTATION])
    ext = ET.SubElement(
        ET.SubElement(presentation, f"{{{P}}}extLst"), f"{{{P}}}ext", uri="sections"
    )
    sections = ET.SubElement(ext, f"{{{P14}}}sectionLst")
    for sid in deck.ids:
        group = ET.SubElement(sections, f"{{{P14}}}section", name=str(sid))
        ET.SubElement(
            ET.SubElement(group, f"{{{P14}}}sldIdLst"), f"{{{P14}}}sldId", id=str(sid)
        )
    parts[PRESENTATION] = ET.tostring(presentation)
    page = ET.fromstring(parts[deck.slide_paths[0]])
    extension = ET.SubElement(
        ET.SubElement(page, f"{{{P}}}extLst"), f"{{{P}}}ext", uri="creation"
    )
    ET.SubElement(extension, f"{{{P14}}}creationId", val="258")
    parts[deck.slide_paths[0]] = ET.tostring(page)
    rel_path = "ppt/slides/_rels/slide1.xml.rels"
    rels = ET.fromstring(parts[rel_path])
    link = f"{{{OPC}relationships}}Relationship"
    ET.SubElement(
        rels,
        link,
        Id="rId8",
        Type=R + "/notesSlide",
        Target="../notesSlides/notesSlide1.xml",
    )
    ET.SubElement(rels, link, Id="rId9", Type=R + "/slide", Target="slide2.xml")
    ET.SubElement(
        rels,
        link,
        Id="rId10",
        Type=R + "/hyperlink",
        Target="https://example.org/",
        TargetMode="External",
    )
    parts[rel_path] = opc_xml(rels)
    note = "ppt/notesSlides/notesSlide1.xml"
    parts[note] = ET.tostring(ET.Element(f"{{{P}}}notes"))
    types = ET.fromstring(parts[TYPES])
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/" + note,
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
    )
    parts[TYPES] = opc_xml(types)
    back = ET.Element(f"{{{OPC}relationships}}Relationships")
    ET.SubElement(
        back, link, Id="rId1", Type=R + "/slide", Target="../slides/slide1.xml"
    )
    parts["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = opc_xml(back)
    source = tmp_path / "notes.pptx"
    with ZipFile(source, "w") as z:
        for path, data in parts.items():
            z.writestr(path, data)
    result = Template(modify(source, {"slide_order": [2, 1, 1]}))
    duplicate = result.slide_paths[2]
    creation = next(ET.fromstring(result.parts[duplicate]).iter(f"{{{P14}}}creationId"))
    assert creation.attrib["val"] != "258"
    refs = _relationships(result.parts, duplicate)
    copied_note = refs["rId8"][1]
    assert copied_note != note and result.parts[copied_note] == parts[note]
    assert _relationships(result.parts, copied_note)["rId1"][1] == duplicate
    assert refs["rId9"][1] == result.slide_paths[0]
    assert b"https://example.org/" in result.parts["ppt/slides/_rels/slide3.xml.rels"]
    assert ("/" + copied_note).encode() in result.parts[TYPES]
    root = ET.fromstring(result.parts[PRESENTATION])
    assert [int(n.attrib["id"]) for n in root.iter(f"{{{P14}}}sldId")] == result.ids
