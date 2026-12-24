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
from pptx_forge.office import slide_parts
from pptx_forge.package import CX, NS, OPC, A, C, P, R, opc_xml
from pptx_forge.patch import patch
from pptx_forge.sync import (
    Slide,
    child,
    children,
    diff,
    inventory,
    sync,
    text_content,
    transform,
)
from pptx_forge.template import (
    P14,
    PRESENTATION,
    RELATIONS,
    TYPES,
    Template,
    _relationships,
)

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


def test_add_object_shapes_sticky_and_validation(tmp_path):
    source = sample(tmp_path)
    original = source.read_bytes()
    edits = [
        {
            "slide": 1,
            "add_object": {
                "id": "added-rect",
                "type": "rect",
                "name": "追加ボックス",
                "box_mm": [20, 140, 70, 25],
                "text": "追加テキスト",
                "fill": "theme:accent2",
                "stroke": "15599C",
                "line_pt": 1.25,
                "font_pt": 14,
            },
        },
        {
            "slide": 1,
            "add_object": {
                "id": "added-text",
                "type": "textbox",
                "box_mm": [100, 140, 80, 20],
                "text": "補足ラベル",
                "align": "left",
                "valign": "top",
            },
        },
        {
            "slide": 1,
            "add_object": {
                "id": "added-sticky",
                "type": "sticky",
                "name": "会議付箋",
                "box_mm": [190, 130, 80, 35],
                "text": "仮説Bを次週検証",
                "fill": "green",
            },
        },
    ]
    deck = Presentation(source)
    plan = deck.plan(edits)
    added_changes = [c for c in plan.changes if c["field"] == "added"]
    assert len(added_changes) == 3
    sticky_diff = next(c for c in added_changes if c.get("id") == "added-sticky")
    assert sticky_diff["text"] == "仮説Bを次週検証"
    assert sticky_diff["box_mm"] == [190.0, 130.0, 80.0, 35.0]

    out = tmp_path / "added.pptx"
    plan.save_as(out)
    assert source.read_bytes() == original
    revised = Presentation(out)
    assert revised.find_shape(1, id="added-rect")["text"] == "追加テキスト"
    assert revised.find_shape(1, id="added-text")["box_mm"] == [100.0, 140.0, 80.0, 20.0]
    sticky = revised.find_shape(1, id="added-sticky")
    assert sticky["name"] == "会議付箋"
    assert sticky["text"] == "仮説Bを次週検証"

    # Unique numeric cNvPr/@id and a:noAutofit preserved on all added shapes.
    slide_root = slide_parts(out)[0]
    cnv_ids = [el.attrib["id"] for el in slide_root.findall(".//p:cNvPr", NS)]
    assert len(cnv_ids) == len(set(cnv_ids))
    added_sp = [
        sp
        for sp in slide_root.findall("p:cSld/p:spTree/p:sp", NS)
        if sp.find(".//p:cNvPr", NS) is not None
        and sp.find(".//p:cNvPr", NS).attrib["name"] in ("追加ボックス", "added-text", "会議付箋")  # type: ignore[union-attr]
    ]
    assert len(added_sp) == 3
    for sp in added_sp:
        assert sp.find(".//a:bodyPr/a:noAutofit", NS) is not None
    sticky_sp = next(
        sp
        for sp in added_sp
        if sp.find(".//p:cNvPr", NS).attrib["name"] == "会議付箋"  # type: ignore[union-attr]
    )
    assert sticky_sp.find(".//a:prstGeom[@prst='roundRect']", NS) is not None
    assert sticky_sp.find(".//p:spPr/a:solidFill/a:srgbClr[@val='DCFCE7']", NS) is not None

    # Invalid add_object cases fail atomically.
    for bad in (
        {"id": "title", "type": "rect", "box_mm": [10, 10, 20, 20]},  # duplicate id
        {"id": "oob", "type": "rect", "box_mm": [300, 10, 80, 20]},  # out of slide
        {"id": "zero", "type": "rect", "box_mm": [10, 10, 0, 20]},  # zero width
        {"id": "unknown", "type": "cloud", "box_mm": [10, 10, 20, 20]},
        {"id": "both", "type": "rect", "box": [10, 10, 20, 20], "box_mm": [10, 10, 20, 20]},
        {
            "id": "with-link",
            "type": "textbox",
            "box_mm": [10, 10, 50, 20],
            "paragraphs": [{"runs": [{"text": "link", "link": "https://example.org"}]}],
        },
    ):
        with pytest.raises(ValueError):
            deck.plan([{"slide": 1, "add_object": bad}])


def test_remove_shape_and_connector_guard(tmp_path):
    # Unattached shape removal by tracking id.
    flow = sample(tmp_path)
    out = modify(flow, {"id": "note", "remove": True})
    assert "note" not in objects(out)
    assert "title" in objects(out)

    # Attached connector guard on connectors.json.
    conn = sample(tmp_path, "connectors")
    with pytest.raises(ValueError, match="接着"):
        modify(conn, {"id": "prep", "remove": True})
    assert not conn.with_suffix(".out.pptx").exists()

    # Explicit simultaneous removal (both orders) succeeds safely.
    both_a = Presentation(conn).plan(
        [
            {"slide": 1, "id": "prep", "remove": True},
            {"slide": 1, "id": "to-test", "remove": True},
        ]
    )
    out_a = tmp_path / "both-a.pptx"
    both_a.save_as(out_a)
    assert "prep" not in objects(out_a) and "to-test" not in objects(out_a)

    both_b = Presentation(conn).plan(
        [
            {"slide": 1, "id": "to-test", "remove": True},
            {"slide": 1, "id": "prep", "remove": True},
        ]
    )
    out_b = tmp_path / "both-b.pptx"
    both_b.save_as(out_b)
    assert "prep" not in objects(out_b) and "to-test" not in objects(out_b)

    # Explicit remove_connections=True cascades attached connectors cleanly.
    cascaded = tmp_path / "cascade.pptx"
    Presentation(conn).plan(
        [{"slide": 1, "id": "prep", "remove": True, "remove_connections": True}]
    ).save_as(cascaded)
    objs = objects(cascaded)
    assert "prep" not in objs
    assert "to-test" not in objs
    assert "to-report" in objs and "test" in objs

    # Invalid remove combinations rejected.
    with pytest.raises(ValueError):
        Presentation(conn).plan(
            [
                {"slide": 1, "id": "prep", "remove": True, "remove_connections": True},
                {"slide": 1, "id": "to-test", "stroke": "FF0000"},
            ]
        )
    with pytest.raises(ValueError):
        Presentation(flow).plan([{"slide": 1, "id": "note", "remove": False}])
    with pytest.raises(ValueError):
        Presentation(flow).plan(
            [{"slide": 1, "id": "note", "remove": True, "text": "x"}]
        )


def test_style_edits_fill_stroke_line_pt(tmp_path):
    source = sample(tmp_path)
    before = Presentation(source)
    mix_before = before.find_shape(1, id="mix-body")
    heat_before = before.find_shape(1, id="heat-body")

    edits = [
        {
            "slide": 1,
            "id": "mix-body",
            "fill": "theme:accent2",
            "stroke": "#AA3300",
            "line_pt": 2.5,
        },
        {"slide": 1, "id": "heat-body", "fill": "none", "stroke": "none"},
        {
            "slide": 1,
            "id": "transfer",
            "segment": 1,
            "stroke": "theme:accent3",
            "line_pt": 3.0,
        },
    ]
    out = tmp_path / "styled.pptx"
    plan = before.plan(edits)
    assert len(plan.changes) == 3
    plan.save_as(out)

    after = Presentation(out)
    mix_after = after.find_shape(1, id="mix-body")
    heat_after = after.find_shape(1, id="heat-body")
    # Shape height/position and font size must never change automatically.
    assert mix_after["box_mm"] == mix_before["box_mm"]
    assert mix_after["font_pt"] == mix_before["font_pt"]
    assert heat_after["box_mm"] == heat_before["box_mm"]
    assert heat_after["font_pt"] == heat_before["font_pt"]

    slide = Slide(Template(out).parts[Template(out).slide_paths[0]])
    by_key = {(o["id"], o["segment"]): node for o, node, _ in slide.items}

    mix_sppr = child(by_key[("mix-body", None)], P, "spPr")
    assert mix_sppr is not None
    sppr_tags = [el.localName for el in mix_sppr.childNodes if el.nodeType == el.ELEMENT_NODE]
    assert sppr_tags.index("solidFill") < sppr_tags.index("ln")
    assert child(child(mix_sppr, A, "solidFill"), A, "schemeClr").getAttribute("val") == "accent2"  # type: ignore[union-attr]
    mix_ln = child(mix_sppr, A, "ln")
    assert mix_ln is not None and mix_ln.getAttribute("w") == str(round(2.5 * 12700))
    assert child(child(mix_ln, A, "solidFill"), A, "srgbClr").getAttribute("val") == "AA3300"  # type: ignore[union-attr]
    assert child(child(by_key[("mix-body", None)], P, "txBody"), A, "bodyPr").getElementsByTagNameNS(A, "noAutofit")  # type: ignore[union-attr]

    heat_sppr = child(by_key[("heat-body", None)], P, "spPr")
    assert child(heat_sppr, A, "noFill") is not None
    assert child(child(heat_sppr, A, "ln"), A, "noFill") is not None

    line_ln = child(child(by_key[("transfer", "1")], P, "spPr"), A, "ln")
    assert line_ln is not None and line_ln.getAttribute("w") == str(round(3.0 * 12700))
    ln_tags = [el.localName for el in line_ln.childNodes if el.nodeType == el.ELEMENT_NODE]
    assert ln_tags[0] == "solidFill"
    assert "headEnd" in ln_tags and "tailEnd" in ln_tags

    for bad in (
        {"id": "mix-body", "fill": "not-a-color"},
        {"id": "mix-body", "line_pt": -1},
        {"id": "transfer", "segment": 1, "fill": "FF0000"},
        {"id": "flow", "stroke": "FF0000"},
    ):
        with pytest.raises(ValueError):
            before.plan([{"slide": 1, **bad}])


def test_insert_slides_preserves_notes_charts_sections(two_pages, tmp_path):
    # Add a section list and a notesSlide to slide 1 of two_pages.
    deck = Template(two_pages)
    parts = dict(deck.parts)
    pres = ET.fromstring(parts[PRESENTATION])
    ext = ET.SubElement(
        ET.SubElement(pres, f"{{{P}}}extLst"), f"{{{P}}}ext", uri="sections"
    )
    sections = ET.SubElement(ext, f"{{{P14}}}sectionLst")
    for sid in deck.ids:
        sec = ET.SubElement(sections, f"{{{P14}}}section", name=f"sec-{sid}")
        ET.SubElement(
            ET.SubElement(sec, f"{{{P14}}}sldIdLst"), f"{{{P14}}}sldId", id=str(sid)
        )
    parts[PRESENTATION] = ET.tostring(pres)
    note_path = "ppt/notesSlides/notesSlide1.xml"
    parts[note_path] = ET.tostring(ET.Element(f"{{{P}}}notes"))
    s1_rels_path = "ppt/slides/_rels/slide1.xml.rels"
    s1_rels = ET.fromstring(parts[s1_rels_path])
    ET.SubElement(
        s1_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId9",
        Type=R + "/notesSlide",
        Target="../notesSlides/notesSlide1.xml",
    )
    parts[s1_rels_path] = opc_xml(s1_rels)
    note_rels = ET.Element(f"{{{OPC}relationships}}Relationships")
    ET.SubElement(
        note_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId1",
        Type=R + "/slide",
        Target="../slides/slide1.xml",
    )
    parts["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = opc_xml(note_rels)
    types = ET.fromstring(parts[TYPES])
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/" + note_path,
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
    )
    parts[TYPES] = opc_xml(types)
    source = tmp_path / "with-sections.pptx"
    with ZipFile(source, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)

    edits = [
        {"insert_slides": [{"position": 1}, {"position": 3}, {"position": 5}]},
        {
            "slide": 1,
            "add_object": {
                "id": "cover-title",
                "type": "textbox",
                "box_mm": [20, 40, 200, 25],
                "text": "先頭挿入ページ",
            },
        },
        {
            "slide": 3,
            "add_object": {
                "id": "mid-sticky",
                "type": "sticky",
                "box_mm": [30, 50, 90, 35],
                "text": "中間挿入メモ",
            },
        },
    ]
    plan = Presentation(source).plan(edits)
    assert [c["field"] for c in plan.changes].count("slide_insert") == 3
    assert any(c["field"] == "added" and c.get("id") == "cover-title" for c in plan.changes)

    out = tmp_path / "inserted.pptx"
    plan.save_as(out)
    result = Template(out)
    assert len(result.ids) == 5
    # Original slide 1 (flow) is now at index 1 (page 2), original slide 2 (research) at index 3 (page 4).
    assert result.ids[1] == deck.ids[0]
    assert result.ids[3] == deck.ids[1]
    # Notes and chart preserved on their original slides.
    assert _relationships(result.parts, result.slide_paths[1])["rId9"][1] == note_path
    assert Presentation(out).find_shape(4, id="plot")["chart_cells"]["B2"] == 32
    assert Presentation(out).find_shape(1, id="cover-title")["text"] == "先頭挿入ページ"
    assert Presentation(out).find_shape(3, id="mid-sticky")["text"] == "中間挿入メモ"
    # Section sldId order matches p:sldIdLst exactly.
    pres_root = ET.fromstring(result.parts[PRESENTATION])
    assert [int(n.attrib["id"]) for n in pres_root.iter(f"{{{P14}}}sldId")] == result.ids

    # Also test slide_order with {"new": True} inline insertion.
    out2 = tmp_path / "order-new.pptx"
    Presentation(source).plan(
        [
            {"slide_order": [1, {"new": True}, 2]},
            {
                "slide": 2,
                "add_object": {
                    "id": "inline-box",
                    "type": "rect",
                    "box_mm": [20, 20, 60, 30],
                    "text": "中間",
                },
            },
        ]
    ).save_as(out2)
    res2 = Template(out2)
    assert len(res2.ids) == 3
    assert Presentation(out2).find_shape(2, id="inline-box")["text"] == "中間"

    # Invalid insert_slides rejected atomically.
    for bad in (
        [{"insert_slides": []}],
        [{"insert_slides": [{"position": 0}]}],
        [{"insert_slides": [{"position": 4}]}],
        [{"insert_slides": [{"position": True}]}],
        [{"insert_slides": [{"position": 1, "layout": "missing"}]}],
        [{"slide": 1, "id": "title", "text": "x"}, {"insert_slides": [{"position": 1}]}],
    ):
        with pytest.raises(ValueError):
            Presentation(source).plan(bad)


def test_refresh_connections_bent_and_curved_rotated(tmp_path):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {"id": "a", "type": "rect", "box": [20, 20, 40, 20], "text": "A"},
                    {"id": "b", "type": "rect", "box": [140, 80, 40, 20], "text": "B"},
                    {"id": "c", "type": "rect", "box": [220, 120, 40, 20], "text": "C"},
                    {
                        "id": "bent-h",
                        "type": "route",
                        "connect": [
                            {"id": "a", "side": "right"},
                            {"id": "b", "side": "left"},
                        ],
                        "routing": "bent",
                        "end": "triangle",
                    },
                    {
                        "id": "bent-v",
                        "type": "route",
                        "connect": [
                            {"id": "a", "side": "bottom"},
                            {"id": "b", "side": "top"},
                        ],
                        "routing": "bent",
                        "end": "triangle",
                    },
                    {
                        "id": "curved-v",
                        "type": "route",
                        "connect": [
                            {"id": "b", "side": "bottom"},
                            {"id": "c", "side": "top"},
                        ],
                        "routing": "curved",
                        "end": "triangle",
                    },
                    {
                        "id": "straight-h",
                        "type": "route",
                        "connect": [
                            {"id": "b", "side": "right"},
                            {"id": "c", "side": "left"},
                        ],
                        "end": "triangle",
                    },
                ]
            }
        ],
    }
    source = build(spec, tmp_path / "routed.pptx")

    # Customize adj1 on bent-v to verify preservation on refresh.
    def set_adj(nodes):
        gd = nodes["bent-v"].getElementsByTagNameNS(A, "gd")[0]
        gd.setAttribute("fmla", "val 30000")

    source = rewrite(source, set_adj)
    # Move B to the left of A (flipping orientation!) and down, so all 4 connectors refresh.
    out = tmp_path / "routed-moved.pptx"
    plan = Presentation(source).plan([{"slide": 1, "id": "b", "box_mm": [10, 110, 40, 20]}])
    assert len(plan.changes) == 5
    plan.save_as(out)

    moved = objects(out)
    # a: [20, 20, 40, 20] -> right=(60, 30), bottom=(40, 40)
    # b: [10, 110, 40, 20] -> left=(10, 120), top=(30, 110), bottom=(30, 130), right=(50, 120)
    # c: [220, 120, 40, 20] -> top=(240, 120), left=(220, 130)
    assert moved["bent-h"]["points_mm"] == [[60.0, 30.0], [10.0, 120.0]]
    assert moved["bent-v"]["points_mm"] == [[40.0, 40.0], [30.0, 110.0]]
    assert moved["bent-v"]["orientation"][0] == "5400000"
    assert moved["curved-v"]["points_mm"] == [[30.0, 130.0], [240.0, 120.0]]
    assert moved["curved-v"]["orientation"][0] == "5400000"
    assert moved["straight-h"]["points_mm"] == [[50.0, 120.0], [220.0, 130.0]]

    slide = Slide(Template(out).parts[Template(out).slide_paths[0]])
    by_id = {o["id"]: node for o, node, _ in slide.items}
    gd = by_id["bent-v"].getElementsByTagNameNS(A, "gd")[0]
    assert gd.getAttribute("fmla") == "val 30000"


def _attach_comments(source: Path, dest: Path, comments_xml: bytes, *, threaded: bool = False):
    deck = Template(source)
    parts = dict(deck.parts)
    slide_rels_path = "ppt/slides/_rels/slide1.xml.rels"
    slide_rels = ET.fromstring(parts[slide_rels_path])
    pres_rels = ET.fromstring(parts[RELATIONS])
    types = ET.fromstring(parts[TYPES])
    link = f"{{{OPC}relationships}}Relationship"
    override = f"{{{OPC}content-types}}Override"

    if not threaded:
        parts["ppt/comments/comment1.xml"] = comments_xml
        parts["ppt/commentAuthors.xml"] = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cmAuthor id="0" name="山田太郎" initials="TY" lastIdx="2" clrIdx="0"/>'
            '<p:cmAuthor id="1" name="佐藤花子" initials="HS" lastIdx="1" clrIdx="1"/>'
            "</p:cmAuthorLst>"
        ).encode()
        ET.SubElement(
            slide_rels,
            link,
            Id="rId80",
            Type=R + "/comments",
            Target="../comments/comment1.xml",
        )
        ET.SubElement(
            pres_rels,
            link,
            Id="rId80",
            Type=R + "/commentAuthors",
            Target="commentAuthors.xml",
        )
        ET.SubElement(
            types,
            override,
            PartName="/ppt/comments/comment1.xml",
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
        )
        ET.SubElement(
            types,
            override,
            PartName="/ppt/commentAuthors.xml",
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
        )
    else:
        parts["ppt/threadedComments/threadedComment1.xml"] = comments_xml
        parts["ppt/authors.xml"] = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<p188:authorLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">'
            '<p188:author id="{A1}" name="鈴木一郎" initials="IS"/>'
            "</p188:authorLst>"
        ).encode()
        ET.SubElement(
            slide_rels,
            link,
            Id="rId81",
            Type="http://schemas.microsoft.com/office/2018/10/relationships/threadedComment",
            Target="../threadedComments/threadedComment1.xml",
        )
        ET.SubElement(
            pres_rels,
            link,
            Id="rId81",
            Type="http://schemas.microsoft.com/office/2018/10/relationships/authors",
            Target="authors.xml",
        )
    parts[slide_rels_path] = opc_xml(slide_rels)
    parts[RELATIONS] = opc_xml(pres_rels)
    parts[TYPES] = opc_xml(types)
    with ZipFile(dest, "w") as z:
        for name, raw in parts.items():
            z.writestr(name, raw)
    return dest


def test_post_meeting_comments_and_added_shapes_diff(tmp_path):
    base_spec = {
        "version": 1,
        "unit": "mm",
        "slides": [
            {
                "objects": [
                    {
                        "id": "board",
                        "type": "sticky_grid",
                        "box": [15, 25, 300, 140],
                        "items": ["既存論点"],
                        "blank_slots": 1,
                    }
                ]
            }
        ],
    }
    base = build(base_spec, tmp_path / "before-meeting.pptx")
    assert inventory(Template(base))["slides"][0]["comments"] == []

    # Simulate post-meeting edits: fill blank slot, add a new sticky shape, and insert a new slide with a sticky.
    edited = tmp_path / "post-shapes.pptx"
    Presentation(base).plan(
        [
            {"insert_slides": [{"position": 2}]},
            {"slide": 1, "id": "board.blank1", "text": "会議で埋めた仮説"},
            {
                "slide": 1,
                "add_object": {
                    "id": "post-sticky-1",
                    "type": "sticky",
                    "name": "追加付箋1",
                    "box_mm": [20, 145, 70, 30],
                    "text": "追加論点A",
                },
            },
            {
                "slide": 2,
                "add_object": {
                    "id": "slide2-sticky",
                    "type": "sticky",
                    "name": "次アクション",
                    "box_mm": [20, 30, 90, 35],
                    "text": "見積もり確認",
                },
            },
        ]
    ).save_as(edited)

    # Attach classic comments + threaded comment.
    classic_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cm authorId="0" dt="2026-12-24T10:00:00.000" idx="1">'
        '<p:pos x="1440" y="720"/>'
        "<p:text>ここの根拠データを追記</p:text>"
        "</p:cm>"
        '<p:cm authorId="1" dt="2026-12-24T10:15:00.000" idx="2">'
        '<p:pos x="2880" y="1440"/>'
        "<p:text>賛成です</p:text>"
        "</p:cm>"
        "</p:cmLst>"
    ).encode()
    with_classic = _attach_comments(edited, tmp_path / "with-classic.pptx", classic_xml)
    threaded_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<p188:cm id="{C1}" authorId="{A1}" created="2026-12-24T11:00:00.000">'
        '<p188:pos x="3600000" y="1800000"/>'
        "<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>スレッド返信</a:t></a:r></a:p></p188:txBody>"
        "</p188:cm>"
        "</p188:cmLst>"
    ).encode()
    after_meeting = _attach_comments(
        with_classic, tmp_path / "after-meeting.pptx", threaded_xml, threaded=True
    )

    live = tmp_path / "meeting-diff.json"
    summary = sync(after_meeting, live, previous=base)
    assert summary["comments"] == 3
    data = json.loads(live.read_text(encoding="utf-8"))

    comments = data["slides"][0]["comments"]
    assert len(comments) == 3
    assert comments[0] == {
        "author": "山田太郎",
        "author_id": "0",
        "date": "2026-12-24T10:00:00.000",
        "index": "1",
        "text": "ここの根拠データを追記",
        "pos": [1440, 720],
        "pos_mm": [63.5, 31.75],
    }
    assert comments[1]["author"] == "佐藤花子"
    assert comments[2]["author"] == "鈴木一郎"
    assert comments[2]["text"] == "スレッド返信"
    assert comments[2]["pos_mm"] == [100.0, 50.0]

    # Verify diff entries for added shapes, filled blank slot, and added comments.
    changes = data["changes"]
    assert sum(1 for c in changes if c["field"] == "comment_added") == 3
    added_entries = [c for c in changes if c["field"] == "added"]
    assert len(added_entries) == 1
    assert added_entries[0]["name"] == "追加付箋1"
    assert added_entries[0]["text"] == "追加論点A"
    assert added_entries[0]["box_mm"] == [20.0, 145.0, 70.0, 30.0]
    assert any(
        c["field"] == "changed" and c["changes"].get("text") == ["", "会議で埋めた仮説"]
        for c in changes
    )
    # added_objects captures new shapes on both slide 1 and newly inserted slide 2.
    assert [item["name"] for item in data["added_objects"]] == ["追加付箋1", "次アクション"]
    assert [item["slide"] for item in data["added_objects"]] == [1, 2]

    # Verify comment_changed and comment_removed in diff().
    revised_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cm authorId="0" dt="2026-12-24T12:00:00.000" idx="1">'
        '<p:pos x="1440" y="720"/>'
        "<p:text>根拠データ追記済み</p:text>"
        "</p:cm>"
        "</p:cmLst>"
    ).encode()
    later = _attach_comments(edited, tmp_path / "later.pptx", revised_xml)
    delta = diff(inventory(Template(with_classic)), inventory(Template(later)))
    assert any(
        c["field"] == "comment_changed"
        and c["before"]["text"] == "ここの根拠データを追記"
        and c["after"]["text"] == "根拠データ追記済み"
        for c in delta
    )
    assert any(
        c["field"] == "comment_removed" and c["comment"]["author"] == "佐藤花子"
        for c in delta
    )
