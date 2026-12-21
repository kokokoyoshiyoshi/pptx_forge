"""Apply a small set of edits to the exact PPTX examined by sync."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from .connections import SITES, line_geometry, site
from .drawing import fields, number, require, string
from .package import A, C, P
from .sync import (
    EMU,
    Slide,
    attr,
    bounds,
    child,
    children,
    diff,
    elements,
    inventory,
    transform,
)
from .template import Template


def coords(values, n):
    require(isinstance(values, list) and len(values) == n, "座標の個数が不正です")
    return [round(number(v) * EMU) for v in values]


def change_geometry(obj, node, axes, edit, size):
    require("connections" not in obj, "接着線は接続先の図形を移動してください")
    xf = transform(node)
    require(axes and "box_mm" in obj, "回転または座標変換が未対応です")
    box = bounds(xf)
    assert box is not None
    assert xf is not None
    off, ext = child(xf, A, "off"), child(xf, A, "ext")
    assert off is not None and ext is not None
    if "points_mm" in edit:
        pts = edit["points_mm"]
        geom = child(child(node, P, "spPr"), A, "prstGeom")
        require(
            obj["type"] == "cxnSp" and geom and geom.getAttribute("prst") == "line",
            "独立直線に限ります",
        )
        require(isinstance(pts, list) and len(pts) == 2, "始点と終点が必要です")
        start, end = (coords(pt, 2) for pt in pts)
        require(start != end, "長さ0の線です")
    elif "box_mm" in edit:
        x, y, w, h = coords(edit["box_mm"], 4)
        require(
            w > 0 and h > 0 and obj["type"] != "cxnSp",
            "正の幅・高さが必要です。線はpoints_mmを使用",
        )
        if obj["type"] == "graphicFrame":
            require(
                node.getElementsByTagNameNS(C, "chart"),
                "グラフ以外のフレームは移動のみ",
            )
        start, end = [x, y], [x + w, y + h]
    else:
        delta = coords(edit["move_mm"], 2)
        start = [round(a * s + b) + d for (a, b), (s, _), d in zip(axes, box, delta)]
        end = [v + round(a * w) for v, (a, _), (_, w) in zip(start, axes, box)]
    for i, (scale, offset) in enumerate(axes):
        require(
            0 <= start[i] <= size[i] and 0 <= end[i] <= size[i], "スライドの領域外です"
        )
        lo, hi = [round((v - offset) / scale) for v in (start[i], end[i])]
        if "points_mm" in edit:
            xf.setAttribute(("flipH", "flipV")[i], str(int(hi < lo)))
        axis = "xy"[i]
        off.setAttribute(axis, str(min(lo, hi)))
        if "move_mm" not in edit:
            require(lo != hi or start[i] == end[i], "指定寸法は丸め後に0になります")
            ext.setAttribute("c" + axis, str(abs(hi - lo)))


def change_text(node, edit):
    body = child(node, P, "txBody")
    if body is None:
        raise ValueError("文字がありません")
    paras = children(body, A, "p")
    require(
        paras and not any(body.getElementsByTagNameNS(A, t) for t in ("fld", "br")),
        "フィールドや改行を含む文字は未対応です",
    )
    runs = [children(p, A, "r") for p in paras]
    if "text" in edit:
        lines = string(edit["text"]).split("\n")
        require(
            len(lines) == len(runs)
            and all(len(rs) == 1 and len(children(rs[0], A, "t")) == 1 for rs in runs),
            "段落数の変更・混在書式は未対応です",
        )
        for rs, line in zip(runs, lines):
            t = child(rs[0], A, "t")
            assert t is not None
            while t.firstChild:
                t.removeChild(t.firstChild)
            t.appendChild(node.ownerDocument.createTextNode(line))
    if "font_pt" in edit:
        sz = round(number(edit["font_pt"]) * 100)
        require(100 <= sz <= 400000 and all(runs), "文字サイズまたは文字列が不正です")
        for rs in runs:
            for r in rs:
                props = child(r, A, "rPr")
                require(props, "書式継承中の文字サイズ変更は未対応です")
                assert props is not None
                props.setAttribute("sz", str(sz))


def apply_edit(slide, edit, size, seen):
    operations = {"move_mm", "box_mm", "points_mm", "name", "text", "font_pt"}
    fields(edit, operations | {"slide", "id", "segment", "shape_id", "expected_name"})
    require(operations.intersection(edit), "変更項目がありません")
    require(
        len({"move_mm", "box_mm", "points_mm"}.intersection(edit)) <= 1,
        "座標操作が重複しています",
    )
    if "id" in edit:
        require("shape_id" not in edit and string(edit["id"]), "対象IDが不正です")
        segment = edit.get("segment")
        require(
            segment is None or type(segment) is int and segment > 0,
            "区間番号は1以上です",
        )
        matches = [
            row
            for row in slide.items
            if row[0]["id"] == edit["id"]
            and row[0]["segment"] == (str(segment) if segment else None)
        ]
    else:
        require(
            "segment" not in edit
            and type(edit.get("shape_id")) is int
            and "expected_name" in edit,
            "shape_idとexpected_nameが必要です",
        )
        matches = [
            row for row in slide.items if row[0]["shape_id"] == str(edit["shape_id"])
        ]
    require(len(matches) == 1, "対象図形を一意に特定できません")
    obj, node, axes = matches[0]
    require(
        not obj.get("conflict")
        and edit.get("expected_name", obj["name"]) == obj["name"],
        "IDまたは名前が競合しています",
    )
    require(node not in seen, "同一図形に複数の操作があります")
    if {"move_mm", "box_mm", "points_mm"}.intersection(edit):
        for prior, geometry in seen.items():
            if geometry:
                require(
                    not ancestor(prior, node) and not ancestor(node, prior),
                    "親と子の座標は別々に変更してください",
                )
        change_geometry(obj, node, axes, edit, size)
        seen[node] = True
    else:
        seen[node] = False
    if "name" in edit:
        require(string(edit["name"]).strip(), "空の名前です")
        next(m for n in elements(node) for m in children(n, P, "cNvPr")).setAttribute(
            "name", edit["name"]
        )
    if "text" in edit or "font_pt" in edit:
        change_text(node, edit)


def ancestor(parent, node):
    while node.parentNode:
        node = node.parentNode
        if node is parent:
            return True
    return False


def refresh_connections(slide, seen):
    """Recompute straight lines in local coordinates after both ends are edited."""
    targets = {o["shape_id"]: (o, n) for o, n, _ in slide.items}
    moved = {o["shape_id"] for o, n, _ in slide.items if seen.get(n)}
    for obj, line, _ in slide.items:
        links = obj.get("connections", {})
        if not any(link["shape_id"] in moved for link in links.values()):
            continue
        message = f"{obj['name']}: 接続を安全に更新できません"
        geom = child(child(line, P, "spPr"), A, "prstGeom")
        require(
            len(links) == 2
            and not obj.get("conflict")
            and attr(geom, "prst") in ("straightConnector1", "line"),
            message,
        )
        pts = []
        for ref in links.values():
            key = ref["shape_id"]
            require(key in targets, message)
            target, node = targets[key]
            preset = attr(child(child(node, P, "spPr"), A, "prstGeom"), "prst")
            side = next(
                (k for k, v in SITES.get(preset, {}).items() if str(v) == ref["index"]),
                None,
            )
            xf = transform(node)
            box = bounds(xf)
            require(
                side
                and node.parentNode is line.parentNode
                and not target.get("conflict")
                and not int(attr(xf, "rot") or 0)
                and all(attr(xf, k) in ("", "false", "0") for k in ("flipH", "flipV"))
                and box,
                message,
            )
            assert box
            (x, w), (y, h) = box
            pts.append(site(preset, side, (x, y, x + w, y + h))[1])
        (x, y, r, b), fh, fv = line_geometry(*pts)
        xf = transform(line)
        off, ext = child(xf, A, "off"), child(xf, A, "ext")
        if xf is None or off is None or ext is None or int(attr(xf, "rot") or 0):
            raise ValueError(message)
        for part, values in [
            (off, {"x": x, "y": y}),
            (ext, {"cx": r - x, "cy": b - y}),
            (xf, {"flipH": fh, "flipV": fv}),
        ]:
            for name, value in values.items():
                part.setAttribute(name, str(value))


def patch(source, snapshot, changes, output):
    deck = Template(source)
    state = json.loads(snapshot.read_text(encoding="utf-8-sig"))
    require(
        isinstance(state, dict)
        and state.get("format") == "pptx-forge-live-v1"
        and state.get("sha256") == deck.digest,
        "最新版が異なります。再同期してください",
    )
    edits = json.loads(changes.read_text(encoding="utf-8-sig"))
    require(isinstance(edits, list) and edits, "変更配列が必要です")
    require(output.suffix.lower() == ".pptx", "出力は.pptxにしてください")
    require(
        len(set(deck.slide_paths)) == len(deck.slide_paths),
        "スライドの参照が重複しています",
    )
    before = inventory(deck)
    slides = {}
    seen = {}
    for edit in edits:
        i = edit.get("slide") if isinstance(edit, dict) else None
        require(type(i) is int and 1 <= i <= len(deck.ids), "スライド番号が不正です")
        assert i is not None
        path = deck.slide_paths[i - 1]
        if path not in slides:
            slides[path] = Slide(deck.parts[path])
        apply_edit(slides[path], edit, deck.size, seen)
    for path, slide in slides.items():
        refresh_connections(slide, seen)
        deck.parts[path] = slide.doc.toxml(encoding="utf-8")
    with TemporaryDirectory() as temp:
        staged = Path(temp) / "output.pptx"
        with ZipFile(staged, "w", ZIP_DEFLATED) as z:
            for name, data in deck.parts.items():
                z.writestr(name, data)
        checked = Template(staged)
        require(checked.parts == deck.parts, "パッケージ検証失敗")
        after = inventory(checked)
        require(Template(source).digest == deck.digest, "処理中に原本が更新されました")
        output.parent.mkdir(parents=True, exist_ok=True)
        with output.open("xb") as dest:
            dest.write(staged.read_bytes())
    return {
        "deck": str(output),
        "sha256": after["sha256"],
        "changes": diff(before, after),
        "visual_review": "pending",
    }
