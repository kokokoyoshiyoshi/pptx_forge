"""Apply a small set of edits to the exact PPTX examined by sync."""

import json
import math
from copy import deepcopy
from hashlib import file_digest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from .chart_edit import set_text, update_chart
from .connections import SITES, line_geometry, site
from .drawing import fields, number, require, string
from .layout import layout_report
from .package import CX, A, C, P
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
    table_cells,
    text_content,
    transform,
)
from .template import Template, arrange_slides


class ShapeNotFoundError(ValueError):
    """No shape matches the selector."""


class AmbiguousShapeError(ValueError):
    """The selector or the matching shape's identifiers are ambiguous."""


class SourceChangedError(ValueError):
    """The original presentation no longer matches the inspected version."""


def _unique_match(matches):
    if not matches:
        raise ShapeNotFoundError("対象図形が見つかりません")
    if len(matches) > 1:
        raise AmbiguousShapeError("対象図形を一意に特定できません")
    return matches[0]


def _slide_index(slide, count):
    if type(slide) is not int or not 1 <= slide <= count:
        raise ValueError("スライド番号が不正です")
    return slide - 1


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
                node.getElementsByTagNameNS(C, "chart")
                or node.getElementsByTagNameNS(CX, "chart"),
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


def replace_text(runs, replacement):
    fields(replacement, {"from", "to"})
    source, target = (string(replacement.get(key)) for key in ("from", "to"))
    require(source, "replace_text.from は空にできません")
    require(
        all("\r" not in value and "\n" not in value for value in (source, target)),
        "replace_text に改行は使えません",
    )

    match = None
    for paragraph in runs:
        parts = []
        for run in paragraph:
            texts = children(run, A, "t")
            require(len(texts) == 1, "文字ランの構造が不正です")
            parts.append((texts[0], text_content(texts[0])))
        line = "".join(value for _, value in parts)
        start = line.find(source)
        if start == -1:
            continue
        require(
            match is None and line.find(source, start + 1) == -1,
            "置換対象の文字列が複数見つかりました",
        )
        match = parts, start

    if match is None:
        raise ValueError("置換対象の文字列が見つかりません")
    if source == target:
        return

    parts, start = match
    end = start + len(source)
    offset = 0
    for node, value in parts:
        run_end = offset + len(value)
        lo, hi = max(start, offset), min(end, run_end)
        if lo < hi:
            # Insert in the first matched run and preserve the suffix in its own run.
            inserted = target if lo == start else ""
            prefix, suffix = value[: lo - offset], value[hi - offset :]
            set_text(node, prefix + inserted + suffix)
        offset = run_end


def change_text(body, edit):
    if body is None:
        raise ValueError("文字がありません")
    paras = children(body, A, "p")
    require(
        paras and not any(body.getElementsByTagNameNS(A, t) for t in ("fld", "br")),
        "フィールドや改行を含む文字は未対応です",
    )
    runs = [children(p, A, "r") for p in paras]
    require(
        not ("text" in edit and "replace_text" in edit),
        "text と replace_text は同時に指定できません",
    )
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
            set_text(t, line)
    if "replace_text" in edit:
        replace_text(runs, edit["replace_text"])
    if "font_pt" in edit:
        sz = round(number(edit["font_pt"]) * 100)
        require(100 <= sz <= 400000 and all(runs), "文字サイズまたは文字列が不正です")
        for rs in runs:
            for r in rs:
                props = child(r, A, "rPr")
                require(props, "書式継承中の文字サイズ変更は未対応です")
                assert props is not None
                props.setAttribute("sz", str(sz))


def update_table(node, changes):
    cells = table_cells(node)
    for address, value in changes.items():
        require(address in cells, f"表の範囲外です: {address}")
        cell = cells[address]
        require(
            all(attr(cell, key) in ("", "0", "false") for key in ("hMerge", "vMerge"))
            and all(attr(cell, key) in ("", "1") for key in ("rowSpan", "gridSpan")),
            "結合セルは未対応です",
        )
        body = child(cell, A, "txBody")
        if isinstance(value, dict):
            fields(value, {"replace_text"})
            require("replace_text" in value, "replace_text が必要です")
            change_text(body, value)
        else:
            if type(value) in (int, float):
                require(
                    type(value) is int or math.isfinite(value),
                    "非有限値は使用できません",
                )
                value = str(value)
            text = string(value)
            paragraphs = children(body, A, "p")
            if len(paragraphs) == 1 and not children(paragraphs[0], A, "r"):
                paragraph = paragraphs[0]
                prefix = paragraph.prefix + ":" if paragraph.prefix else ""
                run = node.ownerDocument.createElementNS(A, prefix + "r")
                run.appendChild(node.ownerDocument.createElementNS(A, prefix + "t"))
                paragraph.insertBefore(run, child(paragraph, A, "endParaRPr"))
            change_text(body, {"text": text})


def apply_edit(slide, edit, size, seen, parts, path):
    text_operations = {"text", "replace_text", "font_pt"}
    data_operations = {"table_cells", "chart_cells"}
    operations = (
        {"move_mm", "box_mm", "points_mm", "name"} | text_operations | data_operations
    )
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
    obj, node, axes = _unique_match(matches)
    if obj.get("conflict"):
        raise AmbiguousShapeError("対象図形のIDが競合しています")
    require(
        edit.get("expected_name", obj["name"]) == obj["name"],
        "対象図形の名前が一致しません",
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
    if text_operations.intersection(edit):
        change_text(child(node, P, "txBody"), edit)
    for operation in data_operations.intersection(edit):
        changes = edit[operation]
        require(
            obj["type"] == "graphicFrame" and isinstance(changes, dict) and changes,
            "表・グラフのセル指定が必要です",
        )
        if operation == "table_cells":
            update_table(node, changes)
        else:
            update_chart(parts, path, node, changes)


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


def _prepare_edits(deck, before, edits):
    require(isinstance(edits, list) and edits, "変更配列が必要です")
    require(
        len(set(deck.slide_paths)) == len(deck.slide_paths),
        "スライドの参照が重複しています",
    )
    parts = deck.parts.copy()
    paths = deck.slide_paths
    order = None
    if isinstance(edits[0], dict) and "slide_order" in edits[0]:
        fields(edits[0], {"slide_order"})
        order = edits[0]["slide_order"]
        paths = arrange_slides(deck, parts, order)
        edits = edits[1:]
    slides = {}
    seen = {}
    for edit in edits:
        if isinstance(edit, dict) and "slide_order" in edit:
            raise ValueError("slide_order は変更配列の先頭に1回だけ指定してください")
        page = edit.get("slide") if isinstance(edit, dict) else None
        path = paths[_slide_index(page, len(paths))]
        if path not in slides:
            slides[path] = Slide(parts[path])
        apply_edit(slides[path], edit, deck.size, seen, parts, path)
    for path, slide in slides.items():
        refresh_connections(slide, seen)
        parts[path] = slide.doc.toxml(encoding="utf-8")
    with TemporaryDirectory() as temp:
        staged = Path(temp) / "output.pptx"
        with ZipFile(staged, "w", ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)
        checked = Template(staged)
        require(checked.parts == parts, "パッケージ検証失敗")
        after = inventory(checked)
        changes = diff(before, after)
        if order and len(order) > len(deck.ids):
            for page, slide in zip(order, after["slides"]):
                if slide["slide_id"] in deck.ids:
                    continue
                source = before["slides"][page - 1]
                changes.append(
                    {
                        "field": "slide_copy",
                        "slide_id": slide["slide_id"],
                        "source_slide_id": source["slide_id"],
                    }
                )
                original = dict(source, slide_id=slide["slide_id"])
                changes.extend(diff({"slides": [original]}, {"slides": [slide]}))
        return EditPlan(
            deck.path,
            deck.digest,
            staged.read_bytes(),
            after["sha256"],
            changes,
        )


def _check_source(source, digest):
    try:
        with source.open("rb") as stream:
            current = file_digest(stream, "sha256").hexdigest()
    except (FileNotFoundError, IsADirectoryError) as exc:
        raise SourceChangedError("原本が変更されました。最新版を開き直してください") from exc
    if current != digest:
        raise SourceChangedError("原本が変更されました。最新版を開き直してください")


def _output_path(output):
    path = Path(output)
    if path.suffix.lower() != ".pptx":
        raise ValueError("出力は.pptxにしてください")
    return path


class EditPlan:
    """A validated package and its structural diff, produced by Presentation.plan."""

    def __init__(self, source, source_digest, data, digest, changes):
        self._source = source
        self._source_digest = source_digest
        self._data = data
        self._digest = digest
        self._changes = changes

    @property
    def changes(self) -> list[dict]:
        return deepcopy(self._changes)

    def save_as(self, output: str | Path) -> dict:
        path = _output_path(output)
        _check_source(self._source, self._source_digest)
        path.parent.mkdir(parents=True, exist_ok=True)
        dest = path.open("xb")
        try:
            with dest:
                dest.write(self._data)
        except OSError:
            path.unlink(missing_ok=True)
            raise
        return {
            "deck": str(path),
            "sha256": self._digest,
            "changes": self.changes,
            "visual_review": "pending",
        }


class Presentation:
    """Inspect and plan partial edits to an existing local PPTX."""

    def __init__(self, source: str | Path):
        self._deck = Template(Path(source).absolute())
        self._state = inventory(self._deck)

    @property
    def slides(self) -> list[dict]:
        """Slide and shape records in the same format as the sync command."""
        return deepcopy(self._state["slides"])

    def find_shape(
        self,
        slide: int,
        *,
        id: str | None = None,
        name: str | None = None,
        shape_id: int | None = None,
        segment: int | None = None,
    ) -> dict:
        """Find a unique shape on a 1-based slide by exact ID or name."""
        if sum(value is not None for value in (id, name, shape_id)) != 1:
            raise ValueError("id、name、shape_idのいずれか1つを指定してください")
        if segment is not None and (
            id is None or type(segment) is not int or segment < 1
        ):
            raise ValueError("segmentはidとともに1以上の整数で指定してください")
        if shape_id is not None and type(shape_id) is not int:
            raise ValueError("shape_idは整数で指定してください")
        pages = self._state["slides"]
        objects = pages[_slide_index(slide, len(pages))]["objects"]
        if id is not None:
            matches = [
                obj for obj in objects
                if obj["id"] == id and obj["segment"] == (str(segment) if segment else None)
            ]
        elif name is not None:
            matches = [obj for obj in objects if obj["name"] == name]
        else:
            matches = [obj for obj in objects if obj["shape_id"] == str(shape_id)]
        shape = _unique_match(matches)
        if shape.get("conflict"):
            raise AmbiguousShapeError("対象図形のIDが競合しています")
        return deepcopy(shape)

    def layout(self, request: dict) -> dict:
        """Compute layout moves and inspect top-level bounding boxes in mm."""
        _check_source(self._deck.path, self._deck.digest)
        require(isinstance(request, dict), "配置指示が必要です")
        slides = self._state["slides"]
        page = slides[_slide_index(request.get("slide"), len(slides))]
        return layout_report(page, self._state["size_mm"].copy(), request)

    def plan(self, changes: list[dict]) -> EditPlan:
        """Validate a batch of patch instructions and prepare the exact output."""
        _check_source(self._deck.path, self._deck.digest)
        return _prepare_edits(self._deck, self._state, changes)


def patch(source, snapshot, changes, output):
    deck = Template(source)
    state = json.loads(snapshot.read_text(encoding="utf-8-sig"))
    if not (
        isinstance(state, dict)
        and state.get("format") == "pptx-forge-live-v1"
        and state.get("sha256") == deck.digest
    ):
        raise SourceChangedError("最新版が異なります。再同期してください")
    edits = json.loads(changes.read_text(encoding="utf-8-sig"))
    path = _output_path(output)
    return _prepare_edits(deck, inventory(deck), edits).save_as(path)
