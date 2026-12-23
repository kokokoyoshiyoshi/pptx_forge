"""Plan slide-relative placement. Only explicit match_size operations resize shapes."""

from html import escape
from itertools import combinations
from math import ceil

from .drawing import fields, number, require, string


def _region(value, regions):
    if isinstance(value, str):
        require(value in regions, f"未定義の領域です: {value}")
        return regions[value]
    require(
        isinstance(value, list) and len(value) == 4, "region は領域名または座標4値です"
    )
    box = list(map(number, value))
    require(min(box[2:]) > 0, "領域には正の幅・高さが必要です")
    return box


def _axis(op):
    direction = op.get("direction", "horizontal")
    require(direction in ("horizontal", "vertical"), "direction が不正です")
    return int(direction == "vertical")


def _split(op, regions, gap):
    fields(op, {"action", "region", "names", "ratio", "direction", "gap_mm"})
    region = _region(op.get("region", "slide"), regions)
    names, ratios = op.get("names"), op.get("ratio")
    require(
        isinstance(names, list)
        and isinstance(ratios, list)
        and len(names) == len(ratios) >= 2,
        "names と ratio を同じ長さで指定してください",
    )
    axis = _axis(op)
    length = region[axis + 2] - (len(names) - 1) * gap
    require(
        length > 0 and all(number(r) > 0 for r in ratios), "領域の比率・間隔が不正です"
    )
    cursor = region[axis]
    for name, ratio in zip(names, ratios):
        require(
            string(name).strip() and name not in regions, "空または重複した領域名です"
        )
        box = region.copy()
        box[axis] = cursor
        box[axis + 2] = length * ratio / sum(ratios)
        regions[name] = box
        cursor += box[axis + 2] + gap


def _place(op, boxes, regions, gap):
    action = op["action"]
    common = {"action", "targets", "region"}
    if action == "move":
        fields(op, {"action", "targets", "move_mm"})
        delta = op.get("move_mm", [])
        require(isinstance(delta, list) and len(delta) == 2, "move_mm は2値です")
        dx, dy = map(number, delta)
        for box in boxes:
            box[0] += dx
            box[1] += dy
        return
    if action == "match_size":
        fields(op, {"action", "targets", "dimension"})
        dimension = op.get("dimension")
        require(
            dimension in ("width", "height", "both"), "揃える寸法を指定してください"
        )
        for box in boxes[1:]:
            if dimension in ("width", "both"):
                box[2] = boxes[0][2]
            if dimension in ("height", "both"):
                box[3] = boxes[0][3]
        return
    if action == "swap":
        fields(op, {"action", "targets"})
        require(len(boxes) == 2, "位置交換には2図形が必要です")
        first, second = boxes
        first[:2], second[:2] = second[:2], first[:2]
        return
    if action == "align":
        fields(op, common | {"edge"})
        edges = ("left", "center", "right", "top", "middle", "bottom")
        edge = op.get("edge")
        require(edge in edges, "揃える端 edge が不正です")
        axis, position = divmod(edges.index(edge), 3)
        frame = _region(op["region"], regions) if "region" in op else boxes[0]
        anchor = frame[axis] + frame[axis + 2] * position / 2
        for box in boxes:
            box[axis] = anchor - box[axis + 2] * position / 2
        return
    if action in ("stack", "distribute"):
        fields(
            op, common | {"direction"} | ({"gap_mm"} if action == "stack" else set())
        )
        axis = _axis(op)
        region = _region(op["region"], regions) if "region" in op else None
        if action == "distribute":
            require(len(boxes) >= 2, "均等配置には2図形以上必要です")
            boxes.sort(key=lambda b: b[axis])
        cursor = region[axis] if region else boxes[0][axis]
        if action == "distribute":
            length = (
                region[axis + 2]
                if region
                else boxes[-1][axis] + boxes[-1][axis + 2] - cursor
            )
            gap = (length - sum(b[axis + 2] for b in boxes)) / (len(boxes) - 1)
            require(gap >= 0, "均等配置する幅または高さが不足しています")
        for box in boxes:
            box[axis] = cursor
            cursor += box[axis + 2] + gap
            if region:
                box[1 - axis] = region[1 - axis]
                require(
                    cursor - gap <= region[axis] + region[axis + 2] + 1e-6
                    and box[3 - axis] <= region[3 - axis],
                    "領域に収まりません",
                )
        return
    require(action == "grid", f"未対応の配置です: {action}")
    fields(op, common | {"columns", "gap_mm"})
    cols = op.get("columns")
    require(type(cols) is int and cols > 0, "columns は正の整数です")
    rows = ceil(len(boxes) / cols)
    x, y, w, h = _region(op.get("region", "slide"), regions)
    cell_w = (w - gap * (cols - 1)) / cols
    cell_h = (h - gap * (rows - 1)) / rows
    for i, box in enumerate(boxes):
        require(box[2] <= cell_w and box[3] <= cell_h, "グリッドのセルに収まりません")
        box[0] = x + (i % cols) * (cell_w + gap) + (cell_w - box[2]) / 2
        box[1] = y + (i // cols) * (cell_h + gap) + (cell_h - box[3]) / 2


def _issues(boxes, size):
    issues = []
    for key, (x, y, w, h) in boxes.items():
        if min(x, y) < -1e-5 or x + w > size[0] + 1e-5 or y + h > size[1] + 1e-5:
            issues.append({"kind": "outside", "targets": [key]})
    for (a, (x, y, w, h)), (b, (u, v, p, q)) in combinations(boxes.items(), 2):
        if (
            min(x + w, u + p) - max(x, u) > 1e-5
            and min(y + h, v + q) - max(y, v) > 1e-5
        ):
            issues.append({"kind": "overlap", "targets": [a, b]})
    return issues


def layout_report(page, size, request):
    fields(request, {"slide", "operations", "locked"})
    operations = request.get("operations", [])
    locked = request.get("locked", [])
    require(
        isinstance(operations, list) and isinstance(locked, list),
        "operations と locked は配列です",
    )
    objects = {}
    skipped = []
    for obj in page["objects"]:
        if obj["parent"] is not None:
            continue
        if (
            obj.get("conflict")
            or obj["type"] == "cxnSp"
            or "box_mm" not in obj
            or any(v not in ("0", "false", "") for v in obj.get("orientation", []))
        ):
            skipped.append(obj["name"])
            continue
        key = obj["id"] or int(obj["shape_id"])
        objects[key] = obj
    require(
        all(type(k) in (str, int) and k in objects for k in locked),
        "固定対象が不正です",
    )
    before = {k: obj["box_mm"].copy() for k, obj in objects.items()}
    boxes = {k: box.copy() for k, box in before.items()}
    regions = {"slide": [0, 0, *size]}
    for op in operations:
        require(isinstance(op, dict) and "action" in op, "action が必要です")
        gap = number(op.get("gap_mm", 0))
        require(gap >= 0, "gap_mm は0以上です")
        if op["action"] == "split":
            _split(op, regions, gap)
            continue
        targets = op.get("targets", [])
        require(
            isinstance(targets, list)
            and targets
            and all(type(k) in (str, int) and k in boxes for k in targets)
            and len(set(targets)) == len(targets),
            "配置対象が未対応、重複または不明です",
        )
        _place(op, [boxes[k] for k in targets], regions, gap)
    edits = []
    for key, box in boxes.items():
        delta = [round(box[i] - before[key][i], 7) for i in (0, 1)]
        resized = box[2:] != before[key][2:]
        if resized:
            require(
                objects[key]["type"] == "sp", "寸法の統一は標準図形と文字枠が対象です"
            )
        if not any(delta) and not resized:
            continue
        require(key not in locked, f"固定図形は移動できません: {key}")
        selector = (
            {"id": key}
            if isinstance(key, str)
            else {"shape_id": key, "expected_name": objects[key]["name"]}
        )
        change = {"box_mm": box.copy()} if resized else {"move_mm": delta}
        edits.append({"slide": request["slide"], **selector, **change})
    return {
        "size_mm": size,
        "regions": regions,
        "edits": edits,
        "skipped": skipped,
        "before": _issues(before, size),
        "after": _issues(boxes, size),
        "objects": [
            {"key": k, "name": objects[k]["name"], "before": before[k], "after": box}
            for k, box in boxes.items()
        ],
    }


def layout_html(report):
    width, height = report["size_mm"]
    html = [
        '<!doctype html><meta charset="utf-8"><title>配置比較</title>',
        "<style>body{font:16px sans-serif;margin:3%;color:#152f44}main{display:flex;gap:2%}section{width:49%}article{position:relative;border:1px solid #879baa}div{position:absolute;box-sizing:border-box;border:1px solid #678;background:#6587a219;overflow:hidden;font-size:12px}.move{border:2px solid #007968}.issue{background:#fc603839;border-color:#c43b12}</style>",
        "<p>緑枠は移動対象、赤は重なり・領域外の候補です。</p><main>",
    ]
    for key, title in (("before", "変更前"), ("after", "変更後")):
        flagged = {k for issue in report[key] for k in issue["targets"]}
        html.append(
            f'<section><h2>{title}</h2><article style="aspect-ratio:{width}/{height}">'
        )
        for obj in report["objects"]:
            x, y, w, h = obj[key]
            style = f"left:{100 * x / width}%;top:{100 * y / height}%;width:{100 * w / width}%;height:{100 * h / height}%"
            state = "move" if obj["before"] != obj["after"] else ""
            if obj["key"] in flagged:
                state += " issue"
            html.append(
                f'<div class="{state}" style="{style}">{escape(obj["name"])}</div>'
            )
        html.append("</article></section>")
    return "".join(html) + "</main>"
