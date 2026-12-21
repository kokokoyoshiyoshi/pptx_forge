"""Convert a limited SVG vocabulary to a standalone editable diagram spec."""

import re
import unicodedata
import warnings
from xml.etree import ElementTree as ET

from .drawing import SIZES, UNITS, number, require

NUM = r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?"
STYLE = {
    "fill",
    "stroke",
    "stroke-width",
    "font-family",
    "font-size",
    "font-weight",
    "text-anchor",
}
ATTR = {
    "svg": "viewBox width height version",
    "g": "",
    "rect": "x y width height",
    "circle": "cx cy r",
    "ellipse": "cx cy rx ry",
    "line": "x1 y1 x2 y2 marker-end",
    "polygon": "points",
    "polyline": "points",
    "path": "d",
    "text": "x y",
}


def scalar(value):
    require(re.fullmatch(NUM + "(?:px)?", value), f"数値またはpxが必要です: {value}")
    return number(float(value.removesuffix("px")))


def tokens(data, path=False):
    pattern = NUM + (r"|[a-zA-Z]" if path else "")
    require(not re.sub(pattern, "", data).strip(" ,\n\r\t"), "不正な座標列")
    return re.findall(pattern, data)


def numbers(data):
    return [scalar(t) for t in tokens(data)]


def path_commands(data):
    parts = tokens(data, True)
    i = 0
    x = y = x0 = y0 = 0.0
    cmd = ""
    while i < len(parts):
        if parts[i].isalpha():
            cmd = parts[i]
            i += 1
        op = cmd.upper()
        require(op in ("M", "L", "H", "V", "Q", "C", "Z"), f"未対応のパス命令 {cmd}")
        if op == "Z":
            yield ["Z"]
            x, y = x0, y0
            cmd = ""
            continue
        n = {"H": 1, "V": 1, "Q": 4, "C": 6}.get(op, 2)
        args = [scalar(s) for s in parts[i : i + n]]
        require(len(args) == n, "パス座標が不足しています")
        i += n
        if cmd.islower():
            args = [v + (y if op == "V" or j % 2 else x) for j, v in enumerate(args)]
        if op == "H":
            op, args = "L", [args[0], y]
        elif op == "V":
            op, args = "L", [x, args[0]]
        x, y = args[-2:]
        if op == "M":
            x0, y0 = x, y
            cmd = "l" if cmd == "m" else "L"
        yield [op, *args]


def color(value):
    s = value.lower()
    mapping = {
        "none": "none",
        "black": "000000",
        "white": "FFFFFF",
        "red": "FF0000",
        "blue": "0000FF",
        "green": "008000",
    }
    if s in mapping:
        return mapping[s]
    require(re.fullmatch("#(?:[a-f0-9]{3}|[a-f0-9]{6})", s), f"未対応色 {value}")
    return s[1:] if len(s) == 7 else "".join(c * 2 for c in s[1:])


def transformed(view, operation):
    x, y, s = view
    for part in operation.strip().split(")"):
        if not part.strip():
            continue
        name, _, data = part.strip(" ,").partition("(")
        vals = numbers(data)
        require(len(vals) in (1, 2), "変換の引数が不正です")
        if name.strip() == "translate":
            x += vals[0] * s
            y += (vals[1] if len(vals) > 1 else 0) * s
        else:
            require(
                name.strip() == "scale" and vals[0] == vals[-1] and vals[0] > 0,
                f"未対応の変換 {part}",
            )
            s = number(s * vals[0])
    return x, y, s


def triangle_markers(root, ns):
    markers = {}
    for defs in list(root):
        if defs.tag.removeprefix(ns) != "defs":
            continue
        require(not defs.attrib, "defs属性は未対応です")
        for marker in defs:
            name = marker.get("id")
            msg = f"未対応のマーカー定義 {marker.tag} {name}"
            require(
                marker.tag.removeprefix(ns) == "marker"
                and name
                and name not in markers
                and len(marker) == 1,
                msg,
            )
            require(
                set(marker.attrib)
                <= {
                    "id",
                    "markerWidth",
                    "markerHeight",
                    "refX",
                    "refY",
                    "orient",
                    "markerUnits",
                }
                and marker.get("orient") == "auto"
                and marker.get("markerUnits", "strokeWidth") == "strokeWidth",
                msg,
            )
            w = scalar(marker.get("markerWidth", "3"))
            h = scalar(marker.get("markerHeight", "3"))
            require(
                min(w, h) > 0
                and scalar(marker.get("refX", "0")) == w
                and scalar(marker.get("refY", "0")) == h / 2,
                msg,
            )
            poly = marker[0]
            require(
                poly.tag.removeprefix(ns) == "polygon"
                and not len(poly)
                and set(poly.attrib) <= {"points", "fill"},
                msg,
            )
            pts = numbers(poly.get("points", ""))
            require(
                len(pts) == 6
                and set(zip(pts[::2], pts[1::2])) == {(0, 0), (0, h), (w, h / 2)},
                msg,
            )
            markers[name] = color(poly.get("fill", "black"))
        root.remove(defs)
    return markers


def convert_svg(source, box=None):
    raw = source.read_text(encoding="utf-8-sig")
    require(
        "<!DOCTYPE" not in raw and "<?xml-stylesheet" not in raw,
        "DTD・外部スタイルは未対応です",
    )
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise ValueError(str(exc)) from exc
    ns = "{http://www.w3.org/2000/svg}"
    require(root.tag in ("svg", ns + "svg"), "svgルートが必要です")
    if "viewBox" in root.attrib:
        view = numbers(root.attrib["viewBox"])
    else:
        view = [0, 0, scalar(root.get("width", "")), scalar(root.get("height", ""))]
    require(len(view) == 4 and min(view[2:]) > 0, "viewBoxが不正です")
    left, top, w, h = view
    sw, sh = [v / UNITS["mm"] for v in SIZES["16:9"]]
    bx, by, bw, bh = box if box is not None else [10, 10, sw - 20, sh - 20]
    require(
        0 <= bx < bx + bw <= sw and 0 <= by < by + bh <= sh,
        "配置枠がスライド領域外です",
    )
    scale = number(min(bw / w, bh / h))
    initial = (
        bx + (bw - w * scale) / 2 - left * scale,
        by + (bh - h * scale) / 2 - top * scale,
        scale,
    )
    names = {n.get("id") for n in root.iter()}
    markers = triangle_markers(root, ns)
    serial = 0
    errors = []

    def visit(node, parent, style):
        nonlocal serial
        tag = node.tag.removeprefix(ns)
        ident = node.get("id")
        if not ident:
            serial += 1
            while f"svg-{serial}" in names:
                serial += 1
            ident = f"svg-{serial}"
        try:
            require(tag in ATTR and (node is root or tag != "svg"), "未対応要素")
            extra = (
                set(node.attrib)
                - STYLE
                - {"id", "style", "transform"}
                - set(ATTR[tag].split())
            )
            require(not extra, f"未対応属性 {sorted(extra)}")
            props = style | {k: v for k, v in node.attrib.items() if k in STYLE}
            for decl in node.get("style", "").split(";"):
                if decl.strip():
                    k, _, v = decl.partition(":")
                    require(k.strip() in STYLE and v.strip(), f"未対応スタイル {decl}")
                    props[k.strip()] = v.strip()
            x, y, s = transformed(parent, node.get("transform", ""))

            def val(k):
                return scalar(node.get(k, "0"))

            def point(a, b):
                return [x + s * a, y + s * b]

            obj = {"id": ident}
            if tag in ("svg", "g"):
                kids = [visit(c, (x, y, s), props) for c in node]
                return obj | {"type": "group", "children": kids}
            require(not len(node), "子要素は未対応です")
            pt = s * 72 / 25.4
            fill = color(props.get("fill", "black"))
            stroke = color(props.get("stroke", "none"))
            width = scalar(props.get("stroke-width", "1")) * pt
            require(width >= 0, "負の線幅")
            if not width:
                stroke = "none"
            obj.update(stroke=stroke, line_pt=width, fill=fill)
            if tag == "rect":
                return obj | {
                    "type": "rect",
                    "box": [
                        *point(val("x"), val("y")),
                        s * val("width"),
                        s * val("height"),
                    ],
                }
            if tag in ("circle", "ellipse"):
                a, b = (
                    (val("r"), val("r")) if tag == "circle" else (val("rx"), val("ry"))
                )
                return obj | {
                    "type": "ellipse",
                    "box": [*point(val("cx") - a, val("cy") - b), 2 * a * s, 2 * b * s],
                }
            if tag == "line":
                obj.pop("fill")
                marker = node.get("marker-end", "none")
                if marker != "none":
                    match = re.fullmatch(r"url\(#([^()]+)\)", marker)
                    require(
                        match and markers.get(match[1]) == stroke and stroke != "none",
                        f"矢印定義または線色が不一致 {marker}",
                    )
                    obj["end"] = "triangle"
                    warnings.warn(
                        f"{ident}: 矢印の寸法はPowerPoint標準になります", stacklevel=2
                    )
                return obj | {
                    "type": "route",
                    "points": [
                        point(val("x1"), val("y1")),
                        point(val("x2"), val("y2")),
                    ],
                }
            if tag == "text":
                require(
                    stroke == "none" and fill != "none",
                    "文字の縁取り・透明文字は未対応です",
                )
                anchor = props.get("text-anchor", "start")
                weight = props.get("font-weight", "normal")
                require(
                    anchor in ("start", "middle", "end")
                    and weight in ("normal", "bold", "400", "700"),
                    "未対応の文字配置・太さ",
                )
                text = " ".join((node.text or "").split())
                require(text, "空の文字列")
                fs = scalar(props.get("font-size", "16")) * s
                tw = 6 + fs * sum(
                    1.06 if unicodedata.east_asian_width(c) in "WF" else 0.7
                    for c in text
                )
                tx, ty = point(val("x"), val("y"))
                tx -= {"start": 2.54, "middle": tw / 2, "end": tw - 2.54}[anchor]
                warnings.warn(
                    f"{ident}: 文字位置と幅は推定です。プレビューで確認してください",
                    stacklevel=2,
                )
                return {
                    "id": ident,
                    "type": "textbox",
                    "box": [tx, ty - fs * 1.1 - 1.27, tw, fs * 1.5 + 2.54],
                    "text": text,
                    "color": fill,
                    "align": {"start": "left", "middle": "center", "end": "right"}[
                        anchor
                    ],
                    "font_pt": fs * 72 / 25.4,
                    "font": props.get("font-family", "Meiryo UI"),
                    "bold": weight in ("bold", "700"),
                }
            if tag == "path":
                rows = list(path_commands(node.get("d", "")))
            else:
                pts = numbers(node.get("points", ""))
                require(len(pts) >= 4 and len(pts) % 2 == 0, "点列が不正です")
                rows = [
                    ["M" if i == 0 else "L", *pts[i : i + 2]]
                    for i in range(0, len(pts), 2)
                ]
                if tag == "polygon":
                    rows.append(["Z"])
            commands = [
                [op, *[v for a, b in zip(args[::2], args[1::2]) for v in point(a, b)]]
                for op, *args in rows
            ]
            return obj | {"type": "freeform", "commands": commands}
        except ValueError as exc:
            errors.append(f"<{tag}> {ident}: {exc}")
            return None

    group = visit(root, initial, {})
    require(not errors, " / ".join(errors))
    return {"version": 1, "unit": "mm", "slides": [{"objects": [group]}]}
