"""Compile JSON diagrams into PowerPoint shape trees, in slide coordinates."""

import math
import re
import warnings
from itertools import count
from pathlib import Path
from xml.etree import ElementTree as ET

from .chart import OPTIONS, chart_part
from .connections import line_geometry, site
from .data import select
from .package import CX, A, C, P, R, add, solid, tree

UNITS = {"mm": 36000, "pt": 12700, "in": 914400}
SIZES = {"16:9": (12192000, 6858000), "4:3": (9144000, 6858000)}
PRESETS = {
    "triangle": "triangle",
    "star": "star5",
    "circle": "ellipse",
    "square": "rect",
    "rect": "rect",
    "round_rect": "roundRect",
    "ellipse": "ellipse",
    "diamond": "diamond",
    "cylinder": "can",
    "hexagon": "hexagon",
    "parallelogram": "parallelogram",
    "textbox": "rect",
}
TRACKING = "urn:pptx-forge:identity:v1"
COMMON = {"type", "name", "id"}
STROKE = {"stroke", "line_pt"}
ROLES = ("title", "statement", "heading", "body", "caption", "note")
ROLE_SIZES = {
    "title": 24,
    "statement": 20,
    "heading": 18,
    "body": 16,
    "caption": 16,
    "note": 12,
}
TEXT = {"role", "box", "text", "fill", "font", "font_pt", "color", "bold", "align"}


def require(test, message):
    if not test:
        raise ValueError(message)


def fields(obj, allowed):
    require(isinstance(obj, dict), "オブジェクトを指定してください")
    extra = set(obj) - allowed
    require(not extra, f"未対応の項目 {sorted(extra)}")


def string(value):
    require(
        isinstance(value, str)
        and not re.search(
            r"[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]", value
        ),
        "有効な文字列が必要です",
    )
    return value


def number(value):
    require(
        type(value) in (int, float) and abs(value) < 1e9 and math.isfinite(value),
        f"不正な数値 {value!r}",
    )
    return value


def valid_color(color):
    return re.fullmatch(
        r"#[0-9a-fA-F]{6}|[0-9a-fA-F]{6}|theme:(?:accent[1-6]|tx[12]|bg[12]|dk[12]|lt[12])",
        string(color),
    )


def paint(parent, color):
    if color == "none":
        add(parent, "a:noFill")
    else:
        require(valid_color(color), f"不正な色 {color}")
        solid(parent, color)


def text_body(shape, obj, *, cell=False):
    body = add(shape, "a:txBody" if cell else "p:txBody")
    props = add(
        body,
        "a:bodyPr",
        wrap="square",
        anchor="ctr",
        lIns=91440,
        rIns=91440,
        tIns=45720,
        bIns=45720,
    )
    add(props, "a:noAutofit")
    add(body, "a:lstStyle")
    size = round(number(obj.get("font_pt", ROLE_SIZES[obj.get("role", "body")])) * 100)
    require(100 <= size <= 400000, "font_pt は1〜4000")
    font = string(obj.get("font", "Meiryo UI"))
    bold = obj.get("bold", False)
    require(isinstance(bold, bool), "bold は true または false")
    alignment = {"left": "l", "center": "ctr", "right": "r"}
    align = string(obj.get("align", "center"))
    require(align in alignment, "不正な align")
    for line in string(obj.get("text", "")).split("\n"):
        para = add(body, "a:p")
        add(add(para, "a:pPr", algn=alignment[align]), "a:buNone")
        run = add(para, "a:r")
        fmt = add(run, "a:rPr", lang="ja-JP", sz=size, b=int(bold))
        paint(fmt, obj.get("color", "17335A"))
        for script in ("latin", "ea"):
            add(fmt, "a:" + script, typeface=font)
        add(run, "a:t").text = line


def transform(props, bounds, group=False, **flips):
    x, y, right, bottom = bounds
    xf = add(props, "a:xfrm", **flips)
    # Identical parent and child bounds keep all input coordinates slide-relative.
    for off, ext in [("off", "ext"), ("chOff", "chExt")] if group else [("off", "ext")]:
        add(xf, "a:" + off, x=x, y=y)
        add(xf, "a:" + ext, cx=right - x, cy=bottom - y)


def stroke(props, obj, default):
    width = round(number(obj.get("line_pt", 1.5)) * 12700)
    require(0 <= width <= 20116800, "不正な line_pt")
    line = add(props, "a:ln", w=width)
    paint(line, obj.get("stroke", default))
    return line


class Drawing:
    def __init__(self, size, scale, base, layout=None):
        self.layout = layout
        self.base = base
        self.assets = []
        self.size = size
        self.scale = scale
        self.ids = set()
        self.targets = {}
        self.slots = set()
        self.serial = count(2)
        self.root = ET.Element(f"{{{P}}}sld")
        self.canvas = tree(self.root)

    def coords(self, values, length):
        require(isinstance(values, list) and len(values) == length, f"座標は{length}値")
        return tuple(round(number(v) * self.scale) for v in values)

    def shape(self, parent, obj, kind, segment=None):
        suffix = {
            "sp": "Sp",
            "grpSp": "GrpSp",
            "cxnSp": "CxnSp",
            "graphicFrame": "GraphicFrame",
            "pic": "Pic",
        }[kind]
        shape = add(parent, "p:" + kind)
        nv = add(shape, "p:nv" + suffix + "Pr")
        name = string(obj.get("name", obj["id"]))
        if segment is not None:
            name += f"_{segment}"
        common = add(nv, "p:cNvPr", id=next(self.serial), name=name)
        ext = add(add(common, "a:extLst"), "a:ext", uri=TRACKING)
        identity = ET.SubElement(ext, f"{{{TRACKING}}}identity", id=obj["id"])
        if kind == "sp" and ("role" in obj or "text" in obj):
            role = obj.get("role", "body")
            require(role in ROLES, "不正な role")
            identity.set("role", role)
        if segment is not None:
            identity.set("segment", str(segment))
        nvprops = add(nv, "p:cNv" + suffix + "Pr")
        if obj["type"] == "textbox":
            nvprops.set("txBox", "1")
        add(nv, "p:nvPr")
        return shape

    def node(self, parent, obj, kind, segment=None):
        shape = self.shape(parent, obj, kind, segment)
        props = add(shape, "p:grpSpPr" if kind == "grpSp" else "p:spPr")
        return shape, props

    def group(self, parent, obj, children, draw=None):
        shape, props = self.node(parent, obj, "grpSp")
        boxes = (
            [draw(shape, item) for item in children]
            if draw
            else self.draw_all(shape, children)
        )
        left, top, right, bottom = zip(*boxes)
        bounds = min(left), min(top), max(right), max(bottom)
        transform(props, bounds, group=True)
        return bounds

    def freeform(self, parent, obj):
        fields(obj, COMMON | STROKE | {"commands", "fill"})
        commands = obj.get("commands")
        require(isinstance(commands, list) and commands, "パスが空です")
        tags = {
            "M": ("moveTo", 2),
            "L": ("lnTo", 2),
            "Q": ("quadBezTo", 4),
            "C": ("cubicBezTo", 6),
            "Z": ("close", 0),
        }
        steps = []
        points = []
        for row in commands:
            require(
                isinstance(row, list) and row and string(row[0]) in tags,
                "不正なパス命令",
            )
            tag, n = tags[row[0]]
            require(steps or tag == "moveTo", "Mから開始してください")
            values = self.coords(row[1:], n)
            pts = list(zip(values[::2], values[1::2]))
            points.extend(pts)
            steps.append((tag, pts))
        xs, ys = zip(*points)
        x, y = min(xs), min(ys)
        w, h = max(xs) - x, max(ys) - y
        require(w or h, "長さ0のパス")
        bounds = x, y, x + w, y + h
        _, props = self.node(parent, obj, "sp")
        transform(props, bounds)
        geom = add(props, "a:custGeom")
        for name in ("avLst", "gdLst", "ahLst", "cxnLst"):
            add(geom, "a:" + name)
        add(geom, "a:rect", l="l", t="t", r="r", b="b")
        path = add(add(geom, "a:pathLst"), "a:path", w=max(w, 1), h=max(h, 1))
        for tag, pts in steps:
            cmd = add(path, "a:" + tag)
            for u, v in pts:
                add(cmd, "a:pt", x=u - x, y=v - y)
        paint(props, obj.get("fill", "none"))
        stroke(props, obj, "15599C")
        return bounds

    def draw_all(self, parent, objects):
        # Resolve forward references without changing the original stacking order.
        def attached(item):
            return (
                isinstance(item, dict)
                and item.get("type") == "route"
                and "connect" in item
            )

        ordered = {}
        boxes = []
        for index in sorted(range(len(objects)), key=lambda i: attached(objects[i])):
            boxes.append(self.draw(parent, objects[index]))
            ordered[index] = parent[-1]
        if objects:
            parent[-len(objects) :] = [ordered[i] for i in range(len(objects))]
        return boxes

    def route(self, parent, obj):
        fields(obj, COMMON | STROKE | {"points", "connect", "start", "end"})
        links = []
        if "connect" in obj:
            refs = obj["connect"]
            require(
                "points" not in obj and isinstance(refs, list) and len(refs) == 2,
                "connect は始終点の2件。points とは併用できません",
            )
            pts = []
            for ref in refs:
                fields(ref, {"id", "side"})
                key = string(ref.get("id"))
                require(
                    key in self.targets and self.targets[key][0] is parent,
                    f"同じ階層の標準図形が必要です: {key}",
                )
                _, numeric, preset, box = self.targets[key]
                index, point = site(preset, string(ref.get("side")), box)
                links.append((numeric, index))
                pts.append(point)
            require(links[0][0] != links[1][0], "自己接続はできません")
        else:
            points = obj.get("points")
            require(isinstance(points, list) and len(points) >= 2, "points は2点以上")
            pts = [self.coords(p, 2) for p in points]
        last = len(pts) - 2

        def segment(container, index):
            bounds, flip_h, flip_v = line_geometry(*pts[index : index + 2])
            shape, props = self.node(
                container, obj, "cxnSp", index + 1 if last else None
            )
            for tag, (numeric, idx) in zip(("stCxn", "endCxn"), links):
                add(shape[0][1], "a:" + tag, id=numeric, idx=idx)
            transform(props, bounds, flipH=flip_h, flipV=flip_v)
            add(
                add(
                    props, "a:prstGeom", prst="straightConnector1" if links else "line"
                ),
                "a:avLst",
            )
            line = stroke(props, obj, "15599C")
            for key, tag, position in (
                ("start", "headEnd", 0),
                ("end", "tailEnd", last),
            ):
                tip = obj.get(key, "none") if index == position else "none"
                require(
                    tip in ("none", "triangle", "stealth", "oval", "diamond", "arrow"),
                    f"不正な矢印 {tip}",
                )
                add(line, "a:" + tag, type=tip)
            return bounds

        if last == 0:
            return segment(parent, 0)
        return self.group(parent, obj, range(last + 1), segment)

    def frame(self, parent, obj, x, y, w, h):
        chart = obj["type"] == "chart"
        options = (
            {
                "kind",
                "legend",
                "gridlines",
                "colors",
                "font",
                "font_pt",
                "x_title",
                "y_title",
                "log_y",
                "error_y",
                "line_series",
                *OPTIONS,
                "right_title",
            }
            if chart
            else {"font", "font_pt", "header_fill", "align"}
        )
        fields(obj, COMMON | {"box", "rows", "source", "sheet", "columns"} | options)
        rows = select(obj, self.base)
        for row in rows:
            for value in row:
                string(str(value))
        frame = self.shape(parent, obj, "graphicFrame")
        xf = add(frame, "p:xfrm")
        add(xf, "a:off", x=x, y=y)
        add(xf, "a:ext", cx=w, cy=h)
        data = add(
            add(frame, "a:graphic"),
            "a:graphicData",
            uri=C if chart else A.rsplit("/", 1)[0] + "/table",
        )
        if chart:
            for label in ("x_title", "y_title", "right_title"):
                string(obj.get(label, ""))
            require(type(obj.get("log_y", False)) is bool, "log_y は true または false")
            require(
                type(obj.get("gridlines", True)) is bool,
                "gridlines は true または false",
            )
            require(
                obj.get("legend", "b") in ("b", "t", "l", "r", "none"),
                "legend が不正です",
            )
            if "colors" in obj:
                colors = obj["colors"]
                require(
                    isinstance(colors, list)
                    and colors
                    and all(valid_color(c) for c in colors),
                    "colors はRGBの配列です",
                )
            string(obj.get("font", "Meiryo UI"))
            require(1 <= number(obj.get("font_pt", 16)) <= 4000, "font_pt が不正です")
            part, book = chart_part(obj, rows)
            extended = part.tag == f"{{{CX}}}chartSpace"
            if extended:
                data.set("uri", CX)
            self.assets.append(("chartEx" if extended else "chart", part, book))
            add(data, "cx:chart" if extended else "c:chart").set(
                f"{{{R}}}id", f"rId{1 + len(self.assets)}"
            )
            return
        table = add(data, "a:tbl")
        add(table, "a:tblPr", firstRow=1)
        grid = add(table, "a:tblGrid")
        for i in range(len(rows[0])):
            add(grid, "a:gridCol", w=w // len(rows[0]) + int(i < w % len(rows[0])))
        for i, row in enumerate(rows):
            tr = add(table, "a:tr", h=h // len(rows) + int(i < h % len(rows)))
            for value in row:
                cell = add(tr, "a:tc")
                text_body(
                    cell,
                    {
                        **obj,
                        "text": str(value),
                        "bold": i == 0,
                        "color": "FFFFFF" if not i else "17335A",
                    },
                    cell=True,
                )
                props = add(cell, "a:tcPr", anchor="ctr")
                for side in "LRTB":
                    paint(add(props, "a:ln" + side, w=6350), "CEDDEB")
                paint(
                    props,
                    obj.get("header_fill", "17335A")
                    if not i
                    else ("EDF4FA" if i % 2 else "FFFFFF"),
                )

    def image(self, parent, obj, bounds):
        fields(obj, COMMON | {"box", "source", "crop"})
        path = self.base / string(obj.get("source"))
        raw = path.read_bytes()
        if (
            raw.startswith(b"\x89PNG\r\n\x1a\n")
            and raw[12:16] == b"IHDR"
            and b"IEND" in raw[-16:]
        ):
            fmt = "png"
        elif raw.startswith(b"\xff\xd8\xff") and raw.endswith(b"\xff\xd9"):
            fmt = "jpeg"
        else:
            raise ValueError("PNG/JPEGを指定してください。自動変換は行いません")
        if len(raw) > 10_000_000:
            warnings.warn(
                f"{obj['id']}: 画像が10MB超です。原画質で保持します", stacklevel=2
            )
        self.assets.append(("image", fmt, raw))
        pic = self.shape(parent, obj, "pic")
        fill = add(pic, "p:blipFill")
        add(fill, "a:blip").set(f"{{{R}}}embed", f"rId{1 + len(self.assets)}")
        crop = obj.get("crop", [0] * 4)
        require(isinstance(crop, list) and len(crop) == 4, "crop は左上右下の4値")
        a, b, c, d = [round(number(v) * 1000) for v in crop]
        require(
            min(a, b, c, d) >= 0 and a + c < 100000 and b + d < 100000,
            "crop 範囲が不正です",
        )
        add(fill, "a:srcRect", l=a, t=b, r=c, b=d)
        add(add(fill, "a:stretch"), "a:fillRect")
        props = add(pic, "p:spPr")
        transform(props, bounds)
        add(add(props, "a:prstGeom", prst="rect"), "a:avLst")

    @staticmethod
    def with_theme(obj):
        kind = obj["type"]
        if kind in PRESETS:
            defaults = {"color": "theme:tx1"}
            if kind != "textbox":
                defaults.update(fill="theme:bg1", stroke="theme:accent1")
        elif kind == "chart":
            defaults = {"colors": [f"theme:accent{i}" for i in range(1, 7)]}
        elif kind == "table":
            defaults = {"header_fill": "theme:accent1"}
        elif kind == "route":
            defaults = {"stroke": "theme:accent1"}
        else:
            defaults = {}
        return defaults | obj

    def draw(self, parent, obj):
        require(isinstance(obj, dict), "図形はオブジェクトで指定")
        key = string(obj.get("id"))
        require(key.strip() and key not in self.ids, f"空または重複したID {key}")
        self.ids.add(key)
        try:
            kind = string(obj.get("type"))
            from .diagrams import PATTERNS, diagram_shapes

            if kind in PATTERNS:
                return self.group(parent, obj, diagram_shapes(obj, self.scale))
            if kind == "gantt":
                from .gantt import gantt_shapes

                return self.group(parent, obj, gantt_shapes(obj, self.scale))
            if kind == "group":
                fields(obj, COMMON | {"children"})
                children = obj.get("children")
                require(isinstance(children, list) and children, "空のグループ")
                return self.group(parent, obj, children)
            if self.layout:
                obj = self.with_theme(obj)
            if kind == "route":
                bounds = self.route(parent, obj)
            elif kind == "freeform":
                bounds = self.freeform(parent, obj)
            else:
                if "slot" in obj:
                    require(
                        self.layout is not None
                        and parent is self.canvas
                        and "box" not in obj,
                        "slot はテンプレートの最上位で box の代わりに使います",
                    )
                    obj = obj.copy()
                    assert self.layout is not None
                    slot = obj.pop("slot")
                    x, y, w, h = self.layout.bounds(slot)
                    require(
                        slot not in self.slots,
                        f"同じ配置枠が複数回指定されました: {slot}",
                    )
                    self.slots.add(slot)
                else:
                    x, y, w, h = self.coords(obj.get("box"), 4)
                require(w > 0 and h > 0, "幅と高さは正の値")
                bounds = x, y, x + w, y + h
                if kind in ("table", "chart"):
                    require(
                        parent is self.canvas, "表・グラフは最上位に指定してください"
                    )
                    self.frame(parent, obj, x, y, w, h)
                elif kind == "image":
                    self.image(parent, obj, bounds)
                else:
                    require(kind in PRESETS, f"未対応の図形 {kind}")
                    fields(obj, COMMON | TEXT | STROKE)
                    shape, props = self.node(parent, obj, "sp")
                    transform(props, bounds)
                    add(add(props, "a:prstGeom", prst=PRESETS[kind]), "a:avLst")
                    self.targets[key] = (
                        parent,
                        shape[0][0].attrib["id"],
                        PRESETS[kind],
                        bounds,
                    )
                    plain = kind == "textbox"
                    paint(props, obj.get("fill", "none" if plain else "EDF4FA"))
                    stroke(props, obj, "none" if plain else "15599C")
                    text_body(shape, obj)
            lft, top, right, bottom = bounds
            require(
                lft >= 0
                and top >= 0
                and right <= self.size[0]
                and bottom <= self.size[1],
                "スライド領域外",
            )
            return bounds
        except ValueError as exc:
            raise ValueError(f"{key}: {exc}") from exc


def compile_deck(spec, base_dir: str | Path = ".", template=None, layout=None):
    fields(spec, {"version", "unit", "aspect", "slides"})
    require(type(spec.get("version")) is int and spec["version"] == 1, "version は1")
    unit = string(spec.get("unit", "mm"))
    aspect = string(spec.get("aspect", "16:9"))
    require(unit in UNITS and aspect in SIZES, "不正な unit または aspect")
    require(
        isinstance(spec.get("slides"), list) and spec["slides"], "slides が必要です"
    )
    require(
        template is not None or layout is None,
        "layout の指定にはテンプレートが必要です",
    )
    size = template.size if template else SIZES[aspect]
    slides = []
    for i, slide in enumerate(spec["slides"], 1):
        try:
            fields(slide, {"objects", "layout"} if template else {"objects"})
            require(isinstance(slide.get("objects"), list), "objects が必要です")
            selected = (
                template.choose(slide.get("layout", layout)) if template else None
            )
            drawing = Drawing(size, UNITS[unit], Path(base_dir), selected)
            drawing.draw_all(drawing.canvas, slide["objects"])
            slides.append((drawing.root, drawing.assets, selected))
        except ValueError as exc:
            raise ValueError(f"slide {i}: {exc}") from exc
    return size, slides
