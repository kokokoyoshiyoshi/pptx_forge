"""Expand declarative diagrams into ordinary editable PowerPoint shapes."""

from math import cos, sin, tau

from .drawing import COMMON, UNITS, fields, number, require, string, valid_color

PATTERNS = {
    "comparison": {"columns", "rows"},
    "roadmap": {"items"},
    "hierarchy": {"root"},
    "cycle": {"items", "center"},
}
NAVY = "17365A"
LIGHT = "EDF4FA"


def _label(value):
    text = string(value)
    require(text.strip(), "項目名は空にできません")
    return text


def _items(values, minimum):
    require(
        isinstance(values, list) and len(values) >= minimum,
        f"項目は{minimum}件以上必要です",
    )
    return values


class Diagram:
    def __init__(self, obj, scale):
        fields(
            obj, COMMON | {"box", "font", "font_pt", "accent"} | PATTERNS[obj["type"]]
        )
        box = obj.get("box")
        require(isinstance(box, list) and len(box) == 4, "box は4値です")
        self.x, self.y, self.w, self.h = map(number, box)
        require(
            self.x >= 0 and self.y >= 0 and self.w > 0 and self.h > 0,
            "box の範囲が不正です",
        )
        self.mm = UNITS["mm"] / scale
        self.pt = number(obj.get("font_pt", 16))
        require(1 <= self.pt <= 4000, "font_pt は1〜4000")
        self.font = string(obj.get("font", "Meiryo UI"))
        self.accent = string(obj.get("accent", "007970"))
        require(valid_color(self.accent), "accent は RGB またはテーマ色です")
        self.prefix = obj["id"] + "."
        self.shapes = []

    def block(self, key, box, text, fill=LIGHT, color=NAVY, bold=False, kind="rect"):
        require(
            box[2] >= (5.08 + self.pt * 0.36) * self.mm
            and box[3] >= (2.54 + self.pt * 0.42) * self.mm,
            "図の幅または高さが不足しています。box を広げるか項目を減らしてください",
        )
        self.shapes.append(
            {
                "type": kind,
                "id": self.prefix + key,
                "box": box,
                "text": text,
                "fill": fill,
                "stroke": "none",
                "color": color,
                "bold": bold,
                "font": self.font,
                "font_pt": self.pt,
            }
        )

    def line(self, key, a, b, arrow=False):
        self.shapes.append(
            {
                "type": "route",
                "id": self.prefix + key,
                "points": [a, b],
                "stroke": self.accent,
                "line_pt": 2,
                **({"end": "triangle"} if arrow else {}),
            }
        )

    def comparison(self, obj):
        columns = _items(obj.get("columns"), 3)
        rows = _items(obj.get("rows"), 1)
        gap = self.mm
        w = (self.w + gap) / len(columns)
        h = (self.h + gap) / (len(rows) + 1)
        for i, row in enumerate([columns, *rows]):
            require(
                isinstance(row, list) and len(row) == len(columns),
                f"{i}行目の列数が一致しません",
            )
            for j, text in enumerate(row):
                fill = (
                    (NAVY if not j else self.accent)
                    if not i
                    else ("DCE9F4" if not j else LIGHT if i % 2 else "F7F9FC")
                )
                box = [self.x + j * w, self.y + i * h, w - gap, h - gap]
                self.block(
                    f"r{i}.c{j}",
                    box,
                    _label(text) if not i or not j else string(text),
                    fill,
                    "FFFFFF" if not i else NAVY,
                    not i or not j,
                )

    def roadmap(self, obj):
        items = _items(obj.get("items"), 2)
        w = self.w / len(items)
        mid = self.y + self.h * 0.35
        d = min(18 * self.mm, w * 0.45, self.h * 0.2)
        self.line("axis", [self.x + w / 2, mid], [self.x + self.w, mid], True)
        for i, item in enumerate(items):
            fields(item, {"title", "period", "detail"})
            left = self.x + w * i
            key = f"step{i + 1}"
            self.block(
                key + ".period",
                [left, self.y, w, self.h * 0.25],
                _label(item.get("period")),
                "none",
                self.accent,
                True,
            )
            self.block(
                key + ".number",
                [left + (w - d) / 2, mid - d / 2, d, d],
                str(i + 1),
                self.accent,
                "FFFFFF",
                True,
                "ellipse",
            )
            detail = string(item.get("detail", ""))
            self.block(
                key + ".title",
                [
                    left + self.mm,
                    self.y + self.h * 0.5,
                    w - 2 * self.mm,
                    self.h * (0.2 if detail else 0.5),
                ],
                _label(item.get("title")),
                NAVY,
                "FFFFFF",
                True,
            )
            if detail:
                self.block(
                    key + ".detail",
                    [
                        left + self.mm,
                        self.y + self.h * 0.7,
                        w - 2 * self.mm,
                        self.h * 0.3,
                    ],
                    detail,
                )

    def hierarchy(self, obj):
        leaves = 0
        levels = []

        def visit(node, depth):
            nonlocal leaves
            fields(node, {"title", "children"})
            title = _label(node.get("title"))
            children = node.get("children", [])
            require(isinstance(children, list), "children は配列です")
            if depth == len(levels):
                levels.append([])
            centers = [visit(c, depth + 1) for c in children]
            if centers:
                center = (centers[0] + centers[-1]) / 2
            else:
                center = leaves + 0.5
                leaves += 1
            levels[depth].append((center, title, centers))
            return center

        visit(obj.get("root"), 0)
        require(len(levels) > 1, "root に子項目が必要です")
        pitch = self.w / leaves
        width = min(pitch * 0.92, 85 * self.mm)
        height = min(self.h / (len(levels) * 2 - 1), 26 * self.mm)
        step = (self.h - height) / (len(levels) - 1)
        for depth, level in enumerate(levels):
            top = self.y + depth * step
            for j, (center, title, children) in enumerate(level):
                key = f"level{depth}.node{j + 1}"
                cx = self.x + center * pitch
                fill = NAVY if not depth else self.accent if children else LIGHT
                self.block(
                    key,
                    [cx - width / 2, top, width, height],
                    title,
                    fill,
                    "FFFFFF" if children else NAVY,
                    True,
                )
                if not children:
                    continue
                if len(children) == 1:
                    self.line(key + ".stem", [cx, top + height], [cx, top + step])
                    continue
                joint = top + (height + step) / 2
                self.line(key + ".stem", [cx, top + height], [cx, joint])
                xs = [self.x + c * pitch for c in children]
                self.line(key + ".branch", [xs[0], joint], [xs[-1], joint])
                for k, x in enumerate(xs):
                    self.line(f"{key}.child{k + 1}", [x, joint], [x, top + step])

    def cycle(self, obj):
        items = _items(obj.get("items"), 3)
        n = len(items)
        w = self.w * min(0.27, 1.35 / n)
        h = self.h * min(0.22, 1.1 / n)
        cx, cy = self.x + self.w / 2, self.y + self.h / 2
        centers = [
            (
                cx + sin(tau * i / n) * (self.w - w) / 2,
                cy - cos(tau * i / n) * (self.h - h) / 2,
            )
            for i in range(n)
        ]
        for i, (x, y) in enumerate(centers):
            u, v = centers[(i + 1) % n]
            dx, dy = u - x, v - y
            fraction = 0.5 / max(abs(dx) / w, abs(dy) / h)
            require(fraction < 0.45, "矢印の幅が不足しています。項目を減らしてください")
            self.line(
                f"arrow{i + 1}",
                [x + dx * fraction, y + dy * fraction],
                [u - dx * fraction, v - dy * fraction],
                True,
            )
            self.block(
                f"node{i + 1}",
                [x - w / 2, y - h / 2, w, h],
                _label(items[i]),
                self.accent if not i else NAVY,
                "FFFFFF",
                True,
            )
        if "center" in obj:
            self.block(
                "center",
                [cx - w / 2, cy - h / 2, w, h],
                _label(obj["center"]),
                "none",
                self.accent,
                True,
            )


def diagram_shapes(obj, scale):
    diagram = Diagram(obj, scale)
    getattr(diagram, obj["type"])(obj)
    return diagram.shapes
