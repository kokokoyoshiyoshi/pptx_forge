"""Expand declarative diagrams into ordinary editable PowerPoint shapes."""

from itertools import pairwise
from math import ceil, cos, sin, sqrt, tau

from .drawing import COMMON, UNITS, fields, number, require, string, valid_color

PATTERNS = {
    "comparison": {"columns", "rows"},
    "roadmap": {"items"},
    "hierarchy": {"root"},
    "cycle": {"items", "center"},
    "matrix": {"x_axis", "y_axis", "quadrants"},
    "sticky_grid": {"items", "columns", "categories", "blank_slots"},
    "swimlane": {"lanes", "flows"},
}
NAVY = "17365A"
LIGHT = "EDF4FA"
BORDER = "CBD5E1"
BLANK_BORDER = "94A3B8"
STICKY_PALETTE = {
    "yellow": "FEF3C7",
    "blue": "DBEAFE",
    "green": "DCFCE7",
    "pink": "FCE7F3",
    "purple": "EDE9FE",
    "orange": "FFEDD5",
    "gray": "F1F5F9",
}
_STICKY_CYCLE = tuple(STICKY_PALETTE.values())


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


def _nonneg_int(value, name):
    require(type(value) is int and value >= 0, f"{name} は0以上の整数です")
    return value


def _pos_int(value, name):
    require(type(value) is int and value >= 1, f"{name} は1以上の整数です")
    return value


def _sticky_color(value, name="fill"):
    text = string(value)
    if text in STICKY_PALETTE:
        return STICKY_PALETTE[text]
    require(valid_color(text), f"{name} は色名・RGB・テーマ色です")
    return text


def _axis_spec(value):
    if isinstance(value, dict):
        fields(value, {"label", "low", "high"})
        require(bool(value), "軸定義に label / low / high のいずれかが必要です")
        return {k: _label(v) for k, v in value.items()}
    return {"label": _label(value)}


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

    def block(
        self,
        key,
        box,
        text,
        fill=LIGHT,
        color=NAVY,
        bold=False,
        kind="rect",
        *,
        stroke="none",
        line_pt=None,
    ):
        require(
            box[2] >= (5.08 + self.pt * 0.36) * self.mm
            and box[3] >= (2.54 + self.pt * 0.42) * self.mm,
            "図の幅または高さが不足しています。box を広げるか項目を減らしてください",
        )
        shape = {
            "type": kind,
            "id": self.prefix + key,
            "box": box,
            "text": text,
            "fill": fill,
            "stroke": stroke,
            "color": color,
            "bold": bold,
            "font": self.font,
            "font_pt": self.pt,
        }
        if line_pt is not None:
            shape["line_pt"] = line_pt
        self.shapes.append(shape)

    def line(self, key, a, b, arrow=False, *, stroke=None, line_pt=2):
        self.shapes.append(
            {
                "type": "route",
                "id": self.prefix + key,
                "points": [a, b],
                "stroke": self.accent if stroke is None else stroke,
                "line_pt": line_pt,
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

    def matrix(self, obj):
        quadrants = obj.get("quadrants")
        require(
            isinstance(quadrants, list) and len(quadrants) == 4,
            "quadrants は4件必要です",
        )
        x_axis = _axis_spec(obj["x_axis"]) if "x_axis" in obj else None
        y_axis = _axis_spec(obj["y_axis"]) if "y_axis" in obj else None
        gap = 2 * self.mm
        y_band = min(28 * self.mm, self.w * 0.16) if y_axis else 0
        x_band = min(13 * self.mm, self.h * 0.13) if x_axis else 0
        gx = self.x + (y_band + gap if y_axis else 0)
        gy = self.y
        gw = self.w - (gx - self.x)
        gh = self.h - (x_band + gap if x_axis else 0)
        require(
            gw > 0 and gh > 0,
            "図の幅または高さが不足しています。box を広げるか項目を減らしてください",
        )
        axis_gap = max(3 * self.mm, min(6 * self.mm, gw * 0.03, gh * 0.05))
        qw = (gw - axis_gap) / 2
        qh = (gh - axis_gap) / 2
        mid_x = gx + qw + axis_gap / 2
        mid_y = gy + qh + axis_gap / 2
        self.line("axis.y", [mid_x, gy + gh], [mid_x, gy], True)
        self.line("axis.x", [gx, mid_y], [gx + gw, mid_y], True)

        if y_axis:
            if set(y_axis) == {"label"}:
                slot_h = min(gh, max((2.8 + self.pt * 0.44) * self.mm, gh * 0.24))
                self.block(
                    "y_axis.label",
                    [self.x, gy + (gh - slot_h) / 2, y_band, slot_h],
                    y_axis["label"],
                    "none",
                    NAVY,
                    True,
                )
            else:
                slot_h = min(
                    (gh - 2 * gap) / 3,
                    max((2.8 + self.pt * 0.44) * self.mm, gh * 0.22),
                )
                positions = {
                    "high": gy,
                    "label": gy + (gh - slot_h) / 2,
                    "low": gy + gh - slot_h,
                }
                for key, top in positions.items():
                    if key in y_axis:
                        self.block(
                            f"y_axis.{key}",
                            [self.x, top, y_band, slot_h],
                            y_axis[key],
                            "none",
                            NAVY,
                            key == "label",
                        )

        if x_axis:
            y_bottom = gy + gh + gap
            if set(x_axis) == {"label"}:
                self.block(
                    "x_axis.label",
                    [gx, y_bottom, gw, x_band],
                    x_axis["label"],
                    "none",
                    NAVY,
                    True,
                )
            else:
                slot_w = (gw - 2 * gap) / 3
                positions = {
                    "low": gx,
                    "label": gx + (gw - slot_w) / 2,
                    "high": gx + gw - slot_w,
                }
                for key, left in positions.items():
                    if key in x_axis:
                        self.block(
                            f"x_axis.{key}",
                            [left, y_bottom, slot_w, x_band],
                            x_axis[key],
                            "none",
                            NAVY,
                            key == "label",
                        )

        inner_gap = 1.5 * self.mm
        header_h = min(max((2.8 + self.pt * 0.44) * self.mm, qh * 0.24), qh)
        for qi, quad in enumerate(quadrants):
            fields(quad, {"title", "items", "fill", "blank_slots"})
            title = _label(quad.get("title"))
            items = quad.get("items", [])
            require(isinstance(items, list), "items は配列です")
            texts = [_label(item) for item in items]
            blanks = _nonneg_int(quad.get("blank_slots", 0), "blank_slots")
            card_fill = _sticky_color(quad["fill"]) if "fill" in quad else LIGHT
            row, col = divmod(qi, 2)
            qx = gx + col * (qw + axis_gap)
            qy = gy + row * (qh + axis_gap)
            self.block(
                f"q{qi + 1}.header",
                [qx, qy, qw, header_h],
                title,
                self.accent if qi == 1 else NAVY,
                "FFFFFF",
                True,
            )
            total = len(texts) + blanks
            if not total:
                continue
            cy = qy + header_h + inner_gap
            ch = qh - header_h - inner_gap
            require(
                ch > 0,
                "図の幅または高さが不足しています。box を広げるか項目を減らしてください",
            )
            if total == 1:
                cols, rows = 1, 1
            elif total == 2:
                cols, rows = (2, 1) if qw >= ch * 1.6 else (1, 2)
            elif total <= 4:
                cols, rows = 2, 2
            elif total <= 6:
                cols, rows = 3, 2
            else:
                cols = ceil(sqrt(total))
                rows = ceil(total / cols)
            cw = (qw - inner_gap * (cols - 1)) / cols
            card_h = (ch - inner_gap * (rows - 1)) / rows
            for k in range(total):
                kr, kc = divmod(k, cols)
                card_box = [
                    qx + kc * (cw + inner_gap),
                    cy + kr * (card_h + inner_gap),
                    cw,
                    card_h,
                ]
                if k < len(texts):
                    self.block(
                        f"q{qi + 1}.item{k + 1}",
                        card_box,
                        texts[k],
                        card_fill,
                        NAVY,
                        False,
                        "round_rect",
                        stroke=BORDER,
                        line_pt=0.75,
                    )
                else:
                    self.block(
                        f"q{qi + 1}.blank{k - len(texts) + 1}",
                        card_box,
                        "",
                        "FFFFFF",
                        NAVY,
                        False,
                        "round_rect",
                        stroke=BLANK_BORDER,
                        line_pt=1.0,
                    )

    def sticky_grid(self, obj):
        raw_items = obj.get("items", [])
        require(isinstance(raw_items, list), "items は配列です")
        blanks = _nonneg_int(obj.get("blank_slots", 0), "blank_slots")
        total = len(raw_items) + blanks
        require(total >= 1, "items または blank_slots を1件以上指定してください")

        explicit_cats = "categories" in obj
        color_map = {}
        if explicit_cats:
            raw_cats = obj["categories"]
            require(
                isinstance(raw_cats, dict) and raw_cats,
                "categories は1件以上の辞書です",
            )
            color_map = {
                _label(k): _sticky_color(v, "categories") for k, v in raw_cats.items()
            }

        cards = []
        for item in raw_items:
            if isinstance(item, dict):
                fields(item, {"text", "category", "fill"})
                text = _label(item.get("text"))
                cat = _label(item["category"]) if "category" in item else None
                if cat is not None:
                    if explicit_cats:
                        require(cat in color_map, f"未定義の分類 {cat}")
                    elif cat not in color_map:
                        color_map[cat] = _STICKY_CYCLE[
                            len(color_map) % len(_STICKY_CYCLE)
                        ]
                if "fill" in item:
                    fill = _sticky_color(item["fill"])
                elif cat is not None:
                    fill = color_map[cat]
                else:
                    fill = STICKY_PALETTE["yellow"]
                cards.append((text, fill))
            else:
                cards.append((_label(item), STICKY_PALETTE["yellow"]))

        if "columns" in obj:
            cols = _pos_int(obj["columns"], "columns")
        elif total <= 3:
            cols = total
        elif total == 4:
            cols = 4 if self.w >= self.h * 2.5 else 2
        elif total <= 6:
            cols = 3
        elif total <= 8:
            cols = 4
        elif total == 9:
            cols = 3
        else:
            cols = min(total, max(2, round(sqrt(total * self.w / self.h))))

        gap = 3 * self.mm
        if color_map:
            legend_h = min(
                max((2.8 + self.pt * 0.44) * self.mm, self.h * 0.09), self.h * 0.25
            )
            count = len(color_map)
            chip_w = min(48 * self.mm, (self.w - gap * (count - 1)) / count)
            for idx, (name, fill) in enumerate(color_map.items(), 1):
                self.block(
                    f"legend.{idx}",
                    [self.x + (idx - 1) * (chip_w + gap), self.y, chip_w, legend_h],
                    name,
                    fill,
                    NAVY,
                    True,
                    "round_rect",
                    stroke=BORDER,
                    line_pt=0.75,
                )
            grid_y = self.y + legend_h + gap
            grid_h = self.h - legend_h - gap
            require(
                grid_h > 0,
                "図の幅または高さが不足しています。box を広げるか項目を減らしてください",
            )
        else:
            grid_y, grid_h = self.y, self.h

        rows = ceil(total / cols)
        cw = (self.w - gap * (cols - 1)) / cols
        ch = (grid_h - gap * (rows - 1)) / rows
        for i in range(total):
            row, col = divmod(i, cols)
            card_box = [
                self.x + col * (cw + gap),
                grid_y + row * (ch + gap),
                cw,
                ch,
            ]
            if i < len(cards):
                text, fill = cards[i]
                self.block(
                    f"card{i + 1}",
                    card_box,
                    text,
                    fill,
                    NAVY,
                    False,
                    "round_rect",
                    stroke=BORDER,
                    line_pt=0.75,
                )
            else:
                self.block(
                    f"blank{i - len(cards) + 1}",
                    card_box,
                    "",
                    "FFFFFF",
                    NAVY,
                    False,
                    "round_rect",
                    stroke=BLANK_BORDER,
                    line_pt=1.25,
                )

    def swimlane(self, obj):
        raw_lanes = _items(obj.get("lanes"), 2)
        parsed_lanes = []
        seen_ids = set()
        max_cols = 1
        for lane in raw_lanes:
            fields(lane, {"title", "steps", "fill"})
            title = _label(lane.get("title"))
            lane_fill = _sticky_color(lane["fill"]) if "fill" in lane else LIGHT
            raw_steps = _items(lane.get("steps"), 1)
            steps = []
            used_cols = set()
            next_col = 1
            for step in raw_steps:
                if isinstance(step, dict):
                    fields(step, {"id", "title", "column", "fill"})
                    stitle = _label(step.get("title"))
                    sid = _label(step["id"]) if "id" in step else None
                    if sid is not None:
                        require(sid not in seen_ids, f"重複した工程ID {sid}")
                        seen_ids.add(sid)
                    col = (
                        _pos_int(step["column"], "column")
                        if "column" in step
                        else next_col
                    )
                    sfill = (
                        _sticky_color(step["fill"]) if "fill" in step else lane_fill
                    )
                else:
                    stitle = _label(step)
                    sid = None
                    col = next_col
                    sfill = lane_fill
                require(
                    col not in used_cols,
                    f"同じレーン内で列 {col} が重複しています",
                )
                used_cols.add(col)
                next_col = col + 1
                max_cols = max(max_cols, col)
                steps.append((sid, stitle, col, sfill))
            parsed_lanes.append((title, steps))

        has_flows = "flows" in obj
        flows = []
        if has_flows:
            raw_flows = obj["flows"]
            require(isinstance(raw_flows, list), "flows は配列です")
            for flow in raw_flows:
                fields(flow, {"from", "to"})
                src = _label(flow.get("from"))
                dst = _label(flow.get("to"))
                require(
                    src in seen_ids and dst in seen_ids,
                    f"未定義の工程ID {src} -> {dst}",
                )
                require(src != dst, "自己接続はできません")
                flows.append((src, dst))

        lane_gap = 2.5 * self.mm
        lane_h = (self.h - lane_gap * (len(parsed_lanes) - 1)) / len(parsed_lanes)
        header_w = min(44 * self.mm, self.w * 0.22)
        header_gap = 4 * self.mm
        area_x = self.x + header_w + header_gap
        area_w = self.w - header_w - header_gap
        col_gap = (
            max(4 * self.mm, min(10 * self.mm, area_w / (max_cols * 4)))
            if max_cols > 1
            else 0
        )
        step_w = (area_w - col_gap * (max_cols - 1)) / max_cols
        step_pad_y = min(3 * self.mm, lane_h * 0.12)
        step_h = lane_h - 2 * step_pad_y

        step_index = {}
        for li, (title, steps) in enumerate(parsed_lanes):
            lane_y = self.y + li * (lane_h + lane_gap)
            if li > 0:
                div_y = lane_y - lane_gap / 2
                self.line(
                    f"divider{li}",
                    [self.x, div_y],
                    [self.x + self.w, div_y],
                    False,
                    stroke=BORDER,
                    line_pt=1,
                )
            self.block(
                f"lane{li + 1}.header",
                [self.x, lane_y, header_w, lane_h],
                title,
                NAVY if li % 2 == 0 else self.accent,
                "FFFFFF",
                True,
            )
            lane_boxes = []
            for si, (sid, stitle, col, sfill) in enumerate(steps):
                sx = area_x + (col - 1) * (step_w + col_gap)
                sy = lane_y + step_pad_y
                sbox = [sx, sy, step_w, step_h]
                self.block(
                    f"lane{li + 1}.step{si + 1}",
                    sbox,
                    stitle,
                    sfill,
                    NAVY,
                    False,
                    "round_rect",
                    stroke=BORDER,
                    line_pt=1,
                )
                lane_boxes.append((col, sbox))
                if sid is not None:
                    step_index[sid] = (li, col, sbox)
            if not has_flows:
                ordered = [box for _, box in sorted(lane_boxes, key=lambda p: p[0])]
                for fi, (a, b) in enumerate(pairwise(ordered), 1):
                    self.line(
                        f"lane{li + 1}.flow{fi}",
                        [a[0] + a[2], a[1] + a[3] / 2],
                        [b[0], b[1] + b[3] / 2],
                        True,
                    )

        if has_flows:
            for fi, (src, dst) in enumerate(flows, 1):
                sl, sc, sb = step_index[src]
                dl, dc, db = step_index[dst]
                if dc > sc:
                    p1 = [sb[0] + sb[2], sb[1] + sb[3] / 2]
                    p2 = [db[0], db[1] + db[3] / 2]
                elif dc < sc:
                    p1 = [sb[0], sb[1] + sb[3] / 2]
                    p2 = [db[0] + db[2], db[1] + db[3] / 2]
                elif dl > sl:
                    p1 = [sb[0] + sb[2] / 2, sb[1] + sb[3]]
                    p2 = [db[0] + db[2] / 2, db[1]]
                else:
                    p1 = [sb[0] + sb[2] / 2, sb[1]]
                    p2 = [db[0] + db[2] / 2, db[1] + db[3]]
                self.line(f"flow{fi}", p1, p2, True)


def diagram_shapes(obj, scale):
    diagram = Diagram(obj, scale)
    getattr(diagram, obj["type"])(obj)
    return diagram.shapes
