"""Cardinal connection sites in DrawingML preset geometry order."""

_CARDINAL = {"top": 0, "left": 1, "bottom": 2, "right": 3}
SITES = {
    "rect": _CARDINAL,
    "roundRect": _CARDINAL,
    "diamond": _CARDINAL,
    "ellipse": {k: 2 * v for k, v in _CARDINAL.items()},
    "can": {k: v + 1 for k, v in _CARDINAL.items()},
    "hexagon": {"left": 3, "right": 0},
}


def site(preset, side, box):
    index = SITES.get(preset, {}).get(side)
    if index is None:
        raise ValueError(f"未対応の接続点 {preset} / {side}")
    l, t, r, b = box
    x, y = (l + r) // 2, (t + b) // 2
    return index, {"top": (x, t), "bottom": (x, b), "left": (l, y), "right": (r, y)}[
        side
    ]


def line_geometry(first, last):
    (x, y), (u, v) = first, last
    if first == last:
        raise ValueError("長さ0の区間")
    return (min(x, u), min(y, v), max(x, u), max(y, v)), int(u < x), int(v < y)
