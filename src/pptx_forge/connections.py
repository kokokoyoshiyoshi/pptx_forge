"""Connection sites and routing geometry in DrawingML preset order."""

import math
from dataclasses import dataclass

_CARDINAL = {"top": 0, "left": 1, "bottom": 2, "right": 3}
SITES = {
    "rect": _CARDINAL,
    "roundRect": _CARDINAL,
    "diamond": _CARDINAL,
    "ellipse": {k: 2 * v for k, v in _CARDINAL.items()},
    "can": {k: v + 1 for k, v in _CARDINAL.items()},
    "hexagon": {
        "right": 0,
        "bottom_right": 1,
        "bottom_left": 2,
        "left": 3,
        "top_left": 4,
        "top_right": 5,
    },
    "parallelogram": {
        "top": 0,
        "right": 2,
        "bottom": 4,
        "left": 5,
    },
    "triangle": {
        "top": 0,
        "left": 1,
        "bottom_left": 2,
        "bottom": 3,
        "bottom_right": 4,
        "right": 5,
    },
}

DEFAULT_ROUTING = "straight"
ROUTINGS = {
    "straight": "straightConnector1",
    "bent": "bentConnector3",
    "curved": "curvedConnector3",
}
_VERTICAL_SIDES = {
    "top",
    "bottom",
    "top_left",
    "top_right",
    "bottom_left",
    "bottom_right",
}
_HORIZONTAL_SIDES = {"left", "right"}
_ALL_SIDES = _VERTICAL_SIDES | _HORIZONTAL_SIDES
_ROT_90 = 5400000


@dataclass(frozen=True)
class ConnectorGeometry:
    """DrawingML transform, preset, and slide-space waypoints for a connector."""

    preset: str
    routing: str
    bounds: tuple[int, int, int, int]
    xfrm_bounds: tuple[int, int, int, int]
    flip_h: int
    flip_v: int
    rot: int
    adj1: int | None
    waypoints: tuple[tuple[int, int], ...]


def routing_preset(routing: str = DEFAULT_ROUTING) -> str:
    """Validate routing mode and return its DrawingML connector preset name."""
    if not isinstance(routing, str) or routing not in ROUTINGS:
        raise ValueError(f"未対応の routing {routing!r}")
    return ROUTINGS[routing]


def site(preset, side, box):
    index = SITES.get(preset, {}).get(side)
    if index is None:
        raise ValueError(f"未対応の接続点 {preset} / {side}")
    left, top, right, bottom = box
    width, height = right - left, bottom - top
    short = min(width, height)
    cx, cy = (left + right) // 2, (top + bottom) // 2
    if preset == "hexagon":
        dx = short // 4
        points = {
            "right": (right, cy),
            "bottom_right": (right - dx, bottom),
            "bottom_left": (left + dx, bottom),
            "left": (left, cy),
            "top_left": (left + dx, top),
            "top_right": (right - dx, top),
        }
    elif preset == "parallelogram":
        dx = short // 8
        points = {
            "top": (cx, top),
            "right": (right - dx, cy),
            "bottom": (cx, bottom),
            "left": (left + dx, cy),
        }
    elif preset == "triangle":
        dx = width // 4
        points = {
            "top": (cx, top),
            "left": (left + dx, cy),
            "bottom_left": (left, bottom),
            "bottom": (cx, bottom),
            "bottom_right": (right, bottom),
            "right": (right - dx, cy),
        }
    else:
        points = {
            "top": (cx, top),
            "bottom": (cx, bottom),
            "left": (left, cy),
            "right": (right, cy),
        }
    return index, points[side]


def line_geometry(first, last):
    (x, y), (u, v) = first, last
    if first == last:
        raise ValueError("長さ0の区間")
    return (min(x, u), min(y, v), max(x, u), max(y, v)), int(u < x), int(v < y)


def connector_geometry(
    first,
    last,
    routing: str = DEFAULT_ROUTING,
    *,
    start_side: str | None = None,
    end_side: str | None = None,
    adj: float = 0.5,
) -> ConnectorGeometry:
    """Compute DrawingML transform and waypoints for straight, bent, or curved routing."""
    preset = routing_preset(routing)
    bounds, flip_h, flip_v = line_geometry(first, last)
    for label, side_name in (("start_side", start_side), ("end_side", end_side)):
        if side_name is not None and (
            not isinstance(side_name, str) or side_name not in _ALL_SIDES
        ):
            raise ValueError(f"未対応の接続方向 {label}={side_name!r}")
    if type(adj) not in (int, float) or not math.isfinite(adj) or not 0 <= adj <= 1:
        raise ValueError(f"adj は0〜1の数値です: {adj!r}")

    (x, y), (u, v) = first, last
    if routing == "straight":
        return ConnectorGeometry(
            preset=preset,
            routing=routing,
            bounds=bounds,
            xfrm_bounds=bounds,
            flip_h=flip_h,
            flip_v=flip_v,
            rot=0,
            adj1=None,
            waypoints=((x, y), (u, v)),
        )

    if start_side is not None:
        vertical = start_side in _VERTICAL_SIDES
    elif end_side is not None:
        vertical = end_side in _VERTICAL_SIDES
    else:
        vertical = abs(v - y) > abs(u - x)

    adj1 = round(adj * 100000)
    if not vertical:
        xm = round(x + (u - x) * adj)
        waypoints = (
            ((x, y), (xm, y), (xm, v), (u, v))
            if routing == "bent"
            else ((x, y), (xm, (y + v) // 2), (u, v))
        )
        return ConnectorGeometry(
            preset=preset,
            routing=routing,
            bounds=bounds,
            xfrm_bounds=bounds,
            flip_h=flip_h,
            flip_v=flip_v,
            rot=0,
            adj1=adj1,
            waypoints=waypoints,
        )

    bx, by, br, bb = bounds
    bw, bh = br - bx, bb - by
    ox = bx + (bw - bh) // 2
    oy = by + (bh - bw) // 2
    ym = round(y + (v - y) * adj)
    waypoints = (
        ((x, y), (x, ym), (u, ym), (u, v))
        if routing == "bent"
        else ((x, y), ((x + u) // 2, ym), (u, v))
    )
    return ConnectorGeometry(
        preset=preset,
        routing=routing,
        bounds=bounds,
        xfrm_bounds=(ox, oy, ox + bh, oy + bw),
        flip_h=int(v < y),
        flip_v=int(u >= x),
        rot=_ROT_90,
        adj1=adj1,
        waypoints=waypoints,
    )


def connect_points(
    start_preset: str,
    start_side: str,
    start_box,
    end_preset: str,
    end_side: str,
    end_box,
    routing: str = DEFAULT_ROUTING,
    *,
    adj: float = 0.5,
) -> tuple[int, int, ConnectorGeometry]:
    """Resolve both attachment sites and compute connector geometry in one step."""
    start_idx, start_pt = site(start_preset, start_side, start_box)
    end_idx, end_pt = site(end_preset, end_side, end_box)
    geom = connector_geometry(
        start_pt,
        end_pt,
        routing,
        start_side=start_side,
        end_side=end_side,
        adj=adj,
    )
    return start_idx, end_idx, geom
