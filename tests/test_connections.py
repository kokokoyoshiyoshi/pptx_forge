import json
from pathlib import Path

import pytest

from pptx_forge import build, validate
from pptx_forge.connections import (
    DEFAULT_ROUTING,
    ROUTINGS,
    connect_points,
    connector_geometry,
    line_geometry,
    routing_preset,
    site,
)
from pptx_forge.office import slide_parts
from pptx_forge.package import NS
from pptx_forge.patch import patch
from pptx_forge.sync import inventory, sync
from pptx_forge.template import Template

EX = Path(__file__).resolve().parents[1] / "examples"


def sample():
    return json.loads((EX / "connectors.json").read_text(encoding="utf8"))


def state(deck):
    return {o["id"]: o for o in inventory(Template(deck))["slides"][0]["objects"]}


def test_forward_refs_order_and_patch(tmp_path):
    deck = build(sample(), tmp_path / "source.pptx")
    root = slide_parts(deck)[0]
    assert len(root.findall(".//a:prstGeom[@prst='straightConnector1']", NS)) == 2
    items = state(deck)
    assert list(items) == [
        "flow",
        "title",
        "rule",
        "to-test",
        "to-report",
        "prep",
        "test",
        "report",
        "note",
    ]
    assert items["to-test"]["connections"] == {
        "start": {"shape_id": items["prep"]["shape_id"], "index": "3"},
        "end": {"shape_id": items["test"]["shape_id"], "index": "2"},
    }
    assert items["to-report"]["connections"]["start"]["index"] == "6"
    live = tmp_path / "live.json"
    sync(deck, live)
    out = tmp_path / "out.pptx"
    report = patch(deck, live, EX / "move-test.json", out)
    assert len(report["changes"]) == 3
    moved = state(out)
    assert moved["to-test"]["points_mm"] == [[97, 86], [131, 110]]
    assert moved["to-report"]["points_mm"] == [[207, 110], [241, 86]]
    assert moved["to-test"]["connections"] == items["to-test"]["connections"]


@pytest.mark.parametrize(
    ("shape", "side", "index"),
    [
        ("cylinder", "top", "1"),
        ("diamond", "bottom", "2"),
        ("ellipse", "bottom", "4"),
        ("hexagon", "right", "0"),
        ("hexagon", "bottom_right", "1"),
        ("hexagon", "bottom_left", "2"),
        ("hexagon", "left", "3"),
        ("hexagon", "top_left", "4"),
        ("hexagon", "top_right", "5"),
        ("parallelogram", "top", "0"),
        ("parallelogram", "right", "2"),
        ("parallelogram", "bottom", "4"),
        ("parallelogram", "left", "5"),
        ("triangle", "top", "0"),
        ("triangle", "left", "1"),
        ("triangle", "bottom_left", "2"),
        ("triangle", "bottom", "3"),
        ("triangle", "bottom_right", "4"),
        ("triangle", "right", "5"),
        ("textbox", "left", "1"),
    ],
)
def test_sites(tmp_path, shape, side, index):
    spec = sample()
    items = spec["slides"][0]["objects"][0]["children"]
    items[4]["type"] = shape
    items[2]["connect"][0]["side"] = side
    spec["slides"][0]["objects"] = items
    obj = state(build(spec, tmp_path / "test.pptx"))["to-test"]
    assert obj["connections"]["start"]["index"] == index


@pytest.mark.parametrize(
    "bad", ["missing", "cross", "mixed", "self", "side", "count", "unsupported", "zero"]
)
def test_invalid(bad):
    spec = sample()
    items = spec["slides"][0]["objects"][0]["children"]
    link = items[2]
    refs = link["connect"]
    if bad == "missing":
        refs[0]["id"] = "none"
    elif bad == "cross":
        spec["slides"][0]["objects"].append(items.pop(4))
    elif bad == "mixed":
        link["points"] = [[1, 1], [2, 2]]
    elif bad == "self":
        refs[0]["id"] = "test"
    elif bad == "side":
        refs[1]["side"] = "center"
    elif bad == "count":
        refs.pop()
    elif bad == "unsupported":
        items[4]["type"] = "star"
    else:
        items[4]["box"][0] = 55
    with pytest.raises(ValueError):
        validate(spec)


@pytest.mark.parametrize(
    "edit", [{"move_mm": [2, 2]}, {"points_mm": [[5, 5], [10, 10]]}]
)
def test_no_detach(tmp_path, edit):
    deck = build(sample(), tmp_path / "source.pptx")
    live = tmp_path / "live.json"
    sync(deck, live)
    changes = tmp_path / "changes.json"
    changes.write_text(
        json.dumps([{"slide": 1, "id": "to-test", **edit}]), encoding="utf8"
    )
    output = tmp_path / "out.pptx"
    with pytest.raises(ValueError, match="接着"):
        patch(deck, live, changes, output)
    assert not output.exists()


def test_plain(tmp_path):
    spec = json.loads((EX / "flow.json").read_text(encoding="utf8"))
    root = slide_parts(build(spec, tmp_path / "flow.pptx"))[0]
    assert root.findall(".//p:cxnSp", NS)
    assert not root.findall(".//a:stCxn", NS)
    assert not root.findall(".//a:endCxn", NS)


def test_site_coordinates():
    box = (100, 200, 300, 320)  # w=200, h=120, ss=120
    assert site("hexagon", "top_left", box) == (4, (130, 200))
    assert site("hexagon", "top_right", box) == (5, (270, 200))
    assert site("hexagon", "bottom_left", box) == (2, (130, 320))
    assert site("hexagon", "bottom_right", box) == (1, (270, 320))
    assert site("parallelogram", "top", box) == (0, (200, 200))
    assert site("parallelogram", "right", box) == (2, (285, 260))
    assert site("parallelogram", "bottom", box) == (4, (200, 320))
    assert site("parallelogram", "left", box) == (5, (115, 260))
    assert site("triangle", "top", box) == (0, (200, 200))
    assert site("triangle", "left", box) == (1, (150, 260))
    assert site("triangle", "bottom_left", box) == (2, (100, 320))
    assert site("triangle", "bottom", box) == (3, (200, 320))
    assert site("triangle", "bottom_right", box) == (4, (300, 320))
    assert site("triangle", "right", box) == (5, (250, 260))
    with pytest.raises(ValueError):
        site("hexagon", "top", box)
    with pytest.raises(ValueError):
        site("hexagon", "bottom", box)


def test_patch_extended_shapes(tmp_path):
    spec = {
        "version": 1,
        "unit": "mm",
        "slides": [
            {
                "objects": [
                    {
                        "type": "parallelogram",
                        "id": "a",
                        "box": [20, 60, 60, 40],
                        "text": "入力",
                    },
                    {
                        "type": "triangle",
                        "id": "b",
                        "box": [120, 60, 60, 40],
                        "text": "判定",
                    },
                    {
                        "type": "hexagon",
                        "id": "c",
                        "box": [220, 60, 60, 40],
                        "text": "完了",
                    },
                    {
                        "type": "route",
                        "id": "ab",
                        "connect": [
                            {"id": "a", "side": "right"},
                            {"id": "b", "side": "left"},
                        ],
                        "end": "triangle",
                    },
                    {
                        "type": "route",
                        "id": "bc",
                        "connect": [
                            {"id": "b", "side": "right"},
                            {"id": "c", "side": "top_left"},
                        ],
                        "end": "triangle",
                    },
                ]
            }
        ],
    }
    deck = build(spec, tmp_path / "ext.pptx")
    live = tmp_path / "live.json"
    sync(deck, live)
    changes = tmp_path / "move.json"
    changes.write_text(
        json.dumps([{"slide": 1, "id": "b", "move_mm": [0, 20]}]), encoding="utf8"
    )
    out = tmp_path / "ext-moved.pptx"
    report = patch(deck, live, changes, out)
    assert len(report["changes"]) == 3
    moved = state(out)
    assert moved["ab"]["points_mm"] == [[75.0, 80.0], [135.0, 100.0]]
    assert moved["bc"]["points_mm"] == [[165.0, 100.0], [230.0, 60.0]]


def test_routing_preset():
    assert DEFAULT_ROUTING == "straight"
    assert ROUTINGS == {
        "straight": "straightConnector1",
        "bent": "bentConnector3",
        "curved": "curvedConnector3",
    }
    assert routing_preset() == "straightConnector1"
    assert routing_preset("straight") == "straightConnector1"
    assert routing_preset("bent") == "bentConnector3"
    assert routing_preset("curved") == "curvedConnector3"
    for bad in ("elbow", "", "line", None, 123):
        with pytest.raises(ValueError):
            routing_preset(bad)  # type: ignore[arg-type]


def _apply_xfrm(geom, lx, ly):
    ox, oy, rx, by = geom.xfrm_bounds
    w, h = rx - ox, by - oy
    mx, my = ox + w / 2, oy + h / 2
    dx, dy = lx - w / 2, ly - h / 2
    if geom.flip_h:
        dx = -dx
    if geom.flip_v:
        dy = -dy
    if geom.rot == 5400000:
        dx, dy = -dy, dx
    return mx + dx, my + dy


@pytest.mark.parametrize("routing", ["straight", "bent", "curved"])
@pytest.mark.parametrize(
    ("first", "last"),
    [
        ((100, 200), (500, 600)),
        ((500, 200), (100, 600)),
        ((100, 600), (500, 200)),
        ((500, 600), (100, 200)),
        ((100, 200), (500, 200)),
        ((100, 200), (100, 600)),
    ],
)
@pytest.mark.parametrize("start_side", ["right", "bottom"])
def test_connector_geometry_transforms(routing, first, last, start_side):
    geom = connector_geometry(first, last, routing, start_side=start_side, adj=0.3)
    assert geom.preset == ROUTINGS[routing]
    assert geom.bounds == line_geometry(first, last)[0]
    ox, oy, rx, by = geom.xfrm_bounds
    w, h = rx - ox, by - oy
    sx, sy = _apply_xfrm(geom, 0, 0)
    ex, ey = _apply_xfrm(geom, w, h)
    assert abs(sx - first[0]) <= 1.0 and abs(sy - first[1]) <= 1.0
    assert abs(ex - last[0]) <= 1.0 and abs(ey - last[1]) <= 1.0
    if routing == "straight":
        assert geom.rot == 0 and geom.adj1 is None
        assert geom.waypoints == (first, last)
    else:
        assert geom.adj1 == 30000
        assert geom.rot == (5400000 if start_side == "bottom" else 0)
        if routing == "bent":
            assert len(geom.waypoints) == 4
            m1x, m1y = _apply_xfrm(geom, w * 0.3, 0)
            assert abs(m1x - geom.waypoints[1][0]) <= 1.0
            assert abs(m1y - geom.waypoints[1][1]) <= 1.0
        else:
            assert len(geom.waypoints) == 3


def test_connect_points_and_inferred_orientation():
    s_idx, e_idx, geom = connect_points(
        "rect",
        "right",
        (0, 0, 100, 80),
        "parallelogram",
        "left",
        (300, 120, 420, 200),
        routing="bent",
    )
    assert (s_idx, e_idx) == (3, 5)
    assert geom.preset == "bentConnector3"
    assert geom.rot == 0
    assert geom.waypoints == ((100, 40), (205, 40), (205, 160), (310, 160))

    inferred_v = connector_geometry((100, 100), (160, 400), "curved")
    assert inferred_v.rot == 5400000
    inferred_h = connector_geometry((100, 100), (400, 160), "curved")
    assert inferred_h.rot == 0


@pytest.mark.parametrize(
    "kwargs",
    [
        {"first": (10, 10), "last": (10, 10), "routing": "bent"},
        {"first": (10, 10), "last": (50, 50), "routing": "unknown"},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "start_side": "center"},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "end_side": "diagonal"},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "adj": -0.1},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "adj": 1.5},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "adj": True},
        {"first": (10, 10), "last": (50, 50), "routing": "bent", "adj": float("nan")},
    ],
)
def test_connector_geometry_invalid(kwargs):
    with pytest.raises(ValueError):
        connector_geometry(**kwargs)


def _routing_spec(route_obj):
    return {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {"id": "a", "type": "rect", "box": [20, 30, 40, 20], "text": "A"},
                    {"id": "b", "type": "rect", "box": [110, 90, 40, 20], "text": "B"},
                    route_obj,
                ]
            }
        ],
    }


def test_route_build_xml_routing_variants(tmp_path):
    bent_deck = build(
        _routing_spec(
            {
                "id": "r-bent",
                "type": "route",
                "connect": [
                    {"id": "a", "side": "right"},
                    {"id": "b", "side": "left"},
                ],
                "routing": "bent",
                "end": "triangle",
            }
        ),
        tmp_path / "bent.pptx",
    )
    bent_root = slide_parts(bent_deck)[0]
    bent_cxn = bent_root.find(".//p:cxnSp", NS)
    assert bent_cxn is not None
    bent_geom = bent_cxn.find(".//a:prstGeom", NS)
    assert bent_geom is not None and bent_geom.attrib["prst"] == "bentConnector3"
    bent_adj = bent_geom.find("./a:avLst/a:gd[@name='adj1']", NS)
    assert bent_adj is not None
    bent_xfrm = bent_cxn.find("./p:spPr/a:xfrm", NS)
    assert bent_xfrm is not None and "rot" not in bent_xfrm.attrib

    curved_deck = build(
        _routing_spec(
            {
                "id": "r-curved",
                "type": "route",
                "connect": [
                    {"id": "a", "side": "bottom"},
                    {"id": "b", "side": "top"},
                ],
                "routing": "curved",
                "end": "triangle",
            }
        ),
        tmp_path / "curved.pptx",
    )
    curved_root = slide_parts(curved_deck)[0]
    curved_cxn = curved_root.find(".//p:cxnSp", NS)
    assert curved_cxn is not None
    curved_geom = curved_cxn.find(".//a:prstGeom", NS)
    assert curved_geom is not None and curved_geom.attrib["prst"] == "curvedConnector3"
    curved_xfrm = curved_cxn.find("./p:spPr/a:xfrm", NS)
    assert curved_xfrm is not None and curved_xfrm.attrib.get("rot") == "5400000"

    default_deck = build(
        _routing_spec(
            {
                "id": "r-default",
                "type": "route",
                "connect": [
                    {"id": "a", "side": "right"},
                    {"id": "b", "side": "left"},
                ],
                "end": "triangle",
            }
        ),
        tmp_path / "default.pptx",
    )
    default_root = slide_parts(default_deck)[0]
    default_cxn = default_root.find(".//p:cxnSp", NS)
    assert default_cxn is not None
    default_geom = default_cxn.find(".//a:prstGeom", NS)
    assert (
        default_geom is not None and default_geom.attrib["prst"] == "straightConnector1"
    )
    default_xfrm = default_cxn.find("./p:spPr/a:xfrm", NS)
    assert default_xfrm is not None and "rot" not in default_xfrm.attrib

    with pytest.raises(ValueError, match="routing"):
        validate(
            _routing_spec(
                {
                    "id": "r-points",
                    "type": "route",
                    "points": [[20, 30], [60, 80]],
                    "routing": "bent",
                }
            )
        )
