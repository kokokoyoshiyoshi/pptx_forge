"""Read the live PowerPoint tree. Keep the package authoritative for opaque parts."""

import json
from collections import Counter
from hashlib import sha256
from xml.dom import minidom
from xml.etree import ElementTree as ET
from xml.parsers.expat import ExpatError

from .chart_edit import read_chart, text_content
from .data import column
from .drawing import TRACKING, require
from .package import CX, A, C, P
from .template import Template, _relationships, _rels_path

EMU = 36000
COMMENT_EIGHTH_PT_MM = 127 / 2880
IDENTITY = ((1.0, 0.0), (1.0, 0.0))
KINDS = {"sp", "pic", "cxnSp", "graphicFrame", "grpSp"}
_COMMENT_REL_SUFFIXES = ("/comments", "/comment", "/threadedComment")


def elements(node):
    return [n for n in node.childNodes if n.nodeType == n.ELEMENT_NODE] if node else []


def children(node, ns, tag):
    return [n for n in elements(node) if n.namespaceURI == ns and n.localName == tag]


def child(node, ns, tag):
    return next(iter(children(node, ns, tag)), None)


def attr(node, key):
    return node.getAttribute(key) if node else ""


def transform(node):
    if node.localName == "graphicFrame":
        return child(node, P, "xfrm")
    props = child(node, P, "grpSpPr" if node.localName == "grpSp" else "spPr")
    return child(props, A, "xfrm")


def bounds(xf, prefix=""):
    off = child(xf, A, prefix + "Off" if prefix else "off")
    ext = child(xf, A, prefix + "Ext" if prefix else "ext")
    if not off or not ext:
        return None
    return [(int(off.getAttribute(k)), int(ext.getAttribute("c" + k))) for k in "xy"]


def geometry(xf, axes):
    box = bounds(xf)
    if axes is None or not box or int(attr(xf, "rot") or 0):
        return None, None
    nested = bounds(xf, "ch")
    inner = []
    edges = []
    for i, ((scale, offset), (start, width)) in enumerate(zip(axes, box)):
        if attr(xf, ("flipH", "flipV")[i]) in ("true", "1"):
            start += width
            width = -width
        origin = offset + scale * start
        span = scale * width
        edges.append((origin, origin + span))
        if nested and nested[i][1] and span:
            factor = span / nested[i][1]
            inner.append((factor, origin - factor * nested[i][0]))
    return edges, tuple(inner) if len(inner) == 2 else None


def signature(node):
    """Compare explicit formatting independently of namespace prefixes."""
    if node.localName == "t" and node.namespaceURI == A:
        return None
    attrs = sorted(
        (a.namespaceURI or "", a.localName, a.value)
        for a in node.attributes.values()
        if a.namespaceURI != "http://www.w3.org/2000/xmlns/"
    )
    return (
        node.namespaceURI,
        node.localName,
        attrs,
        [
            signature(c)
            for c in elements(node)
            if not (c.localName == "xfrm" and c.namespaceURI in (P, A))
        ],
    )


def body_text(body):
    return "\n".join(
        "".join(
            "\n"
            if n.localName == "br"
            else "".join(text_content(txt) for txt in children(n, A, "t"))
            for n in elements(p)
        )
        for p in children(body, A, "p")
    )


def table_cells(node):
    tables = node.getElementsByTagNameNS(A, "tbl")
    if len(tables) != 1:
        return {}
    return {
        column(j) + str(i): cell
        for i, row in enumerate(children(tables[0], A, "tr"), 1)
        for j, cell in enumerate(children(row, A, "tc"), 1)
    }


def _rotated_connector_edges(xf, axes):
    """Compute slide-space start/end edges for 90-degree rotated connectors."""
    box = bounds(xf)
    if axes is None or not box or int(attr(xf, "rot") or 0) != 5400000:
        return None
    (ox, w), (oy, h) = box
    fh = attr(xf, "flipH") in ("true", "1")
    fv = attr(xf, "flipV") in ("true", "1")
    mx, my = ox + w / 2, oy + h / 2
    dx = h / 2 if fv else -h / 2
    dy = w / 2 if fh else -w / 2
    sx_local, sy_local = mx - dx, my + dy
    ex_local, ey_local = mx + dx, my - dy
    (scale_x, off_x), (scale_y, off_y) = axes
    return [
        (off_x + scale_x * sx_local, off_x + scale_x * ex_local),
        (off_y + scale_y * sy_local, off_y + scale_y * ey_local),
    ]


def describe(node, meta, axes):
    kind = node.localName
    tags = meta.getElementsByTagNameNS(TRACKING, "identity")
    tag = tags[0] if len(tags) == 1 else None
    record = {
        "id": attr(tag, "id") or None,
        "segment": attr(tag, "segment") or None,
        "role": attr(tag, "role") or None,
        "shape_id": attr(meta, "id"),
        "name": attr(meta, "name"),
        "type": kind,
    }
    if kind == "cxnSp":
        props = child(child(node, P, "nvCxnSpPr"), P, "cNvCxnSpPr")
        links = {}
        for end, element in (("start", "stCxn"), ("end", "endCxn")):
            ref = child(props, A, element)
            if ref is not None:
                links[end] = {"shape_id": attr(ref, "id"), "index": attr(ref, "idx")}
        if links:
            record["connections"] = links
    xf = transform(node)
    edges, inner = geometry(xf, axes)
    if edges is None and kind == "cxnSp":
        edges = _rotated_connector_edges(xf, axes)
    if edges:
        record["box_mm"] = [
            round(x / EMU, 7)
            for x in [*(min(e) for e in edges), *(abs(b - a) for a, b in edges)]
        ]
        if kind == "cxnSp":
            record["points_mm"] = [
                [round(x / EMU, 7) for x in pt] for pt in zip(*edges)
            ]
    else:
        record["geometry_unavailable"] = True
    if xf:
        record["orientation"] = [attr(xf, k) or "0" for k in ("rot", "flipH", "flipV")]
    body = child(node, P, "txBody")
    if body:
        record["text"] = body_text(body)
        record["font_pt"] = [
            int(r.getAttribute("sz")) / 100 if r.hasAttribute("sz") else None
            for r in body.getElementsByTagNameNS(A, "rPr")
        ]
    style = [
        signature(c)
        for c in elements(node)
        if c.namespaceURI == P
        and c.localName
        in ("spPr", "grpSpPr", "style", "txBody", "blipFill", "graphicFramePr")
    ]
    record["format_hash"] = sha256(repr(style).encode()).hexdigest()
    return record, inner


def key(obj):
    if obj["id"]:
        return ("forge", obj["id"], obj["segment"])
    return ("native", obj["shape_id"])


class Slide:
    def __init__(self, raw):
        try:
            self.doc = minidom.parseString(raw)
        except ExpatError as exc:
            raise ValueError(str(exc)) from exc
        tree = child(child(self.doc.documentElement, P, "cSld"), P, "spTree")
        require(tree, "スライドの図形ツリーがありません")
        self.items = []
        self.warnings = []

        def visit(group, parent, axes):
            for node in elements(group):
                if node.namespaceURI == P and node.localName in (
                    "nvGrpSpPr",
                    "grpSpPr",
                ):
                    continue
                if node.namespaceURI != P or node.localName not in KINDS:
                    self.warnings.append("保持のみ: " + node.nodeName)
                    continue
                meta = next(
                    (m for n in elements(node) for m in children(n, P, "cNvPr")), None
                )
                if not meta:
                    self.warnings.append("識別情報なし: " + node.nodeName)
                    continue
                obj, inner = describe(node, meta, axes)
                obj["parent"] = parent
                self.items.append((obj, node, axes))
                if node.localName == "grpSp":
                    visit(node, key(obj), inner)

        visit(tree, None, IDENTITY)
        counts = Counter(key(o) for o, _, _ in self.items)
        numbers = Counter(o["shape_id"] for o, _, _ in self.items)
        for obj, _, _ in self.items:
            if (
                counts[key(obj)] > 1
                or numbers[obj["shape_id"]] > 1
                or not obj["shape_id"]
            ):
                obj["conflict"] = True
                self.warnings.append("ID競合: " + obj["name"])
            elif not obj["id"]:
                self.warnings.append("追跡IDなし、対応要確認: " + obj["name"])


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _load_comment_authors(parts: dict[str, bytes]) -> dict[str, str]:
    authors: dict[str, str] = {}
    lookup = {name.casefold(): name for name in parts}
    for candidate in ("ppt/commentauthors.xml", "ppt/authors.xml"):
        part_name = lookup.get(candidate)
        if not part_name:
            continue
        try:
            root = ET.fromstring(parts[part_name])
        except ET.ParseError:
            continue
        for el in root.iter():
            if _local_name(el.tag) in ("cmAuthor", "author"):
                aid = el.get("id")
                name = el.get("name") or el.get("initials") or el.get("userId")
                if aid is not None and name:
                    authors[aid] = name
    return authors


def _parse_comment_part(raw: bytes, authors: dict[str, str]) -> list[dict]:
    root = ET.fromstring(raw)
    entries: list[dict] = []
    for el in root.iter():
        if _local_name(el.tag) != "cm":
            continue
        is_classic = el.tag.startswith(f"{{{P}}}")
        author_id = el.get("authorId")
        author = authors.get(author_id, author_id) if author_id is not None else None
        dt = el.get("dt") or el.get("created")
        idx = el.get("idx") or el.get("id")
        pos = None
        pos_mm = None
        text_chunks: list[str] = []
        for sub in el:
            sub_name = _local_name(sub.tag)
            if sub_name == "pos":
                raw_x, raw_y = sub.get("x"), sub.get("y")
                if raw_x is not None and raw_y is not None:
                    try:
                        ix, iy = int(raw_x), int(raw_y)
                    except ValueError:
                        pass
                    else:
                        pos = [ix, iy]
                        if is_classic:
                            pos_mm = [
                                round(ix * COMMENT_EIGHTH_PT_MM, 4),
                                round(iy * COMMENT_EIGHTH_PT_MM, 4),
                            ]
                        else:
                            pos_mm = [round(ix / EMU, 4), round(iy / EMU, 4)]
            elif sub_name == "text":
                text_chunks.append("".join(sub.itertext()))
            elif sub_name == "txBody":
                paras: list[str] = []
                for p_el in sub.findall(f"{{{A}}}p"):
                    run_parts: list[str] = []
                    for item in p_el:
                        iname = _local_name(item.tag)
                        if iname == "br":
                            run_parts.append("\n")
                        elif iname in ("r", "fld"):
                            for t_el in item.findall(f"{{{A}}}t"):
                                if t_el.text:
                                    run_parts.append(t_el.text)
                    paras.append("".join(run_parts))
                text_chunks.append("\n".join(paras))
        entries.append(
            {
                "author": author,
                "author_id": author_id,
                "date": dt,
                "index": idx,
                "text": "".join(text_chunks),
                "pos": pos,
                "pos_mm": pos_mm,
            }
        )
    return entries


def _slide_comments(deck, slide_path: str, authors: dict[str, str], warnings: list[str]) -> list[dict]:
    rel_path = _rels_path(slide_path)
    if rel_path not in deck.parts:
        return []
    try:
        rels = _relationships(deck.parts, slide_path)
    except (ET.ParseError, KeyError):
        return []
    comments: list[dict] = []
    for rel_type, target in rels.values():
        if not any(rel_type.endswith(suffix) for suffix in _COMMENT_REL_SUFFIXES):
            continue
        if target not in deck.parts:
            continue
        try:
            comments.extend(_parse_comment_part(deck.parts[target], authors))
        except ET.ParseError as exc:
            warnings.append(f"コメント読み込み失敗: {target} ({exc})")
    return comments


def inventory(deck) -> dict:
    authors = _load_comment_authors(deck.parts)
    pages = []
    for sid, path in zip(deck.ids, deck.slide_paths):
        slide = Slide(deck.parts[path])
        for obj, node, _ in slide.items:
            if obj["type"] != "graphicFrame":
                continue
            cells = table_cells(node)
            if cells:
                obj["table_cells"] = {
                    address: body_text(child(cell, A, "txBody"))
                    for address, cell in cells.items()
                }
            if any(node.getElementsByTagNameNS(ns, "chart") for ns in (C, CX)):
                try:
                    obj["chart_cells"] = read_chart(deck.parts, path, node).values
                except ValueError as exc:
                    slide.warnings.append(f"{obj['name']}: グラフは保持のみ ({exc})")
        comments = _slide_comments(deck, path, authors, slide.warnings)
        pages.append(
            {
                "slide_id": sid,
                "objects": [o for o, _, _ in slide.items],
                "comments": comments,
                "warnings": slide.warnings,
            }
        )
    return {
        "format": "pptx-forge-live-v1",
        "sha256": deck.digest,
        "size_mm": [s / EMU for s in deck.size],
        "slides": pages,
    }


def _comment_map(comments: list[dict]) -> dict[tuple, dict]:
    counts: Counter[tuple] = Counter()
    mapped: dict[tuple, dict] = {}
    for comment in comments:
        if comment.get("index") is not None:
            base: tuple = ("idx", comment.get("author_id"), comment.get("index"))
        else:
            pos = comment.get("pos")
            base = (
                "val",
                comment.get("author"),
                comment.get("date"),
                comment.get("text"),
                tuple(pos) if isinstance(pos, list) else None,
            )
        ordinal = counts[base]
        counts[base] += 1
        mapped[(base, ordinal)] = comment
    return mapped


def _added_object_details(obj: dict) -> dict:
    details: dict = {
        "name": obj["name"],
        "shape_id": obj["shape_id"],
        "type": obj["type"],
    }
    if obj.get("id") is not None:
        details["id"] = obj["id"]
    if obj.get("role") is not None:
        details["role"] = obj["role"]
    if "text" in obj:
        details["text"] = obj["text"]
    if "box_mm" in obj:
        details["box_mm"] = obj["box_mm"]
    return details


def diff(before, after):
    changes = []
    old = {p["slide_id"]: p for p in before["slides"]}
    new = {p["slide_id"]: p for p in after["slides"]}
    if list(old) != list(new):
        changes.append(
            {"field": "slide_order", "before": list(old), "after": list(new)}
        )
    for sid in sorted(old.keys() & new.keys()):
        left, right = [d[sid]["objects"] for d in (old, new)]
        blocked = {key(o) for o in left + right if o.get("conflict")}
        a, b = [
            {key(o): o for o in objs if key(o) not in blocked} for objs in (left, right)
        ]
        for k in dict.fromkeys([*a, *b, *sorted(blocked, key=str)]):
            entry = {"slide_id": sid, "key": k}
            if k in blocked:
                changes.append(dict(entry, field="conflict"))
            elif k not in a:
                changes.append(
                    dict(entry, field="added", **_added_object_details(b[k]))
                )
            elif k not in b:
                changes.append(dict(entry, field="removed", name=a[k]["name"]))
            else:
                delta = {
                    f: [a[k].get(f), b[k].get(f)]
                    for f in sorted(a[k].keys() | b[k].keys())
                    if a[k].get(f) != b[k].get(f)
                }
                if delta:
                    changes.append(dict(entry, field="changed", changes=delta))
        if [k for k in a if k in b] != [k for k in b if k in a]:
            changes.append({"slide_id": sid, "field": "object_order"})
        old_comments = old[sid].get("comments", [])
        new_comments = new[sid].get("comments", [])
        if old_comments != new_comments:
            ca, cb = _comment_map(old_comments), _comment_map(new_comments)
            for ck in dict.fromkeys([*ca, *cb]):
                if ck not in ca:
                    changes.append(
                        {"slide_id": sid, "field": "comment_added", "comment": cb[ck]}
                    )
                elif ck not in cb:
                    changes.append(
                        {"slide_id": sid, "field": "comment_removed", "comment": ca[ck]}
                    )
                elif ca[ck] != cb[ck]:
                    changes.append(
                        {
                            "slide_id": sid,
                            "field": "comment_changed",
                            "before": ca[ck],
                            "after": cb[ck],
                        }
                    )
    for sid in sorted(new.keys() - old.keys()):
        for comment in new[sid].get("comments", []):
            changes.append(
                {"slide_id": sid, "field": "comment_added", "comment": comment}
            )
    for sid in sorted(old.keys() - new.keys()):
        for comment in old[sid].get("comments", []):
            changes.append(
                {"slide_id": sid, "field": "comment_removed", "comment": comment}
            )
    return changes


def _added_objects_summary(before: dict, after: dict) -> list[dict]:
    old = {p["slide_id"]: p for p in before["slides"]}
    summary: list[dict] = []
    for page_num, page in enumerate(after["slides"], 1):
        sid = page["slide_id"]
        if sid not in old:
            for obj in page["objects"]:
                summary.append(
                    {"slide": page_num, "slide_id": sid, **_added_object_details(obj)}
                )
            continue
        prior_objs = old[sid]["objects"]
        blocked = {key(o) for o in prior_objs + page["objects"] if o.get("conflict")}
        prior_keys = {key(o) for o in prior_objs if key(o) not in blocked}
        for obj in page["objects"]:
            k = key(obj)
            if k not in blocked and k not in prior_keys:
                summary.append(
                    {"slide": page_num, "slide_id": sid, **_added_object_details(obj)}
                )
    return summary


def save_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("x", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)


def sync(source, output, previous=None):
    deck = Template(source)
    state = inventory(deck)
    if previous:
        prior = Template(previous)
        before = inventory(prior)
        state["changed_parts"] = sorted(
            name
            for name in deck.parts.keys() | prior.parts.keys()
            if deck.parts.get(name) != prior.parts.get(name)
        )
        state["previous_sha256"] = before["sha256"]
        state["changes"] = diff(before, state)
        state["added_objects"] = _added_objects_summary(before, state)
    save_json(output, state)
    return {
        "snapshot": str(output),
        "changes": len(state.get("changes", [])),
        "comments": sum(len(page["comments"]) for page in state["slides"]),
        "warnings": [w for page in state["slides"] for w in page["warnings"]],
    }
