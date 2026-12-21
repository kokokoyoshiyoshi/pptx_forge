"""Conservative, opt-in observations from two explicitly supplied presentations."""

from hashlib import sha256
from xml.etree import ElementTree as ET

from .drawing import ROLES, TRACKING
from .office import slide_parts
from .package import NS
from .preferences import propose


def uniform(nodes, path, attr):
    values = set()
    for node in nodes:
        element = node if not path else node.find(path, NS)
        values.add(element.get(attr) if element is not None else None)
    return values.pop() if len(values) == 1 else None


def styles(shape):
    runs = shape.findall("p:txBody/a:p/a:r", NS)
    props = [r.find("a:rPr", NS) for r in runs]
    if not runs or any(prop is None for prop in props):
        return {}
    result = {}
    size = uniform(props, None, "sz")
    if size and size.isdecimal() and 100 <= int(size) <= 400000:
        result["font_pt"] = int(size) / 100
    font = uniform(props, "a:latin", "typeface")
    if font and font == uniform(props, "a:ea", "typeface") and not font.startswith("+"):
        result["font"] = font
    bold = uniform(props, None, "b")
    if bold in ("0", "1", "true", "false"):
        result["bold"] = bold in ("1", "true")
    for field, nodes in (("color", props), ("fill", shape.findall("p:spPr", NS))):
        rgb = uniform(nodes, "a:solidFill/a:srgbClr", "val")
        if rgb:
            result[field] = rgb.upper()
    return result


def index(slides):
    records = {}
    skipped = 0
    for page, slide in enumerate(slides, 1):
        for shape in slide.findall(".//p:sp", NS):
            tag = shape.find(
                f"p:nvSpPr/p:cNvPr/a:extLst/a:ext/{{{TRACKING}}}identity", NS
            )
            text = tuple(
                "".join(t.text or "" for t in p.findall("a:r/a:t", NS))
                for p in shape.findall("p:txBody/a:p", NS)
            )
            if not any(text):
                continue
            if tag is None or not tag.get("id") or tag.get("role") not in ROLES:
                skipped += 1
                continue
            key = (page, tag.get("id"))
            if key in records:
                records[key] = None
            else:
                records[key] = (tag.get("role"), text, styles(shape))
    return records, skipped


def infer(profile, before, after):
    left = slide_parts(before)
    right = slide_parts(after)
    if len(left) != len(right):
        raise ValueError("ページ数が異なるため推定を保留します")
    old, missing_old = index(left)
    new, missing_new = index(right)
    # Document fingerprints and per-object hashes avoid retaining slide text and file paths.
    fingerprint_pair = sha256()
    for slide in left + right:
        fingerprint_pair.update(ET.tostring(slide))
    digest = fingerprint_pair.hexdigest()[:16]
    pending = {}
    ignored = 0
    for key in sorted(old.keys() | new.keys()):
        source = old.get(key)
        target = new.get(key)
        if not source or not target or source[:2] != target[:2]:
            ignored += 1
            continue
        role, _, earlier = source
        later = target[2]
        for field in sorted(earlier.keys() & later.keys()):
            if earlier[field] == later[field]:
                continue
            name = role + "." + field
            fingerprint = sha256(key[1].encode()).hexdigest()[:10]
            evidence = f"PPTX {digest} / slide {key[0]} / {fingerprint} / {earlier[field]} → {later[field]}"
            for proposal in propose(profile, {name: later[field]}, evidence):
                pending[proposal["id"]] = proposal
    return {
        "candidates": list(pending.values()),
        "unmatched_or_changed": ignored,
        "untracked_before": missing_old,
        "untracked_after": missing_new,
    }
