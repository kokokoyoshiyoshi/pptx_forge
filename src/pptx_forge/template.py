"""Inspect, extend and rearrange slides in an existing PPTX package."""

import posixpath
import re
from contextlib import suppress
from copy import deepcopy
from dataclasses import dataclass
from hashlib import sha256
from math import cos, radians, sin
from pathlib import Path
from urllib.parse import unquote
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from .package import NS, OPC, P, R, add, opc_xml, tree
from .package import notes_master as build_notes_master
from .package import theme as build_theme

PRESENTATION = "ppt/presentation.xml"
RELATIONS = "ppt/_rels/presentation.xml.rels"
TYPES = "[Content_Types].xml"
RID = f"{{{R}}}id"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
EMBED = f"{{{R}}}embed"
SVG_BLIP = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
_COMMENT_REL_SUFFIXES = (
    "/comments",
    "/comment",
    "/threadedComment",
    "/commentAuthors",
    "/authors",
)


def _rels_path(source):
    directory, filename = posixpath.split(source)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _relationships(parts, source):
    directory = posixpath.dirname(source)
    path = _rels_path(source)
    result = {}
    for rel in ET.fromstring(parts[path]):
        if rel.get("TargetMode") == "External":
            continue
        target = posixpath.normpath(
            posixpath.join(directory, rel.attrib["Target"])
        ).lstrip("/")
        result[rel.attrib["Id"]] = (rel.attrib["Type"], target)
    return result


def _linked(rels, ref, kind):
    rel_type, path = rels[ref.attrib[RID]]
    if rel_type != R + "/" + kind:
        raise ValueError(f"不正な参照: {kind}")
    return path


def _geometry(shape):
    off = shape.find("p:spPr/a:xfrm/a:off", NS)
    ext = shape.find("p:spPr/a:xfrm/a:ext", NS)
    if off is None or ext is None:
        return None
    return [
        int(off.attrib["x"]),
        int(off.attrib["y"]),
        int(ext.attrib["cx"]),
        int(ext.attrib["cy"]),
    ]


def _slots(layout, master):
    inherited = {}
    for shape in master.findall("p:cSld/p:spTree/p:sp", NS):
        ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None:
            inherited[ph.get("type", "obj")] = _geometry(shape)
    slots = []
    for shape in layout.findall("p:cSld/p:spTree/p:sp", NS):
        ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        kind = ph.get("type", "obj")
        parent = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}.get(
            kind, kind
        )
        bounds = _geometry(shape) or inherited.get(parent)
        slots.append(
            {"index": int(ph.get("idx", "0")), "type": kind, "box_emu": bounds}
        )
    return slots


def _scheme(parts, rels):
    colors = {}
    fonts = {}
    for kind, path in rels.values():
        if kind != R + "/theme":
            continue
        root = ET.fromstring(parts[path])
        for group in ("majorFont", "minorFont"):
            face = root.find("a:themeElements/a:fontScheme/a:" + group, NS)
            if face is not None:
                for tag, lang in [
                    ("a:latin", "latin"),
                    ("a:ea", "east_asian"),
                    ("a:font[@script='Jpan']", "japanese"),
                ]:
                    entry = face.find(tag, NS)
                    if entry is not None and entry.get("typeface"):
                        fonts[f"{group}.{lang}"] = entry.get("typeface")
        for entry in root.findall("a:themeElements/a:clrScheme/*", NS):
            if len(entry):
                value = entry[0].get("lastClr", entry[0].get("val", ""))
                if re.fullmatch("[0-9A-Fa-f]{6}", value):
                    colors[entry.tag.split("}")[-1]] = value
    return colors, fonts


def _image_transform(xfrm, group):
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    x, y = (int(off.attrib[axis]) for axis in "xy")
    width, height = (int(ext.attrib["c" + axis]) for axis in "xy")
    center = complex(x + width / 2, y + height / 2)
    angle = radians(int(xfrm.get("rot", "0")) / 60000)
    rotation = complex(cos(angle), sin(angle))
    flip_x = -1 if xfrm.get("flipH") in ("1", "true") else 1
    flip_y = -1 if xfrm.get("flipV") in ("1", "true") else 1
    origin = 0j
    scale_x, scale_y = width, height
    if group:
        child_off = xfrm.find("a:chOff", NS)
        child_ext = xfrm.find("a:chExt", NS)
        if child_off is None or child_ext is None:
            return None
        child_width, child_height = (int(child_ext.attrib["c" + axis]) for axis in "xy")
        if not child_width or not child_height:
            return None
        origin = complex(int(child_off.attrib["x"]), int(child_off.attrib["y"]))
        scale_x, scale_y = width / child_width, height / child_height

    def map_point(point):
        delta = point - origin
        local = complex(
            flip_x * (delta.real * scale_x - width / 2),
            flip_y * (delta.imag * scale_y - height / 2),
        )
        return center + local * rotation

    return map_point


def _master_images(master, rels, parts, size):
    images: list[dict] = []

    def image_part(blip):
        if blip is not None:
            kind, path = rels.get(blip.get(EMBED), ("", ""))
            if kind == R + "/image" and path in parts:
                return path
        return None

    def add_image(blip, kind, meta, corners):
        part = image_part(blip)
        svg_part = image_part(blip.find(".//" + SVG_BLIP))
        if part is None and svg_part is None:
            return
        box = None
        if corners is not None:
            xs = [point.real for point in corners]
            ys = [point.imag for point in corners]
            box = [
                round(value / 36000, 4)
                for value in (min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys))
            ]
        images.append(
            {
                "kind": kind,
                "shape_id": meta.get("id") if meta is not None else None,
                "name": meta.get("name") if meta is not None else None,
                "part": part,
                "svg_part": svg_part,
                "box_mm": box,
            }
        )

    def visit(tree, transforms):
        for node in tree:
            if node.tag == f"{{{P}}}grpSp":
                transform = _image_transform(node.find("p:grpSpPr/a:xfrm", NS), True)
                nested = (
                    (transform, *transforms)
                    if transforms is not None and transform is not None
                    else None
                )
                visit(node, nested)
                continue
            picture = node.tag == f"{{{P}}}pic"
            fill = "p:blipFill" if picture else "p:spPr/a:blipFill"
            blip = node.find(fill + "/a:blip", NS)
            if blip is None:
                continue
            transform = _image_transform(node.find("p:spPr/a:xfrm", NS), False)
            corners = None
            if transform is not None and transforms is not None:
                corners = [transform(point) for point in (0j, 1, 1 + 1j, 1j)]
                for parent in transforms:
                    corners = [parent(point) for point in corners]
            meta_path = "p:nvPicPr/p:cNvPr" if picture else "./*/p:cNvPr"
            add_image(
                blip,
                "picture" if picture else "shape_fill",
                node.find(meta_path, NS),
                corners,
            )

    background = master.find("p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
    if background is not None:
        width, height = size
        add_image(background, "background", None, [0j, complex(width, height)])
    tree = master.find("p:cSld/p:spTree", NS)
    if tree is not None:
        visit(tree, ())
    return images


@dataclass
class Layout:
    index: int
    path: str
    master: str
    name: str
    kind: str
    slots: list
    colors: dict
    fonts: dict

    def bounds(self, index):
        matches = [s for s in self.slots if s["index"] == index]
        if type(index) != int or len(matches) != 1 or not matches[0]["box_emu"]:
            raise ValueError(f"配置枠を一意に特定できません: {index}")
        if matches[0]["type"] in ("dt", "ftr", "sldNum", "hdr"):
            raise ValueError("日付・ページ番号・ヘッダー・フッターは配置先にできません")
        return matches[0]["box_emu"]


class Template:
    def __init__(self, path):
        self.path = Path(path)
        if self.path.suffix.lower() != ".pptx":
            raise ValueError("テンプレートは .pptx を指定してください")
        try:
            with self.path.open("rb") as fp, ZipFile(fp) as z:
                fp.seek(0)
                digest = sha256()
                for chunk in iter(lambda: fp.read(1024 * 1024), b""):
                    digest.update(chunk)
                self.digest = digest.hexdigest()
                self.parts = {n: z.read(n) for n in z.namelist()}
                if len({n.casefold() for n in self.parts}) != len(z.namelist()):
                    raise ValueError("重複した部品名があります")
            self._inspect()
        except (BadZipFile, ET.ParseError, KeyError, RuntimeError) as exc:
            raise ValueError(f"テンプレートの読み込み失敗: {exc}") from exc

    def _inspect(self):
        if any(n.lower().startswith("_xmlsignatures/") for n in self.parts):
            raise ValueError("署名付きテンプレートは未対応です")
        types = ET.fromstring(self.parts[TYPES])
        if not any(
            e.get("PartName") == "/" + PRESENTATION
            and e.get("ContentType")
            == "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
            for e in types
        ):
            raise ValueError("標準のPPTXテンプレートが必要です")
        deck = ET.fromstring(self.parts[PRESENTATION])
        size = deck.find("p:sldSz", NS)
        if size is None:
            raise ValueError("スライド寸法がありません")
        self.size = (int(size.attrib["cx"]), int(size.attrib["cy"]))
        refs = _relationships(self.parts, PRESENTATION)
        slides = deck.findall("p:sldIdLst/p:sldId", NS)
        self.ids = [int(s.attrib["id"]) for s in slides]
        self.slide_paths = [_linked(refs, s, "slide") for s in slides]
        for path in self.slide_paths:
            if path not in self.parts:
                raise ValueError("既存スライドの参照先がありません")
        if len(set(self.ids)) != len(self.ids):
            raise ValueError("既存のスライドIDが重複しています")
        self.layouts = []
        self.masters = {}
        for mid in deck.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            master_path = _linked(refs, mid, "slideMaster")
            master = ET.fromstring(self.parts[master_path])
            rels = _relationships(self.parts, master_path)
            self.masters[master_path] = (master, rels)
            scheme, fonts = _scheme(self.parts, rels)
            for lid in master.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                target = _linked(rels, lid, "slideLayout")
                layout = ET.fromstring(self.parts[target])
                canvas = layout.find("p:cSld", NS)
                if canvas is None:
                    raise ValueError("レイアウトに cSld がありません")
                self.layouts.append(
                    Layout(
                        len(self.layouts) + 1,
                        target,
                        master_path,
                        canvas.get("name") or layout.get("matchingName") or target,
                        layout.get("type", "cust"),
                        _slots(layout, master),
                        scheme,
                        fonts,
                    )
                )
        if not self.layouts:
            raise ValueError("利用できるレイアウトがありません")

    def describe(self, *, extract_images=None):
        masters: list[dict] = [
            {
                "path": path,
                "images": _master_images(master, rels, self.parts, self.size),
            }
            for path, (master, rels) in self.masters.items()
        ]
        report = {
            "existing_slides": len(self.ids),
            "sha256": self.digest,
            "size_mm": [round(x / 36000, 4) for x in self.size],
            "masters": masters,
            "layouts": [
                {
                    **vars(layout),
                    "slots": [
                        {
                            "index": s["index"],
                            "type": s["type"],
                            "box_mm": [round(x / 36000, 4) for x in s["box_emu"]]
                            if s["box_emu"]
                            else None,
                        }
                        for s in layout.slots
                    ],
                }
                for layout in self.layouts
            ],
        }
        if extract_images is not None:
            parts = dict.fromkeys(
                part
                for master in masters
                for image in master["images"]
                for part in (image["part"], image["svg_part"])
                if part is not None
            )
            report["image_files"] = self._write_images(Path(extract_images), parts)
        return report

    def _write_images(self, directory, parts):
        files = {}
        directory.mkdir(parents=True, exist_ok=False)
        written = []
        try:
            for index, part in enumerate(parts, 1):
                suffix = posixpath.splitext(part)[1].lower()
                if not re.fullmatch(r"\.[a-z0-9]{1,12}", suffix):
                    suffix = ".bin"
                destination = directory / f"image-{index:03d}{suffix}"
                with destination.open("xb") as image:
                    written.append(destination)
                    image.write(self.parts[part])
                files[part] = destination.name
        except (OSError, KeyboardInterrupt):
            for destination in written:
                with suppress(OSError):
                    destination.unlink()
            with suppress(OSError):
                directory.rmdir()
            raise
        return files

    def choose(self, selector):
        if selector is None:
            options = (
                [x for x in self.layouts if x.kind == "blank"]
                if len(self.layouts) > 1
                else self.layouts
            )
        elif type(selector) == int:
            options = [x for x in self.layouts if x.index == selector]
        else:
            options = [x for x in self.layouts if x.name == selector]
        if len(options) != 1:
            raise ValueError(
                f"レイアウトを一意に特定できません: {selector}。layouts で番号を確認してください"
            )
        return options[0]

    def without_slides(self) -> "Template":
        """Return an in-memory clone keeping masters/layouts/theme without existing slides."""
        dom = minidom.parseString(self.parts[PRESENTATION])
        root = dom.documentElement
        if root is None:
            raise ValueError("プレゼンテーションのルートがありません")
        for sld_list in list(root.getElementsByTagNameNS(P, "sldIdLst")):
            for child_node in list(sld_list.childNodes):
                sld_list.removeChild(child_node)
        for cust_show in list(root.getElementsByTagNameNS(P, "custShowLst")):
            if cust_show.parentNode is not None:
                cust_show.parentNode.removeChild(cust_show)
        for sec_list in list(root.getElementsByTagNameNS(P14, "sectionLst")):
            ext = sec_list.parentNode
            if ext is not None:
                ext.removeChild(sec_list)
                if (
                    ext.nodeType == ext.ELEMENT_NODE
                    and ext.namespaceURI == P
                    and ext.localName == "ext"
                    and not any(
                        c.nodeType == c.ELEMENT_NODE for c in ext.childNodes
                    )
                ):
                    ext_lst = ext.parentNode
                    if ext_lst is not None:
                        ext_lst.removeChild(ext)
                        if (
                            ext_lst.nodeType == ext_lst.ELEMENT_NODE
                            and ext_lst.namespaceURI == P
                            and ext_lst.localName == "extLst"
                            and not any(
                                c.nodeType == c.ELEMENT_NODE
                                for c in ext_lst.childNodes
                            )
                            and ext_lst.parentNode is not None
                        ):
                            ext_lst.parentNode.removeChild(ext_lst)

        rels = ET.fromstring(self.parts[RELATIONS])
        for rel in list(rels):
            rel_type = rel.get("Type", "")
            if rel_type == R + "/slide" or any(
                rel_type.endswith(suffix) for suffix in _COMMENT_REL_SUFFIXES
            ):
                rels.remove(rel)

        updated = dict(self.parts)
        updated[PRESENTATION] = dom.toxml(encoding="utf-8")
        updated[RELATIONS] = opc_xml(rels)

        lookup = {name.casefold(): name for name in updated}
        kept_keys: set[str] = set()
        queue: list[str] = []

        def enqueue(part_name: str) -> None:
            canonical = lookup.get(part_name.casefold())
            if canonical is not None and canonical not in kept_keys:
                kept_keys.add(canonical)
                queue.append(canonical)

        enqueue("_rels/.rels")
        enqueue(PRESENTATION)

        while queue:
            current = queue.pop(0)
            if current == "_rels/.rels":
                rels_key = current
                base_dir = ""
            else:
                rels_key = lookup.get(_rels_path(current).casefold())
                base_dir = posixpath.dirname(current)
            if rels_key is None:
                continue
            kept_keys.add(rels_key)
            try:
                rel_root = ET.fromstring(updated[rels_key])
            except ET.ParseError:
                continue
            for rel in rel_root:
                if rel.get("TargetMode") == "External":
                    continue
                raw_target = rel.get("Target", "")
                if not raw_target:
                    continue
                resolved = posixpath.normpath(
                    posixpath.join(base_dir, raw_target)
                ).lstrip("/")
                if resolved.casefold() in lookup:
                    enqueue(resolved)
                else:
                    unquoted = posixpath.normpath(
                        posixpath.join(base_dir, unquote(raw_target))
                    ).lstrip("/")
                    enqueue(unquoted)

        kept_fold = {name.casefold() for name in kept_keys}
        types = ET.fromstring(updated[TYPES])
        for el in list(types):
            part_name = el.get("PartName")
            if part_name is not None and part_name.lstrip("/").casefold() not in kept_fold:
                types.remove(el)
        updated[TYPES] = opc_xml(types)
        kept_keys.add(TYPES)

        stripped_parts = {
            name: updated[name] for name in updated if name in kept_keys
        }
        clone = Template.__new__(Template)
        clone.path = self.path
        clone.digest = self.digest
        clone.parts = stripped_parts
        clone.size = self.size
        clone.ids = []
        clone.slide_paths = []
        clone.layouts = self.layouts
        clone.masters = self.masters
        return clone

    def append(
        self,
        archive,
        slides,
        write_slide,
        *,
        master_only: bool = False,
        notes_master: tuple[str, str] | None = None,
    ):
        if type(master_only) is not bool:
            raise ValueError("master_only は真偽値で指定してください")
        if master_only:
            self.without_slides().append(
                archive,
                slides,
                write_slide,
                master_only=False,
                notes_master=notes_master,
            )
            return
        # DOM retains prefixes referenced in mc:Ignorable and other extension attributes.
        dom = minidom.parseString(self.parts[PRESENTATION])
        root = dom.documentElement
        if root is None:
            raise ValueError("プレゼンテーションのルートがありません")
        lists = root.getElementsByTagNameNS(P, "sldIdLst")
        if lists:
            ids = lists[0]
        else:
            prefix = (root.prefix + ":") if root.prefix else ""
            ids = dom.createElementNS(P, prefix + "sldIdLst")
            root.insertBefore(ids, root.getElementsByTagNameNS(P, "sldSz")[0])
        rels = ET.fromstring(self.parts[RELATIONS])
        used = {e.attrib["Id"] for e in rels}
        types = ET.fromstring(self.parts[TYPES])
        reserved = {name.casefold() for name in self.parts}
        reserved.update(el.get("PartName", "").lstrip("/").casefold() for el in types)
        if notes_master is not None:
            _ensure_notes_master(
                archive,
                dom,
                root,
                rels,
                used,
                types,
                reserved,
                notes_master[0],
                notes_master[1],
            )
        next_id = max([255, *self.ids])
        number = 0
        for slide, assets, layout in slides:
            while True:
                number += 1
                path = f"slides/slide{number}.xml"
                if (
                    f"ppt/{path}" not in reserved
                    and f"ppt/slides/_rels/slide{number}.xml.rels" not in reserved
                ):
                    break
            next_id += 1
            if next_id >= 2147483648:
                raise ValueError("スライドIDが上限を超えています")
            rid = _add_slide_link(rels, used, path)
            node = dom.createElementNS(P, "p:sldId")
            node.setAttribute("xmlns:p", P)
            node.setAttribute("xmlns:r", R)
            node.setAttribute("id", str(next_id))
            node.setAttributeNS(R, "r:id", rid)
            ids.appendChild(node)
            # If PowerPoint has already partitioned the deck, extend its last section.
            sections = root.getElementsByTagNameNS(P14, "section")
            if sections:
                members = sections[-1].getElementsByTagNameNS(P14, "sldIdLst")
                if len(members) == 1:
                    member = dom.createElementNS(P14, "p14:sldId")
                    member.setAttribute("xmlns:p14", P14)
                    member.setAttribute("id", str(next_id))
                    members[0].appendChild(member)
            write_slide(
                number,
                slide,
                assets,
                posixpath.relpath(layout.path, "ppt/slides"),
                types,
                reserved,
            )
        archive.writestr(PRESENTATION, dom.toxml(encoding="utf-8"))
        archive.writestr(RELATIONS, opc_xml(rels))
        archive.writestr(TYPES, opc_xml(types))
        for name, raw in self.parts.items():
            if name not in (PRESENTATION, RELATIONS, TYPES):
                archive.writestr(name, raw)


def _add_relationship(rels, used, rel_type, target):
    index = len(used) + 1
    while f"rId{index}" in used:
        index += 1
    rid = f"rId{index}"
    used.add(rid)
    ET.SubElement(
        rels,
        f"{{{OPC}relationships}}Relationship",
        Id=rid,
        Type=rel_type,
        Target=target,
    )
    return rid


def _add_slide_link(rels, used, path):
    return _add_relationship(rels, used, R + "/slide", path)


_NOTES_MASTER_ANCHORS = (
    "handoutMasterIdLst",
    "sldIdLst",
    "sldSz",
    "notesSz",
    "smartTags",
    "embeddedFontLst",
    "custShowLst",
    "photoAlbum",
    "custDataLst",
    "kinsoku",
    "defaultTextStyle",
    "modifyVerifier",
    "extLst",
)
_NOTES_SZ_ANCHORS = (
    "smartTags",
    "embeddedFontLst",
    "custShowLst",
    "photoAlbum",
    "custDataLst",
    "kinsoku",
    "defaultTextStyle",
    "modifyVerifier",
    "extLst",
)


def _first_direct_child(root, local_names):
    targets = set(local_names)
    for node in root.childNodes:
        if (
            node.nodeType == node.ELEMENT_NODE
            and node.namespaceURI == P
            and node.localName in targets
        ):
            return node
    return None


def _ensure_notes_master(
    archive,
    dom,
    root,
    rels,
    used,
    types,
    reserved,
    notes_master_path,
    notes_theme_path,
):
    archive.writestr(
        notes_theme_path,
        ET.tostring(build_theme(), encoding="utf-8", xml_declaration=True),
    )
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/" + notes_theme_path,
        ContentType="application/vnd.openxmlformats-officedocument.theme+xml",
    )
    archive.writestr(
        notes_master_path,
        ET.tostring(build_notes_master(), encoding="utf-8", xml_declaration=True),
    )
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/" + notes_master_path,
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
    )
    nm_rels_path = _rels_path(notes_master_path)
    nm_rels = ET.Element("Relationships", xmlns=OPC + "relationships")
    ET.SubElement(
        nm_rels,
        "Relationship",
        Id="rId1",
        Type=R + "/theme",
        Target=posixpath.relpath(notes_theme_path, posixpath.dirname(notes_master_path)),
    )
    archive.writestr(nm_rels_path, opc_xml(nm_rels))
    reserved.update(
        (
            notes_master_path.casefold(),
            nm_rels_path.casefold(),
            notes_theme_path.casefold(),
        )
    )

    for rel in list(rels):
        if rel.get("Type") == R + "/notesMaster" and rel.get("TargetMode") != "External":
            rels.remove(rel)
    nm_rid = _add_relationship(
        rels,
        used,
        R + "/notesMaster",
        posixpath.relpath(notes_master_path, "ppt"),
    )

    prefix = (root.prefix + ":") if root.prefix else ""
    existing_nm_list = _first_direct_child(root, ("notesMasterIdLst",))
    if existing_nm_list is not None:
        nm_list = existing_nm_list
        for child_node in list(nm_list.childNodes):
            nm_list.removeChild(child_node)
    else:
        nm_list = dom.createElementNS(P, prefix + "notesMasterIdLst")
        if not prefix:
            nm_list.setAttribute("xmlns", P)
        anchor = _first_direct_child(root, _NOTES_MASTER_ANCHORS)
        if anchor is not None:
            root.insertBefore(nm_list, anchor)
        else:
            root.appendChild(nm_list)
    nm_id = dom.createElementNS(P, prefix + "notesMasterId")
    if not root.hasAttribute("xmlns:r"):
        nm_id.setAttribute("xmlns:r", R)
    nm_id.setAttributeNS(R, "r:id", nm_rid)
    nm_list.appendChild(nm_id)

    if _first_direct_child(root, ("notesSz",)) is None:
        notes_sz = dom.createElementNS(P, prefix + "notesSz")
        if not prefix:
            notes_sz.setAttribute("xmlns", P)
        notes_sz.setAttribute("cx", "6858000")
        notes_sz.setAttribute("cy", "9144000")
        sz_anchor = _first_direct_child(root, _NOTES_SZ_ANCHORS)
        if sz_anchor is not None:
            root.insertBefore(notes_sz, sz_anchor)
        else:
            root.appendChild(notes_sz)


class _SlideCopies:
    """Allocate independent slide-owned parts while retaining shared resources."""

    def __init__(self, parts):
        self.parts = parts
        self.types = ET.fromstring(parts[TYPES])
        self.overrides = {
            el.attrib["PartName"].lstrip("/"): el
            for el in self.types
            if "PartName" in el.attrib
        }
        self.reserved = {n.casefold() for n in (*parts, *self.overrides)}
        self.rels = ET.fromstring(parts[RELATIONS])
        self.used = {rel.attrib["Id"] for rel in self.rels}
        self.creation_ids = set()

    def _allocate(self, source):
        stem, suffix = posixpath.splitext(source)
        stem = re.sub(r"[0-9]+$", "", stem)
        number = 1
        while True:
            path = f"{stem}{number}{suffix}"
            names = {path.casefold(), _rels_path(path).casefold()}
            if not self.reserved.intersection(names):
                self.reserved.update(names)
                return path
            number += 1

    def _copy_part(self, source, copies):
        if source in copies:
            return copies[source]
        if source not in self.parts:
            raise ValueError(f"複製元の参照先がありません: {source}")
        path = self._allocate(source)
        copies[source] = path
        self.parts[path] = self.parts[source]
        if source in self.overrides:
            override = deepcopy(self.overrides[source])
            override.set("PartName", "/" + path)
            self.types.append(override)
        if _rels_path(source) not in self.parts:
            return path

        rels = ET.fromstring(self.parts[_rels_path(source)])
        directory = posixpath.dirname(source)
        for rel in rels:
            if rel.get("TargetMode") == "External":
                continue
            kind = rel.attrib["Type"].rsplit("/", 1)[-1]
            target = posixpath.normpath(
                posixpath.join(directory, rel.attrib["Target"])
            ).lstrip("/")
            if target not in self.parts:
                raise ValueError(f"複製元の参照先がありません: {target}")
            if kind in ("comments", "comment", "threadedComment"):
                raise ValueError("コメント付きスライドの複製は未対応です")
            if kind in (
                "chart",
                "chartEx",
                "package",
                "notesSlide",
                "oleObject",
                "diagramData",
                "diagramLayout",
                "diagramColors",
                "diagramQuickStyle",
                "diagramDrawing",
            ):
                target = self._copy_part(target, copies)
            elif target in copies:
                # Notes and self-links must point back to this copy.
                target = copies[target]
            else:
                continue
            rel.set("Target", posixpath.relpath(target, directory))
        self.parts[_rels_path(path)] = opc_xml(rels)
        return path

    def duplicate(self, source, entry, slide_id):
        path = self._copy_part(source, {})
        # PowerPoint uses p14:creationId to identify a slide across revisions.
        slide = minidom.parseString(self.parts[path])
        creation = slide.getElementsByTagNameNS(P14, "creationId")
        if creation:
            if not self.creation_ids:
                for name, raw in self.parts.items():
                    if name.startswith("ppt/slides/") and name.endswith(".xml"):
                        self.creation_ids.update(
                            int(item.attrib["val"])
                            for item in ET.fromstring(raw).iter(f"{{{P14}}}creationId")
                        )
            value = slide_id
            while value in self.creation_ids:
                value += 1
            self.creation_ids.add(value)
            creation[0].setAttribute("val", str(value))
            self.parts[path] = slide.toxml(encoding="utf-8")
        rid = _add_slide_link(self.rels, self.used, posixpath.relpath(path, "ppt"))
        new = entry.cloneNode(True)
        new.setAttribute("id", str(slide_id))
        new.setAttributeNS(R, new.getAttributeNodeNS(R, "id").name, rid)
        return path, new


def _update_sections(root, original_ids, ordered_ids):
    sections = root.getElementsByTagNameNS(P14, "section")
    if not sections:
        return
    lists = []
    members = []
    for section in sections:
        groups = section.getElementsByTagNameNS(P14, "sldIdLst")
        if len(groups) != 1:
            raise ValueError("セクションの構造が不正です")
        lists.append(groups[0])
        members.extend(groups[0].getElementsByTagNameNS(P14, "sldId"))
    if [int(n.getAttribute("id")) for n in members] != original_ids:
        raise ValueError("セクションとスライド順が一致しません")
    # Keep section boundaries at the same positions, extending the final section.
    for member, sid in zip(members, ordered_ids):
        member.setAttribute("id", str(sid))
    for sid in ordered_ids[len(members) :]:
        member = root.ownerDocument.createElementNS(P14, "p14:sldId")
        member.setAttribute("xmlns:p14", P14)
        member.setAttribute("id", str(sid))
        lists[-1].appendChild(member)


def _blank_slide_xml() -> bytes:
    root = ET.Element(f"{{{P}}}sld")
    tree(root)
    add(add(root, "p:clrMapOvr"), "a:masterClrMapping")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _create_blank_slide(parts, rels, used, types, reserved, layout):
    number = 0
    while True:
        number += 1
        slide_path = f"ppt/slides/slide{number}.xml"
        rel_path = f"ppt/slides/_rels/slide{number}.xml.rels"
        if (
            slide_path.casefold() not in reserved
            and rel_path.casefold() not in reserved
        ):
            break
    reserved.add(slide_path.casefold())
    reserved.add(rel_path.casefold())
    parts[slide_path] = _blank_slide_xml()
    slide_rels = ET.Element(f"{{{OPC}relationships}}Relationships")
    ET.SubElement(
        slide_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId1",
        Type=R + "/slideLayout",
        Target=posixpath.relpath(layout.path, "ppt/slides"),
    )
    parts[rel_path] = opc_xml(slide_rels)
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/" + slide_path,
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    )
    rid = _add_slide_link(rels, used, posixpath.relpath(slide_path, "ppt"))
    return slide_path, rid


def _new_slide_id_node(dom, slide_id: int, rid: str):
    node = dom.createElementNS(P, "p:sldId")
    node.setAttribute("xmlns:p", P)
    node.setAttribute("xmlns:r", R)
    node.setAttribute("id", str(slide_id))
    node.setAttributeNS(R, "r:id", rid)
    return node


def _ensure_slide_id_list(dom, root):
    lists = root.getElementsByTagNameNS(P, "sldIdLst")
    if lists:
        return lists[0]
    prefix = (root.prefix + ":") if root.prefix else ""
    group = dom.createElementNS(P, prefix + "sldIdLst")
    root.insertBefore(group, root.getElementsByTagNameNS(P, "sldSz")[0])
    return group


def _insert_section_slide(root, current_ids: list[int], position: int, slide_id: int):
    sections = root.getElementsByTagNameNS(P14, "section")
    if not sections:
        return
    lists = []
    members = []
    for section in sections:
        groups = section.getElementsByTagNameNS(P14, "sldIdLst")
        if len(groups) != 1:
            raise ValueError("セクションの構造が不正です")
        section_members = list(groups[0].getElementsByTagNameNS(P14, "sldId"))
        lists.append((groups[0], section_members))
        members.extend(section_members)
    if [int(n.getAttribute("id")) for n in members] != current_ids:
        raise ValueError("セクションとスライド順が一致しません")
    member = root.ownerDocument.createElementNS(P14, "p14:sldId")
    member.setAttribute("xmlns:p14", P14)
    member.setAttribute("id", str(slide_id))
    remaining = position
    for group, section_members in lists:
        if remaining < len(section_members):
            group.insertBefore(member, section_members[remaining])
            return
        remaining -= len(section_members)
    lists[-1][0].appendChild(member)


def insert_slides(
    deck: Template,
    parts: dict[str, bytes],
    specs: list[dict],
    current_paths: list[str] | None = None,
    current_ids: list[int] | None = None,
) -> tuple[list[str], list[int], list[dict]]:
    """Insert new blank or specified-layout slides at arbitrary 1-based positions."""
    if not isinstance(specs, list) or not specs:
        raise ValueError("insert_slides には1件以上の配列を指定してください")
    paths = list(deck.slide_paths if current_paths is None else current_paths)
    ids = list(deck.ids if current_ids is None else current_ids)
    dom = minidom.parseString(parts[PRESENTATION])
    root = dom.documentElement
    if root is None:
        raise ValueError("プレゼンテーションのルートがありません")
    group = _ensure_slide_id_list(dom, root)
    rels = ET.fromstring(parts[RELATIONS])
    used = {rel.attrib["Id"] for rel in rels}
    types = ET.fromstring(parts[TYPES])
    reserved = {name.casefold() for name in parts}
    reserved.update(el.get("PartName", "").lstrip("/").casefold() for el in types)
    next_id = max([255, *ids])
    inserted: list[dict] = []

    for item in specs:
        if type(item) is not dict:
            raise ValueError("insert_slides の各要素はオブジェクトで指定してください")
        extra = set(item) - {"position", "layout"}
        if extra:
            raise ValueError(f"未対応の項目 {sorted(extra)}")
        pos = item.get("position")
        if type(pos) is not int or not 1 <= pos <= len(paths) + 1:
            raise ValueError(f"挿入位置が範囲外です: {pos}")
        layout = deck.choose(item.get("layout"))
        next_id += 1
        if next_id >= 2147483648:
            raise ValueError("スライドIDが上限を超えています")
        slide_path, rid = _create_blank_slide(
            parts, rels, used, types, reserved, layout
        )
        node = _new_slide_id_node(dom, next_id, rid)
        entries = list(group.getElementsByTagNameNS(P, "sldId"))
        index = pos - 1
        if index < len(entries):
            group.insertBefore(node, entries[index])
        else:
            group.appendChild(node)
        _insert_section_slide(root, ids, index, next_id)
        paths.insert(index, slide_path)
        ids.insert(index, next_id)
        inserted.append({"slide_id": next_id, "layout": layout.index, "path": slide_path})

    parts[PRESENTATION] = dom.toxml(encoding="utf-8")
    parts[RELATIONS] = opc_xml(rels)
    parts[TYPES] = opc_xml(types)
    return paths, ids, inserted


def arrange_slides(deck, parts, order):
    """Use original page numbers (and optional new-slide specs). First occurrence keeps ID."""
    pages = list(range(1, len(deck.ids) + 1))
    if not isinstance(order, list) or not order:
        raise ValueError("slide_order には元の全ページ番号を1回以上指定してください")
    int_pages = []
    has_new = False
    for entry in order:
        if type(entry) is int:
            int_pages.append(entry)
        elif isinstance(entry, dict):
            extra = set(entry) - {"new", "layout"}
            if extra or entry.get("new", True) is not True or not entry:
                raise ValueError("slide_order の新規スライド指定が不正です")
            deck.choose(entry.get("layout"))
            has_new = True
        else:
            raise ValueError("slide_order には元の全ページ番号を1回以上指定してください")
    if set(int_pages) != set(pages):
        raise ValueError("slide_order には元の全ページ番号を1回以上指定してください")
    if not has_new and order == pages:
        return deck.slide_paths

    dom = minidom.parseString(parts[PRESENTATION])
    root = dom.documentElement
    if root is None:
        raise ValueError("プレゼンテーションのルートがありません")
    group = _ensure_slide_id_list(dom, root)
    entries = list(group.getElementsByTagNameNS(P, "sldId"))
    need_copy_state = len(int_pages) > len(pages) or has_new
    copies = _SlideCopies(parts) if need_copy_state else None
    next_id = max([255, *deck.ids])
    paths = []
    ids = []
    seen = set()
    for page in order:
        if isinstance(page, dict):
            assert copies is not None
            layout = deck.choose(page.get("layout"))
            next_id += 1
            if next_id >= 2147483648:
                raise ValueError("スライドIDが上限を超えています")
            path, rid = _create_blank_slide(
                parts, copies.rels, copies.used, copies.types, copies.reserved, layout
            )
            entry = _new_slide_id_node(dom, next_id, rid)
            group.appendChild(entry)
            paths.append(path)
            ids.append(next_id)
            continue
        path = deck.slide_paths[page - 1]
        entry = entries[page - 1]
        if page in seen:
            assert copies is not None
            next_id += 1
            if next_id >= 2147483648:
                raise ValueError("スライドIDが上限を超えています")
            try:
                path, entry = copies.duplicate(path, entry, next_id)
            except (ET.ParseError, KeyError) as exc:
                raise ValueError("複製元の参照が不正です") from exc
        seen.add(page)
        group.appendChild(entry)
        paths.append(path)
        ids.append(int(entry.getAttribute("id")))
    _update_sections(root, deck.ids, ids)
    parts[PRESENTATION] = dom.toxml(encoding="utf-8")
    if copies is not None:
        parts[RELATIONS] = opc_xml(copies.rels)
        parts[TYPES] = opc_xml(copies.types)
    return paths
