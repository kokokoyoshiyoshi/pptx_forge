"""Append generated slides to an existing, unmodified PPTX package."""

import posixpath
import re
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from .package import NS, OPC, P, R, opc_xml

PRESENTATION = "ppt/presentation.xml"
RELATIONS = "ppt/_rels/presentation.xml.rels"
TYPES = "[Content_Types].xml"
RID = f"{{{R}}}id"


def _relationships(parts, source):
    directory, filename = posixpath.split(source)
    path = posixpath.join(directory, "_rels", filename + ".rels")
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
        for mid in deck.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            master_path = _linked(refs, mid, "slideMaster")
            master = ET.fromstring(self.parts[master_path])
            rels = _relationships(self.parts, master_path)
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

    def describe(self):
        return {
            "existing_slides": len(self.ids),
            "sha256": self.digest,
            "size_mm": [round(x / 36000, 4) for x in self.size],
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

    def append(self, archive, slides, write_slide):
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
            index = len(used) + 1
            while f"rId{index}" in used:
                index += 1
            rid = f"rId{index}"
            used.add(rid)
            node = dom.createElementNS(P, "p:sldId")
            node.setAttribute("xmlns:p", P)
            node.setAttribute("xmlns:r", R)
            node.setAttribute("id", str(next_id))
            node.setAttributeNS(R, "r:id", rid)
            ids.appendChild(node)
            # If PowerPoint has already partitioned the deck, extend its last section.
            p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
            sections = root.getElementsByTagNameNS(p14, "section")
            if sections:
                members = sections[-1].getElementsByTagNameNS(p14, "sldIdLst")
                if len(members) == 1:
                    member = dom.createElementNS(p14, "p14:sldId")
                    member.setAttribute("xmlns:p14", p14)
                    member.setAttribute("id", str(next_id))
                    members[0].appendChild(member)
            ET.SubElement(
                rels,
                f"{{{OPC}relationships}}Relationship",
                Id=rid,
                Type=R + "/slide",
                Target=path,
            )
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
