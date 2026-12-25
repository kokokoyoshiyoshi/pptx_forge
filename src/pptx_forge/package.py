"""Small, self-contained PresentationML package with one blank layout."""

import posixpath
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OPC = "http://schemas.openxmlformats.org/package/2006/"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
CX_REL = "http://schemas.microsoft.com/office/2014/relationships/chartEx"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_BLIP_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
NS = {
    "cx": CX,
    "c": C,
    "a": A,
    "p": P,
    "r": R,
    "m": M,
    "a14": A14,
    "mc": MC,
    "asvg": ASVG,
}
for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)


def opc_xml(root):
    """Use the default namespace for OPC manifests for Office/Impress readers."""
    namespace = root.tag[1:].split("}")[0]
    for element in root.iter():
        element.tag = element.tag.removeprefix("{" + namespace + "}")
    root.set("xmlns", namespace)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def add(parent, tag, **attrs):
    prefix, local = tag.split(":")
    return ET.SubElement(
        parent, f"{{{NS[prefix]}}}{local}", {k: str(v) for k, v in attrs.items()}
    )


def tree(root):
    shapes = add(add(root, "p:cSld"), "p:spTree")
    nv = add(shapes, "p:nvGrpSpPr")
    add(nv, "p:cNvPr", id=1, name="")
    add(nv, "p:cNvGrpSpPr")
    add(nv, "p:nvPr")
    add(shapes, "p:grpSpPr")
    return shapes


def theme():
    root = ET.Element(f"{{{A}}}theme", name="Forge")
    elements = add(root, "a:themeElements")
    scheme = add(elements, "a:clrScheme", name="Forge")
    colors = {
        "dk1": "101C30",
        "lt1": "FFFFFF",
        "dk2": "17335A",
        "lt2": "EDF4FA",
        "accent1": "15599C",
        "accent2": "008478",
        "accent3": "C86337",
        "accent4": "775799",
        "accent5": "4C768A",
        "accent6": "DBAA29",
        "hlink": "165F9C",
        "folHlink": "754192",
    }
    for role, color in colors.items():
        add(add(scheme, "a:" + role), "a:srgbClr", val=color)
    fonts = add(elements, "a:fontScheme", name="Meiryo UI")
    for kind in ("majorFont", "minorFont"):
        family = add(fonts, "a:" + kind)
        for script in ("latin", "ea", "cs"):
            add(family, "a:" + script, typeface="Meiryo UI")
    # DrawingML requires at least three entries in each style list.
    fmt = add(elements, "a:fmtScheme", name="Forge")
    fills = add(fmt, "a:fillStyleLst")
    lines = add(fmt, "a:lnStyleLst")
    effects = add(fmt, "a:effectStyleLst")
    back = add(fmt, "a:bgFillStyleLst")
    for width in (12700, 25400, 38100):
        for parent in (fills, add(lines, "a:ln", w=width), back):
            add(add(parent, "a:solidFill"), "a:schemeClr", val="phClr")
        add(add(effects, "a:effectStyle"), "a:effectLst")
    return root


def solid(parent, color):
    fill = add(parent, "a:solidFill")
    if color.startswith("theme:"):
        add(fill, "a:schemeClr", val=color[6:])
    else:
        add(fill, "a:srgbClr", val=color.lstrip("#"))


def _color_map(parent):
    mapping = {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "hlink": "hlink",
        "folHlink": "folHlink",
    }
    mapping.update({f"accent{i}": f"accent{i}" for i in range(1, 7)})
    add(parent, "p:clrMap", **mapping)


def notes_master():
    root = ET.Element(f"{{{P}}}notesMaster")
    tree(root)
    _color_map(root)
    return root


def notes_slide(text):
    root = ET.Element(f"{{{P}}}notes")
    shapes = tree(root)
    img = add(shapes, "p:sp")
    nv_img = add(img, "p:nvSpPr")
    add(nv_img, "p:cNvPr", id=2, name="Slide Image Placeholder 1")
    add(
        add(nv_img, "p:cNvSpPr"),
        "a:spLocks",
        noGrp=1,
        noRot=1,
        noChangeAspect=1,
    )
    add(add(nv_img, "p:nvPr"), "p:ph", type="sldImg")
    add(img, "p:spPr")
    note = add(shapes, "p:sp")
    nv_note = add(note, "p:nvSpPr")
    add(nv_note, "p:cNvPr", id=3, name="Notes Placeholder 2")
    add(add(nv_note, "p:cNvSpPr"), "a:spLocks", noGrp=1)
    add(add(nv_note, "p:nvPr"), "p:ph", type="body", idx=1)
    add(note, "p:spPr")
    body = add(note, "p:txBody")
    add(body, "a:bodyPr")
    add(body, "a:lstStyle")
    for line in text.split("\n"):
        para = add(body, "a:p")
        run = add(para, "a:r")
        add(run, "a:rPr", lang="ja-JP")
        add(run, "a:t").text = line
    add(add(root, "p:clrMapOvr"), "a:masterClrMapping")
    return root


def _template_slide_plan(template, count, *, has_notes: bool = False):
    existing_types = ET.fromstring(template.parts["[Content_Types].xml"])
    reserved = {name.casefold() for name in template.parts}
    reserved.update(
        el.get("PartName", "").lstrip("/").casefold() for el in existing_types
    )
    parts_fold = {name.casefold(): name for name in template.parts}
    targets = list(template.slide_paths)
    number = 0
    for _ in range(count):
        while True:
            number += 1
            path = f"ppt/slides/slide{number}.xml"
            rel_path = f"ppt/slides/_rels/slide{number}.xml.rels"
            if path.casefold() not in reserved and rel_path.casefold() not in reserved:
                break
        targets.append(path)
    notes_master_path = None
    pres_rels = ET.fromstring(template.parts["ppt/_rels/presentation.xml.rels"])
    for rel in pres_rels:
        if rel.get("TargetMode") == "External":
            continue
        if rel.get("Type") == R + "/notesMaster":
            resolved = posixpath.normpath(
                posixpath.join("ppt", rel.attrib["Target"])
            ).lstrip("/")
            canonical = parts_fold.get(resolved.casefold())
            if canonical is not None:
                notes_master_path = canonical
                break
    synthesized = None
    if has_notes and notes_master_path is None:
        nm_idx = 1
        while True:
            nm_xml = f"ppt/notesMasters/notesMaster{nm_idx}.xml"
            nm_rels = f"ppt/notesMasters/_rels/notesMaster{nm_idx}.xml.rels"
            if nm_xml.casefold() not in reserved and nm_rels.casefold() not in reserved:
                break
            nm_idx += 1
        th_idx = 1
        while f"ppt/theme/theme{th_idx}.xml".casefold() in reserved:
            th_idx += 1
        notes_master_path = nm_xml
        synthesized = (nm_xml, f"ppt/theme/theme{th_idx}.xml")
    return targets, notes_master_path, synthesized


def write_package(stream, size, slides, template=None):
    types = ET.Element("Types", xmlns=OPC + "content-types")
    ET.SubElement(
        types,
        "Default",
        Extension="rels",
        ContentType="application/vnd.openxmlformats-package.relationships+xml",
    )
    ET.SubElement(types, "Default", Extension="xml", ContentType="application/xml")

    has_notes = any(
        kind == "notesSlide" for _, assets, _ in slides for kind, _, _ in assets
    )
    synthesized_notes_master = None
    if template is not None:
        slide_targets, notes_master_path, synthesized_notes_master = (
            _template_slide_plan(template, len(slides), has_notes=has_notes)
        )
    else:
        slide_targets = [f"ppt/slides/slide{k}.xml" for k in range(1, len(slides) + 1)]
        notes_master_path = "ppt/notesMasters/notesMaster1.xml" if has_notes else None

    def xml(path, element):
        archive.writestr(
            path, ET.tostring(element, encoding="utf-8", xml_declaration=True)
        )

    def part(path, kind, element):
        family = "theme+xml" if kind == "theme" else f"presentationml.{kind}+xml"
        ET.SubElement(
            types,
            "Override",
            PartName="/ppt/" + path,
            ContentType="application/vnd.openxmlformats-officedocument." + family,
        )
        xml("ppt/" + path, element)

    def rels(path, entries):
        root = ET.Element("Relationships", xmlns=OPC + "relationships")
        for i, entry in enumerate(entries, 1):
            kind, target = entry[0], entry[1]
            mode = entry[2] if len(entry) > 2 else None
            attrs = {
                "Id": f"rId{i}",
                "Type": CX_REL if kind == "chartEx" else R + "/" + kind,
                "Target": target,
            }
            if mode is not None:
                attrs["TargetMode"] = mode
            ET.SubElement(root, "Relationship", **attrs)
        xml(path + ".rels", root)

    def ref(parent, tag, rid, **attrs):
        add(parent, "p:" + tag, **attrs).set(f"{{{R}}}id", f"rId{rid}")

    def write_slide(i, slide, assets, layout, content_types, reserved):
        def override(path, mime):
            tag = "Override" if template is None else f"{{{OPC}content-types}}Override"
            ET.SubElement(content_types, tag, PartName="/ppt/" + path, ContentType=mime)

        slide_path = f"slides/slide{i}.xml"
        xml("ppt/" + slide_path, slide)
        override(
            slide_path,
            "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        )
        references: list[tuple[str, str, str | None]] = [("slideLayout", layout, None)]
        for j, (kind, content, payload) in enumerate(assets, 1):
            key = f"{i}_{j}"
            if kind in ("chart", "chartEx"):
                while any(
                    name.casefold() in reserved
                    for name in (
                        f"ppt/charts/chart{key}.xml",
                        f"ppt/charts/_rels/chart{key}.xml.rels",
                        f"ppt/embeddings/data{key}.xlsx",
                    )
                ):
                    key += "x"
                target = f"charts/chart{key}.xml"
                book = f"embeddings/data{key}.xlsx"
                for name in (
                    "ppt/" + target,
                    f"ppt/charts/_rels/chart{key}.xml.rels",
                    "ppt/" + book,
                ):
                    reserved.add(name.casefold())
                xml("ppt/" + target, content)
                override(
                    target,
                    "application/vnd.ms-office.chartex+xml"
                    if kind == "chartEx"
                    else "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
                )
                override(
                    book,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                archive.writestr("ppt/" + book, payload)
                rels(f"ppt/charts/_rels/chart{key}.xml", [("package", "../" + book)])
                references.append((kind, "../" + target, None))
            elif kind == "image":
                while f"ppt/media/image{key}.{content}".casefold() in reserved:
                    key += "x"
                target = f"media/image{key}.{content}"
                reserved.add(("ppt/" + target).casefold())
                mime = "image/svg+xml" if content == "svg" else "image/" + content
                override(target, mime)
                archive.writestr("ppt/" + target, payload)
                references.append((kind, "../" + target, None))
            elif kind == "hyperlink":
                references.append(("hyperlink", content, payload or "External"))
            elif kind == "slide":
                target_slide = slide_targets[content - 1]
                references.append(
                    ("slide", posixpath.relpath(target_slide, "ppt/slides"), None)
                )
            elif kind == "notesSlide":
                nkey = str(i)
                while any(
                    name.casefold() in reserved
                    for name in (
                        f"ppt/notesSlides/notesSlide{nkey}.xml",
                        f"ppt/notesSlides/_rels/notesSlide{nkey}.xml.rels",
                    )
                ):
                    nkey += "x"
                target = f"notesSlides/notesSlide{nkey}.xml"
                reserved.add(("ppt/" + target).casefold())
                reserved.add(
                    f"ppt/notesSlides/_rels/notesSlide{nkey}.xml.rels".casefold()
                )
                xml("ppt/" + target, notes_slide(content))
                override(
                    target,
                    "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
                )
                note_rels = [("slide", f"../slides/slide{i}.xml")]
                if notes_master_path is not None:
                    note_rels.append(
                        (
                            "notesMaster",
                            posixpath.relpath(notes_master_path, "ppt/notesSlides"),
                        )
                    )
                rels(f"ppt/notesSlides/_rels/notesSlide{nkey}.xml", note_rels)
                references.append(("notesSlide", "../" + target, None))
            else:
                raise ValueError(f"未対応のアセット種別: {kind}")
        rels(f"ppt/slides/_rels/slide{i}.xml", references)

    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        if template is not None:
            template.append(
                archive, slides, write_slide, notes_master=synthesized_notes_master
            )
            return
        rels("_rels/", [("officeDocument", "ppt/presentation.xml")])
        part("theme/theme1.xml", "theme", theme())
        master = ET.Element(f"{{{P}}}sldMaster")
        tree(master)
        _color_map(master)
        ref(add(master, "p:sldLayoutIdLst"), "sldLayoutId", 1, id=2147483649)
        part("slideMasters/slideMaster1.xml", "slideMaster", master)
        rels(
            "ppt/slideMasters/_rels/slideMaster1.xml",
            [
                ("slideLayout", "../slideLayouts/slideLayout1.xml"),
                ("theme", "../theme/theme1.xml"),
            ],
        )
        layout = ET.Element(f"{{{P}}}sldLayout", type="blank", preserve="1")
        tree(layout)
        part("slideLayouts/slideLayout1.xml", "slideLayout", layout)
        rels(
            "ppt/slideLayouts/_rels/slideLayout1.xml",
            [("slideMaster", "../slideMasters/slideMaster1.xml")],
        )

        deck = ET.Element(f"{{{P}}}presentation")
        ref(add(deck, "p:sldMasterIdLst"), "sldMasterId", 1, id=2147483648)
        links = [("slideMaster", "slideMasters/slideMaster1.xml")]
        if has_notes:
            part("theme/theme2.xml", "theme", theme())
            part("notesMasters/notesMaster1.xml", "notesMaster", notes_master())
            rels(
                "ppt/notesMasters/_rels/notesMaster1.xml",
                [("theme", "../theme/theme2.xml")],
            )
            links.append(("notesMaster", "notesMasters/notesMaster1.xml"))
            ref(add(deck, "p:notesMasterIdLst"), "notesMasterId", len(links))
        ids = add(deck, "p:sldIdLst")
        for i, (slide, assets, _) in enumerate(slides, 1):
            links.append(("slide", f"slides/slide{i}.xml"))
            ref(ids, "sldId", len(links), id=255 + i)
            write_slide(
                i, slide, assets, "../slideLayouts/slideLayout1.xml", types, set()
            )
        add(deck, "p:sldSz", cx=size[0], cy=size[1])
        add(deck, "p:notesSz", cx=6858000, cy=9144000)
        part("presentation.xml", "presentation.main", deck)
        rels("ppt/_rels/presentation.xml", links)
        xml("[Content_Types].xml", types)
