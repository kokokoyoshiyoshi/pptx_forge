"""Small, self-contained PresentationML package with one blank layout."""

from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OPC = "http://schemas.openxmlformats.org/package/2006/"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
CX_REL = "http://schemas.microsoft.com/office/2014/relationships/chartEx"
NS = {"cx": CX, "c": C, "a": A, "p": P, "r": R}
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


def write_package(stream, size, slides, template=None):
    types = ET.Element("Types", xmlns=OPC + "content-types")
    ET.SubElement(
        types,
        "Default",
        Extension="rels",
        ContentType="application/vnd.openxmlformats-package.relationships+xml",
    )
    ET.SubElement(types, "Default", Extension="xml", ContentType="application/xml")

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
        for i, (kind, target) in enumerate(entries, 1):
            ET.SubElement(
                root,
                "Relationship",
                Id=f"rId{i}",
                Type=CX_REL if kind == "chartEx" else R + "/" + kind,
                Target=target,
            )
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
        references = [("slideLayout", layout)]
        for j, (kind, content, payload) in enumerate(assets, 1):
            key = f"{i}_{j}"
            if kind in ("chart", "chartEx"):
                while any(
                    name in reserved
                    for name in (
                        f"ppt/charts/chart{key}.xml",
                        f"ppt/charts/_rels/chart{key}.xml.rels",
                        f"ppt/embeddings/data{key}.xlsx",
                    )
                ):
                    key += "x"
                target = f"charts/chart{key}.xml"
                book = f"embeddings/data{key}.xlsx"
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
            else:
                while f"ppt/media/image{key}.{content}" in reserved:
                    key += "x"
                target = f"media/image{key}.{content}"
                override(target, "image/" + content)
                archive.writestr("ppt/" + target, payload)
            references.append((kind, "../" + target))
        rels(f"ppt/slides/_rels/slide{i}.xml", references)

    with ZipFile(stream, "w", ZIP_DEFLATED) as archive:
        if template is not None:
            template.append(archive, slides, write_slide)
            return
        rels("_rels/", [("officeDocument", "ppt/presentation.xml")])
        part("theme/theme1.xml", "theme", theme())
        master = ET.Element(f"{{{P}}}sldMaster")
        tree(master)
        mapping = {
            "bg1": "lt1",
            "tx1": "dk1",
            "bg2": "lt2",
            "tx2": "dk2",
            "hlink": "hlink",
            "folHlink": "folHlink",
        }
        mapping.update({f"accent{i}": f"accent{i}" for i in range(1, 7)})
        add(master, "p:clrMap", **mapping)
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
        ids = add(deck, "p:sldIdLst")
        links = [("slideMaster", "slideMasters/slideMaster1.xml")]
        for i, (slide, assets, _) in enumerate(slides, 1):
            ref(ids, "sldId", i + 1, id=255 + i)
            links.append(("slide", f"slides/slide{i}.xml"))
            write_slide(
                i, slide, assets, "../slideLayouts/slideLayout1.xml", types, set()
            )
        add(deck, "p:sldSz", cx=size[0], cy=size[1])
        add(deck, "p:notesSz", cx=6858000, cy=9144000)
        part("presentation.xml", "presentation.main", deck)
        rels("ppt/_rels/presentation.xml", links)
        xml("[Content_Types].xml", types)
