"""Build a synthetic two-layout PPTX for offline acceptance tests."""

import argparse
import sys
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile


def make_template(output):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
    from pptx_forge.drawing import compile_deck
    from pptx_forge.package import NS, OPC, R, add, opc_xml, write_package

    brand = [
        {
            "type": "rect",
            "id": "rail",
            "name": "マスター上罫線",
            "box": [0, 0, 338.66666, 2],
            "fill": "006B65",
            "stroke": "none",
        },
        {
            "type": "hexagon",
            "id": "mark",
            "name": "検証用ロゴ",
            "box": [18, 9, 10, 9],
            "fill": "006B65",
            "stroke": "none",
        },
        {
            "type": "textbox",
            "id": "logo",
            "name": "組織名",
            "box": [28, 8, 135, 11],
            "text": "NORTHFIELD   /   LAB",
            "font_pt": 13,
            "bold": True,
            "align": "left",
            "color": "006B65",
        },
        {
            "type": "rect",
            "id": "divider",
            "name": "フッター罫線",
            "box": [18, 172, 302, 0.35],
            "fill": "B3CDC8",
            "stroke": "none",
        },
        {
            "type": "textbox",
            "id": "footer",
            "name": "マスターフッター",
            "box": [15.5, 174, 200, 11],
            "text": "研究開発部　｜　検証用の架空資料",
            "align": "left",
            "font_pt": 11,
            "color": "465E65",
        },
        {
            "type": "textbox",
            "id": "code",
            "name": "版名",
            "box": [230, 174, 92, 11],
            "text": "TECHNICAL  REPORT",
            "align": "right",
            "font_pt": 11,
            "bold": True,
            "color": "006B65",
        },
    ]
    cover = [
        {
            "type": "rect",
            "id": "stripe",
            "box": [20, 66, 2, 49],
            "fill": "theme:accent1",
            "stroke": "none",
        },
        {
            "type": "textbox",
            "id": "title",
            "box": [30, 64, 277, 28],
            "text": "試料調製と評価結果",
            "font_pt": 36,
            "align": "left",
            "bold": True,
        },
        {
            "type": "textbox",
            "id": "subtitle",
            "box": [31, 94, 277, 20],
            "text": "開発レビュー　｜　テンプレート原本の表紙",
            "font_pt": 18,
            "align": "left",
            "color": "theme:accent1",
        },
    ]
    spec = {"version": 1, "slides": [{"objects": cover}]}
    buffer = BytesIO()
    write_package(buffer, *compile_deck(spec))
    with ZipFile(buffer) as z:
        parts = {p: z.read(p) for p in z.namelist()}

    def element(root, query):
        node = root.find(query, NS)
        assert node is not None
        return node

    def edit(name):
        return ET.fromstring(parts[name])

    def save(name, root):
        parts[name] = (
            opc_xml(root)
            if name.endswith(".rels") or name == "[Content_Types].xml"
            else ET.tostring(root, encoding="utf-8", xml_declaration=True)
        )

    master_path = "ppt/slideMasters/slideMaster1.xml"
    master = edit(master_path)
    _, slides = compile_deck({"version": 1, "slides": [{"objects": brand}]})
    for shape in slides[0][0].findall("p:cSld/p:spTree/p:sp", NS):
        element(master, "p:cSld/p:spTree").append(shape)
    second = add(master.find("p:sldLayoutIdLst", NS), "p:sldLayoutId", id=2147483650)
    second.set(f"{{{R}}}id", "rId3")
    save(master_path, master)
    master_rels = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    rels = edit(master_rels)
    ET.SubElement(
        rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId3",
        Type=R + "/slideLayout",
        Target="../slideLayouts/slideLayout2.xml",
    )
    save(master_rels, rels)
    theme = edit("ppt/theme/theme1.xml")
    for i, color in enumerate(["006B65", "CF5C31", "3F638A"], 1):
        element(theme, f".//a:accent{i}/a:srgbClr").set("val", color)
    save("ppt/theme/theme1.xml", theme)
    layout = edit("ppt/slideLayouts/slideLayout1.xml")
    element(layout, "p:cSld").set("name", "白紙")
    save("ppt/slideLayouts/slideLayout1.xml", layout)
    layout.set("type", "obj")
    element(layout, "p:cSld").set("name", "研究報告")
    for idx, name, kind, box in [
        (0, "タイトル", "title", (18, 23, 302, 18)),
        (1, "本文", "obj", (18, 68, 302, 98)),
    ]:
        sp = add(layout.find("p:cSld/p:spTree", NS), "p:sp")
        nv = add(sp, "p:nvSpPr")
        add(nv, "p:cNvPr", id=idx + 2, name=name)
        add(nv, "p:cNvSpPr")
        add(add(nv, "p:nvPr"), "p:ph", type=kind, idx=idx)
        xf = add(add(sp, "p:spPr"), "a:xfrm")
        add(xf, "a:off", x=box[0] * 36000, y=box[1] * 36000)
        add(xf, "a:ext", cx=box[2] * 36000, cy=box[3] * 36000)
    save("ppt/slideLayouts/slideLayout2.xml", layout)
    parts["ppt/slideLayouts/_rels/slideLayout2.xml.rels"] = parts[
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels"
    ]
    types = edit("[Content_Types].xml")
    ET.SubElement(
        types,
        f"{{{OPC}content-types}}Override",
        PartName="/ppt/slideLayouts/slideLayout2.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
    )
    save("[Content_Types].xml", types)
    output.parent.mkdir(exist_ok=True, parents=True)
    with ZipFile(output, "x", ZIP_DEFLATED) as z:
        for name, raw in parts.items():
            z.writestr(name, raw)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    make_template(parser.parse_args().output)
