"""Select data explicitly; never attach the original workbook to a deck."""

import csv
import json
import math
import posixpath
import re
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from .package import OPC, R

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def column(index):
    name = ""
    while index:
        index, digit = divmod(index - 1, 26)
        name = chr(65 + digit) + name
    return name


def workbook(rows):
    """Write a standalone single-sheet workbook, with literal strings (no formulas)."""
    buf = BytesIO()
    with ZipFile(buf, "w", ZIP_DEFLATED) as z:

        def put(path, root):
            z.writestr(path, ET.tostring(root, encoding="utf-8", xml_declaration=True))

        def link(path, kind, target):
            rel = ET.Element("Relationships", xmlns=OPC + "relationships")
            ET.SubElement(
                rel, "Relationship", Id="rId1", Type=R + "/" + kind, Target=target
            )
            put(path, rel)

        types = ET.Element("Types", xmlns=OPC + "content-types")
        ET.SubElement(
            types,
            "Default",
            Extension="rels",
            ContentType="application/vnd.openxmlformats-package.relationships+xml",
        )
        for part, kind in [
            ("workbook", "sheet.main"),
            ("worksheets/sheet1", "worksheet"),
        ]:
            ET.SubElement(
                types,
                "Override",
                PartName=f"/xl/{part}.xml",
                ContentType=MIME + kind + "+xml",
            )
        put("[Content_Types].xml", types)
        link("_rels/.rels", "officeDocument", "xl/workbook.xml")
        link("xl/_rels/workbook.xml.rels", "worksheet", "worksheets/sheet1.xml")
        book = ET.Element("workbook", xmlns=S)
        sheet = ET.SubElement(
            ET.SubElement(book, "sheets"), "sheet", name="Data", sheetId="1"
        )
        sheet.set(f"{{{R}}}id", "rId1")
        put("xl/workbook.xml", book)
        ws = ET.Element("worksheet", xmlns=S)
        data = ET.SubElement(ws, "sheetData")
        for i, row in enumerate(rows, 1):
            line = ET.SubElement(data, "row", r=str(i))
            for j, value in enumerate(row, 1):
                if value is None:
                    continue
                cell = ET.SubElement(line, "c", r=column(j) + str(i))
                if isinstance(value, str):
                    cell.set("t", "inlineStr")
                    t = ET.SubElement(ET.SubElement(cell, "is"), "t")
                    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    t.text = value
                else:
                    ET.SubElement(cell, "v").text = str(value)
        put("xl/worksheets/sheet1.xml", ws)
    return buf.getvalue()


def worksheet_path(z, sheet_name):
    sheets = ET.fromstring(z.read("xl/workbook.xml")).findall(f".//{{{S}}}sheet")
    selected = (
        [s for s in sheets if s.get("name") == sheet_name] if sheet_name else sheets
    )
    if len(selected) != 1:
        raise ValueError("XLSX の対象シートを sheet で一つ指定してください")
    rid = selected[0].attrib[f"{{{R}}}id"]
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    paths = [
        r.attrib["Target"]
        for r in rels
        if r.get("Id") == rid
        and r.get("Type") == R + "/worksheet"
        and r.get("TargetMode") != "External"
    ]
    if len(paths) != 1:
        raise ValueError("ワークシートを特定できません")
    return posixpath.normpath(posixpath.join("xl", paths[0])).lstrip("/")


def read_excel(z, sheet_name):
    def xml(path):
        return ET.fromstring(z.read(path))

    def rich(node):
        return "".join(t.text or "" for t in node.iter(f"{{{S}}}t"))

    target = worksheet_path(z, sheet_name)
    shared = (
        [rich(n) for n in xml("xl/sharedStrings.xml")]
        if "xl/sharedStrings.xml" in z.namelist()
        else []
    )
    rows = []
    columns = set()
    for row in xml(target).findall(f".//{{{S}}}row"):
        cells = {}
        for cell in row.findall(f"{{{S}}}c"):
            key = re.sub(r"\d+$", "", cell.attrib["r"])
            kind = cell.get("t", "n")
            val = cell.findtext(f"{{{S}}}v")
            if kind == "inlineStr":
                val = rich(cell)
            elif kind == "s" and val is not None:
                val = shared[int(val)]
            elif kind not in {"str", "n"}:
                val = None
            cells[key] = val
        if cells:
            columns.update(cells)
            rows.append(cells)
    # A category column can start below an omitted A1. Sort Z before AA.
    keys = sorted(columns, key=lambda key: (len(key), key))
    return [[row.get(key) for key in keys] for row in rows]


def read_rows(path, sheet):
    ext = path.suffix.lower()
    if sheet is not None and ext != ".xlsx":
        raise ValueError("sheet はXLSX専用です")
    if ext == ".xlsx":
        try:
            with ZipFile(path) as z:
                return read_excel(z, sheet)
        except (BadZipFile, KeyError, IndexError, ET.ParseError, RuntimeError) as exc:
            raise ValueError(f"不正なXLSX: {exc}") from exc
    if ext not in {".csv", ".tsv", ".md", ".json"}:
        raise ValueError("対応するデータ形式はCSV/TSV/Markdown/JSON/XLSXです")
    with path.open(encoding="utf-8-sig", newline="") as f:
        if ext == ".json":
            return json.load(f)
        if ext == ".md":
            rows = [
                [s.strip() for s in line.strip().strip("|").split("|")]
                for line in f
                if line.strip()
            ]
            if len(rows) < 2 or not all(re.fullmatch(":?-{3,}:?", v) for v in rows[1]):
                raise ValueError(
                    "Markdownは見出しと区切り行のある単一表を指定してください"
                )
            return rows[:1] + rows[2:]
        return list(csv.reader(f, delimiter="," if ext == ".csv" else "\t"))


def _is_empty_cell(value):
    return value is None or (isinstance(value, str) and not value.strip())


def select(obj, base, *, skip_empty_rows=False):
    is_excel = False
    if ("source" in obj) == ("rows" in obj):
        raise ValueError("rows または source の片方が必要です")
    if "source" in obj:
        if "columns" not in obj:
            raise ValueError("外部データには使用する列を columns で明示してください")
        if not isinstance(obj["source"], str):
            raise ValueError("source はローカルファイル名を指定してください")
        source = base / obj["source"]
        is_excel = source.suffix.lower() == ".xlsx"
        rows = read_rows(source, obj.get("sheet"))
    else:
        if "sheet" in obj:
            raise ValueError("sheet には source が必要です")
        rows = obj["rows"]
    if (
        not isinstance(rows, list)
        or not rows
        or not all(isinstance(r, list) for r in rows)
    ):
        raise ValueError("rows は見出し行を含む二次元配列です")
    header = rows[0]
    if not header or not all(
        (is_excel and v is None) or (isinstance(v, str) and v.strip()) for v in header
    ):
        raise ValueError("列名が空または不正です")
    names = obj.get("columns", header)
    if (
        not isinstance(names, list)
        or not names
        or not all(isinstance(n, str) and header.count(n) == 1 for n in names)
        or len(set(names)) != len(names)
    ):
        raise ValueError("列名の重複または未定義の列があります")
    indices = [header.index(n) for n in names]
    result = []
    for i, row in enumerate(rows, 1):
        if len(row) != len(header):
            raise ValueError(f"{i}行目の列数が一致しません")
        values = [row[j] for j in indices]
        if i > 1 and skip_empty_rows:
            if all(_is_empty_cell(v) for v in values):
                continue
            if any(_is_empty_cell(v) for v in values):
                raise ValueError(f"{i}行目に欠損値または未対応の値があります")
        if any(
            type(v) not in (int, float, str)
            or (isinstance(v, float) and not math.isfinite(v))
            for v in values
        ):
            raise ValueError(f"{i}行目に欠損値または未対応の値があります")
        result.append(values)
    return result
