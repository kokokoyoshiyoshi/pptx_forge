"""Edit existing chart caches and the corresponding embedded worksheet cells."""

import math
import posixpath
import re
from collections import Counter, defaultdict
from io import BytesIO
from xml.dom import minidom
from xml.etree import ElementTree as ET
from xml.parsers.expat import ExpatError
from zipfile import BadZipFile, ZipFile

from .data import S, column, worksheet_path
from .drawing import require, string
from .package import CX, CX_REL, C, R
from .template import _relationships

RANGE = re.compile(
    r"(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})"
    r"(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?"
)


def set_text(node, value):
    while node.firstChild:
        node.removeChild(node.firstChild)
    node.appendChild(node.ownerDocument.createTextNode(value))


def _one(nodes):
    if len(nodes) != 1:
        raise ValueError("グラフの参照またはデータを一意に特定できません")
    return nodes[0]


def text_content(node):
    return "".join(
        n.data
        for n in node.childNodes
        if n.nodeType in (n.TEXT_NODE, n.CDATA_SECTION_NODE)
    )


def _column_index(letters):
    result = 0
    for letter in letters:
        result = result * 26 + ord(letter) - ord("A") + 1
    return result


def _target(parts, path, ref, kind):
    rid = ref.getAttributeNS(R, "id")
    relation, target = _relationships(parts, path)[rid]
    require(relation == kind and target in parts, "グラフの内部参照が不正です")
    return target


def _cache_columns(formula, width):
    parent = formula.parentNode
    ns = formula.namespaceURI
    tag = parent.localName
    if ns == CX and tag == "txData":
        require(width == 1, "系列名には単一セルを指定してください")
        yield False, [(0, _one(parent.getElementsByTagNameNS(CX, "v")))]
        return
    if ns == CX and tag in ("numDim", "strDim"):
        levels = list(reversed(parent.getElementsByTagNameNS(CX, "lvl")))
        require(formula.getAttribute("dir") == "col", "列方向の参照が必要です")
    elif ns == C and tag in ("strRef", "numRef"):
        levels = parent.getElementsByTagNameNS(C, tag[:-3] + "Cache")
    else:
        raise ValueError("未対応のグラフ参照です")
    require(len(levels) == width, "グラフの参照列数が一致しません")
    for level in levels:
        points = []
        for point in level.getElementsByTagNameNS(ns, "pt"):
            value = point if ns == CX else _one(point.getElementsByTagNameNS(C, "v"))
            points.append((int(point.getAttribute("idx")), value))
        yield tag.startswith("num"), points


class ChartData:
    def __init__(self, parts, slide_path, shape):
        refs = [
            ref for ns in (C, CX) for ref in shape.getElementsByTagNameNS(ns, "chart")
        ]
        ref = _one(refs)
        ns = ref.namespaceURI
        kind = CX_REL if ns == CX else R + "/chart"
        self.path = _target(parts, slide_path, ref, kind)
        self.ref_id = ref.getAttributeNS(R, "id")
        self.doc = minidom.parseString(parts[self.path])
        self.sheet = None
        self.nodes = defaultdict(list)
        self.values = {}
        for formula in self.doc.getElementsByTagNameNS(ns, "f"):
            match = RANGE.fullmatch(text_content(formula))
            if not match:
                raise ValueError("グラフには同じシートのセル範囲を指定してください")
            quoted, plain, first, top, last, bottom = match.groups()
            sheet = quoted.replace("''", "'") if quoted else plain
            require(self.sheet in (None, sheet), "複数シートのグラフは未対応です")
            self.sheet = sheet
            left = _column_index(first)
            width = _column_index(last or first) - left + 1
            height = int(bottom or top) - int(top) + 1
            for j, (numeric, points) in enumerate(_cache_columns(formula, width)):
                require(
                    len(points) == height
                    and {i for i, _ in points} == set(range(height)),
                    "グラフの参照範囲とデータ点が一致しません",
                )
                for index, node in points:
                    address = column(left + j) + str(int(top) + index)
                    value = float(text_content(node)) if numeric else text_content(node)
                    require(
                        isinstance(value, str) or math.isfinite(value),
                        "グラフに非有限値は使用できません",
                    )
                    require(
                        self.values.get(address, value) == value,
                        "グラフ内の値が競合しています",
                    )
                    self.values[address] = value
                    self.nodes[address].append(node)
        require(self.values, "更新できるグラフデータがありません")

    def update(self, parts, changes):
        external = _one(self.doc.getElementsByTagNameNS("*", "externalData"))
        book = _target(parts, self.path, external, R + "/package")
        require(book.lower().endswith(".xlsx"), "埋め込み XLSX が必要です")
        _check_owners(parts, self.path, book)
        for address, value in changes.items():
            require(address in self.values, f"グラフの参照範囲外です: {address}")
            if isinstance(self.values[address], str):
                require(
                    string(value).strip() and "\r" not in value,
                    "項目名・系列名が不正です",
                )
            else:
                require(
                    type(value) in (int, float) and math.isfinite(value),
                    f"{address} には数値が必要です",
                )
            for node in self.nodes[address]:
                set_text(node, str(value))
        _validate_series(self.doc)
        parts[book] = _update_book(parts[book], self.sheet, self.values, changes)
        parts[self.path] = self.doc.toxml(encoding="utf-8")


def _check_owners(parts, chart, book):
    counts = Counter()
    for path, raw in parts.items():
        if not path.endswith(".rels"):
            continue
        directory = posixpath.dirname(posixpath.dirname(path))
        for rel in ET.fromstring(raw):
            if rel.get("TargetMode") != "External":
                target = posixpath.join(directory, rel.attrib["Target"])
                counts[posixpath.normpath(target).lstrip("/")] += 1
    require(
        counts[chart] == counts[book] == 1, "共有グラフ・共有ブックは更新できません"
    )


def _read_cell(cell, shared):
    kind = cell.getAttribute("t")
    if kind == "inlineStr":
        return "".join(text_content(t) for t in cell.getElementsByTagNameNS(S, "t"))
    value = text_content(_one(cell.getElementsByTagNameNS(S, "v")))
    if kind == "s":
        index = int(value)
        require(0 <= index < len(shared), "共有文字列の参照が不正です")
        return shared[index]
    if kind == "str":
        return value
    require(kind in ("", "n"), "未対応の XLSX セル型です")
    return float(value)


def _update_book(raw, sheet, values, changes):
    output = BytesIO()
    with ZipFile(BytesIO(raw)) as archive:
        names = archive.namelist()
        require(len(names) == len(set(names)), "XLSX の部品が重複しています")
        path = worksheet_path(archive, sheet)
        doc = minidom.parseString(archive.read(path))
        shared = []
        if "xl/sharedStrings.xml" in names:
            strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared = [
                "".join(t.text or "" for t in item.iter(f"{{{S}}}t"))
                for item in strings
            ]
        seen = set()
        for cell in doc.getElementsByTagNameNS(S, "c"):
            address = cell.getAttribute("r")
            if address not in values:
                continue
            require(address not in seen, "XLSX のセルが重複しています")
            seen.add(address)
            require(not cell.getElementsByTagNameNS(S, "f"), "数式セルは更新できません")
            if address not in changes:
                require(
                    _read_cell(cell, shared) == values[address],
                    f"グラフと XLSX の値が一致しません: {address}",
                )
                continue
            value = changes[address]
            if isinstance(value, str):
                _write_label(doc, cell, value)
            else:
                require(cell.getAttribute("t") in ("", "n"), "数値セルが必要です")
                set_text(_one(cell.getElementsByTagNameNS(S, "v")), str(value))
        require(seen == values.keys(), "XLSX に対象セルがありません")
        with ZipFile(output, "w") as dest:
            for entry in archive.infolist():
                data = (
                    doc.toxml(encoding="utf-8")
                    if entry.filename == path
                    else archive.read(entry)
                )
                dest.writestr(entry, data)
    return output.getvalue()


def _write_label(doc, cell, value):
    kind = cell.getAttribute("t")
    if kind == "inlineStr":
        node = _one(cell.getElementsByTagNameNS(S, "t"))
    elif kind in ("s", "str"):
        # Use a local literal so other cells sharing the old string keep their text.
        prefix = cell.prefix + ":" if cell.prefix else ""
        inline = doc.createElementNS(S, prefix + "is")
        node = inline.appendChild(doc.createElementNS(S, prefix + "t"))
        cell.replaceChild(inline, _one(cell.getElementsByTagNameNS(S, "v")))
        cell.setAttribute("t", "inlineStr")
    else:
        raise ValueError("文字列セルが必要です")
    node.setAttribute("xml:space", "preserve")
    set_text(node, value)


def _numbers(parent):
    return [float(text_content(v)) for v in parent.getElementsByTagNameNS(C, "v")]


def _validate_series(doc):
    for tag in ("pieChart", "pie3DChart", "doughnutChart"):
        for plot in doc.getElementsByTagNameNS(C, tag):
            for values in plot.getElementsByTagNameNS(C, "val"):
                numbers = _numbers(values)
                require(
                    numbers and min(numbers) >= 0 and max(numbers) > 0,
                    "円・ドーナツの値が不正です",
                )
    for size in doc.getElementsByTagNameNS(C, "bubbleSize"):
        require(all(v > 0 for v in _numbers(size)), "バブルサイズは正にしてください")
    for err in doc.getElementsByTagNameNS(C, "errBars"):
        require(all(v >= 0 for v in _numbers(err)), "誤差は非負の値を指定してください")
    for stock in doc.getElementsByTagNameNS(C, "stockChart"):
        columns = []
        for series in stock.getElementsByTagNameNS(C, "val"):
            points = sorted(
                series.getElementsByTagNameNS(C, "pt"),
                key=lambda p: int(p.getAttribute("idx")),
            )
            columns.append([_one(_numbers(point)) for point in points])
        require(len(columns) in (3, 4), "株価の系列数が不正です")
        for row in zip(*columns, strict=True):
            high, low, close = row[-3:]
            require(
                low <= close <= high and (len(row) == 3 or low <= row[0] <= high),
                "株価の範囲が不正です",
            )
    if any(
        s.getAttribute("layoutId") in ("treemap", "sunburst")
        for s in doc.getElementsByTagNameNS(CX, "series")
    ):
        for dimension in doc.getElementsByTagNameNS(CX, "numDim"):
            points = dimension.getElementsByTagNameNS(CX, "pt")
            require(
                all(float(text_content(p)) > 0 for p in points),
                "階層グラフの値は正にしてください",
            )
    log_axes = {
        _one(axis.getElementsByTagNameNS(C, "axId")).getAttribute("val")
        for axis in doc.getElementsByTagNameNS(C, "valAx")
        if axis.getElementsByTagNameNS(C, "logBase")
    }
    if log_axes:
        for series in doc.getElementsByTagNameNS(C, "ser"):
            axes = series.parentNode.getElementsByTagNameNS(C, "axId")
            if len(axes) < 2 or axes[1].getAttribute("val") not in log_axes:
                continue
            for tag in ("val", "yVal"):
                for data in series.getElementsByTagNameNS(C, tag):
                    require(
                        all(v > 0 for v in _numbers(data)), "対数軸には正の値が必要です"
                    )


def read_chart(parts, path, node):
    try:
        return ChartData(parts, path, node)
    except (KeyError, ET.ParseError, ExpatError, OverflowError) as exc:
        raise ValueError("グラフの参照または XML が不正です") from exc


def update_chart(parts, path, node, changes):
    try:
        chart = read_chart(parts, path, node)
        refs = node.ownerDocument.getElementsByTagNameNS("*", "chart")
        require(
            sum(ref.getAttributeNS(R, "id") == chart.ref_id for ref in refs) == 1,
            "共有グラフは更新できません",
        )
        chart.update(parts, changes)
    except (
        KeyError,
        BadZipFile,
        RuntimeError,
        ET.ParseError,
        ExpatError,
        OverflowError,
    ) as exc:
        raise ValueError("グラフの埋め込みブックを更新できません") from exc
