"""DrawingML charts backed by one embedded workbook per chart."""

import math
from xml.etree import ElementTree as ET

from .data import column, workbook
from .package import CX, C, R, add, solid


def numeric(value):
    try:
        n = float(value)
    except (ValueError, OverflowError) as exc:
        raise ValueError(f"数値が必要です: {value!r}") from exc
    if not math.isfinite(n):
        raise ValueError("グラフに非有限値は使用できません")
    return value if type(value) in (int, float) else n


def reference(parent, j, values, *, text=False, title=False):
    prefix = "str" if text else "num"
    ref = add(parent, "c:" + prefix + "Ref")
    col = column(j)
    addr = f"Data!${col}$1" if title else f"Data!${col}$2:${col}${len(values) + 1}"
    add(ref, "c:f").text = addr
    cache = add(ref, "c:" + prefix + "Cache")
    if not text:
        add(cache, "c:formatCode").text = "General"
    add(cache, "c:ptCount", val=len(values))
    for i, value in enumerate(values):
        add(add(cache, "c:pt", idx=i), "c:v").text = str(value)


ROUND = {"pie", "pie_3d", "doughnut"}
SURFACE = {"surface", "contour"}
XY = {"bubble", "scatter"}
CLASSIC = (
    ROUND
    | SURFACE
    | XY
    | {"line", "line_3d", "radar", "stock", "combo"}
    | {
        prefix + base + suffix
        for prefix in ("", "stacked_", "percent_stacked_")
        for base in ("area", "column", "bar")
        for suffix in ("", "_3d")
    }
)
SCALES = {
    f"{axis}_{key}" for axis in ("x", "y", "right") for key in ("min", "max", "major")
}
OPTIONS = SCALES | {"series", "data_labels", "bin_count", "bin_size", "subtotals"}


def check_options(obj, kind):
    labels = obj.get("data_labels", False)
    if type(labels) is not bool and labels not in ("value", "percent", "both"):
        raise ValueError("data_labels は真偽値、value、percent、both のいずれかです")
    if labels in ("percent", "both") and kind not in ROUND:
        raise ValueError("割合ラベルは円・ドーナツ専用です")
    if labels and kind in SURFACE:
        raise ValueError("等高線・曲面にデータラベルは指定できません")
    if kind != "combo" and {"series", "line_series", "right_title"} & obj.keys():
        raise ValueError("series、line_series、right_title は combo 専用です")
    if kind != "histogram" and {"bin_size", "bin_count"} & obj.keys():
        raise ValueError("bin_size、bin_count は histogram 専用です")
    if kind != "waterfall" and "subtotals" in obj:
        raise ValueError("subtotals は waterfall 専用です")
    no_axes = kind in ROUND | {"treemap", "sunburst"}
    if no_axes and {"x_title", "y_title", "log_y"} & obj.keys():
        raise ValueError("軸のないグラフです")
    for key in SCALES & obj.keys():
        axis, opt = key.split("_")
        v = obj[key]
        if (
            no_axes
            or (axis == "x" and kind not in XY)
            or (axis == "right" and kind != "combo")
        ):
            raise ValueError(f"{key} は数値軸に指定してください")
        if (
            type(v) not in (int, float)
            or not math.isfinite(float(v))
            or (v <= 0 and (opt == "major" or axis == "y" and obj.get("log_y")))
        ):
            raise ValueError(f"{key} の値が不正です")
    for axis in ("x", "y", "right"):
        if obj.get(axis + "_min", -math.inf) >= obj.get(axis + "_max", math.inf):
            raise ValueError("軸の最小値は最大値より小さくしてください")


def groups(obj, names):
    """Group series by chart family and axis, preserving original column order."""
    if obj.get("kind") != "combo":
        return {(obj.get("kind", "line"), False): names}
    if "series" not in obj:
        lines = obj.get("line_series")
        if (
            not isinstance(lines, list)
            or not all(n in names for n in lines)
            or not 0 < len(set(lines)) == len(lines) < len(names)
        ):
            raise ValueError(
                "combo は棒と折れ線の両方が必要です。line_series を指定してください"
            )
        return {
            ("column", False): [n for n in names if n not in lines],
            ("line", True): lines,
        }
    specs = obj["series"]
    if "line_series" in obj or not isinstance(specs, dict) or set(specs) != set(names):
        raise ValueError("series には全系列の種類と軸を指定してください")
    result = {}
    for name in names:
        spec = specs[name]
        if (
            not isinstance(spec, dict)
            or spec.keys() - {"kind", "axis"}
            or spec.get("kind")
            not in ("column", "stacked_column", "line", "area", "stacked_area")
            or spec.get("axis", "left") not in ("left", "right")
        ):
            raise ValueError("series の kind または axis が不正です")
        result.setdefault((spec["kind"], spec.get("axis") == "right"), []).append(name)
    if len(result) < 2 or all(right for _, right in result):
        raise ValueError("combo には主軸と2種類以上の種類・軸の組み合わせが必要です")
    if not any(right for _, right in result) and any(
        k.startswith("right_") for k in obj
    ):
        raise ValueError("右軸の系列がありません")
    return result


def chart_part(obj, rows):
    kind = obj.get("kind", "line")
    if not isinstance(kind, str) or kind not in CLASSIC | EXTENDED.keys():
        raise ValueError(f"未対応のグラフ種類 {kind}")
    if not 2 <= len(rows) <= 1048576 or not 2 <= len(rows[0]) <= 256:
        raise ValueError("グラフには見出し、データ行、X列と1〜255系列が必要です")
    check_options(obj, kind)
    palette = [
        c.lstrip("#")
        for c in obj.get(
            "colors", ["15599C", "008478", "C86337", "775799", "4C768A", "DBAA29"]
        )
    ]
    hierarchy = kind in ("treemap", "sunburst")
    data = [rows[0]]
    for i, row in enumerate(rows[1:], 2):
        split = len(row) - 1 if hierarchy else 1
        if any(not str(x).strip() for x in row[:split]):
            raise ValueError(f"{i}行目のカテゴリが空です")
        cats = [numeric(row[0])] if kind in XY else list(map(str, row[:split]))
        data.append(cats + [numeric(n) for n in row[split:]])
    if kind in EXTENDED:
        return extended_chart(obj, data, palette), workbook(data)
    names = data[0][1:]
    errors = obj.get("error_y", {})
    if (
        not isinstance(errors, dict)
        or not all(
            n in names and isinstance(v, str) and v in names for n, v in errors.items()
        )
        or set(errors).intersection(errors.values())
    ):
        raise ValueError("error_y は系列名から誤差列名への対応表です")
    if errors and kind not in (
        "column",
        "stacked_column",
        "line",
        "scatter",
        "area",
        "combo",
    ):
        raise ValueError("この種類にはY誤差を指定できません")
    names = [n for n in names if n not in errors.values()]
    if kind in ROUND:
        if kind != "doughnut" and len(names) != 1:
            raise ValueError("円グラフには1系列を指定してください")
        for j in range(1, len(names) + 1):
            values = [r[j] for r in data[1:]]
            if min(values) < 0 or max(values) == 0:
                raise ValueError("円・ドーナツには非負で合計が正の値が必要です")
    if kind == "bubble":
        if len(names) != 2 or any(r[2] <= 0 for r in data[1:]):
            raise ValueError("bubble は X、Y、正のサイズの3列です")
        names = names[:1]
    if kind == "stock" and (
        len(names) not in (3, 4)
        or any(
            not r[-2] <= r[-1] <= r[-3]
            or len(names) == 4
            and not r[-2] <= r[1] <= r[-3]
            for r in data[1:]
        )
    ):
        raise ValueError("stock は日付、任意の始値、高値、安値、終値の順です")
    if kind in SURFACE and (len(names) < 2 or len(data) < 3):
        raise ValueError("曲面と等高線には2行2系列以上の数値が必要です")
    plots = groups(obj, names)
    if obj.get("log_y") and any(
        row[data[0].index(n)] <= 0
        for (_, right), group in plots.items()
        if not right
        for n in group
        for row in data[1:]
    ):
        raise ValueError("対数軸には正の値が必要です")
    root = ET.Element(f"{{{C}}}chartSpace")
    add(root, "c:lang", val="ja-JP")
    chart = add(root, "c:chart")
    add(chart, "c:autoTitleDeleted", val=1)
    if kind.endswith("_3d") or kind in SURFACE:
        view = add(chart, "c:view3D")
        add(view, "c:rotX", val=90 if kind == "contour" else 25)
        add(view, "c:rotY", val=0 if kind == "contour" else 20)
        add(view, "c:rAngAx", val=1)
    plot = add(chart, "c:plotArea")
    offset = 0
    for (family, right), group in plots.items():
        add_plot(
            plot,
            family,
            data,
            group,
            errors,
            palette,
            offset,
            right,
            obj.get("data_labels"),
        )
        offset += len(group)
    if kind not in ROUND:
        add_axes(plot, obj, kind in XY, kind.removesuffix("_3d").endswith("bar"))
        if any(right for _, right in plots):
            add_axes(plot, obj, False, False, True)
        if kind.endswith("_3d") or kind in SURFACE:
            axis = add(plot, "c:serAx")
            add(axis, "c:axId", val=5)
            add(add(axis, "c:scaling"), "c:orientation", val="minMax")
            add(axis, "c:axPos", val="b")
            add(axis, "c:crossAx", val=2)
    if obj.get("legend") != "none":
        legend = add(chart, "c:legend")
        add(legend, "c:legendPos", val=obj.get("legend", "b"))
        add(legend, "c:overlay", val=0)
    add(chart, "c:plotVisOnly", val=1)
    tx = add(root, "c:txPr")
    add(tx, "a:bodyPr")
    add(tx, "a:lstStyle")
    defaults = add(
        add(add(tx, "a:p"), "a:pPr"), "a:defRPr", sz=round(obj.get("font_pt", 16) * 100)
    )
    for script in ("latin", "ea"):
        add(defaults, "a:" + script, typeface=obj.get("font", "Meiryo UI"))
    external = add(root, "c:externalData")
    external.set(f"{{{R}}}id", "rId1")
    add(external, "c:autoUpdate", val=0)
    return root, workbook(data)


def add_plot(plot, kind, data, names, errors, palette, offset, right, labels):
    depth = kind.endswith("_3d")
    base = kind.removesuffix("_3d")
    family = base.split("_")[-1]
    bars = family in ("bar", "column")
    xy = kind in XY
    tag = "bar" if bars else "surface" if kind in SURFACE else family
    if depth or kind == "surface":
        tag += "3D"
    series = add(plot, f"c:{tag}Chart")
    stacked = "stacked" in kind
    if bars:
        add(series, "c:barDir", val="bar" if family == "bar" else "col")
    if bars or family in ("line", "area"):
        grouping = (
            "percentStacked"
            if kind.startswith("percent")
            else "stacked"
            if stacked
            else "clustered"
            if bars
            else "standard"
        )
        add(series, "c:grouping", val=grouping)
    elif kind == "scatter":
        add(series, "c:scatterStyle", val="marker")
    elif kind == "radar":
        add(series, "c:radarStyle", val="marker")
    elif kind in ROUND:
        add(series, "c:varyColors", val=1)
    elif kind in SURFACE:
        add(series, "c:wireframe", val=0)
    for i, name in enumerate(names, offset):
        index = data[0].index(name)
        ser = add(series, "c:ser")
        add(ser, "c:idx", val=i)
        add(ser, "c:order", val=i)
        reference(add(ser, "c:tx"), index + 1, [name], text=True, title=True)
        color = palette[i % len(palette)]
        if kind in ROUND:
            for j in range(len(data) - 1):
                point = add(ser, "c:dPt")
                add(point, "c:idx", val=j)
                solid(add(point, "c:spPr"), palette[j % len(palette)])
        elif kind not in SURFACE:
            props = add(ser, "c:spPr")
            if kind in ("stock", "scatter"):
                add(add(props, "a:ln"), "a:noFill")
            elif kind in ("line", "radar"):
                solid(add(props, "a:ln", w=31750), color)
            else:
                solid(props, color)
        if kind in ("line", "scatter", "radar", "stock"):
            marker = add(ser, "c:marker")
            symbol = ("circle", "square", "diamond")[i % 3]
            if kind == "stock":
                symbol = "dot" if name == names[-1] else "none"
            add(marker, "c:symbol", val=symbol)
            add(marker, "c:size", val=8)
            solid(add(marker, "c:spPr"), color)
        if name in errors:
            err_index = data[0].index(errors[name])
            values = [row[err_index] for row in data[1:]]
            if min(values) < 0:
                raise ValueError("誤差は非負の値を指定してください")
            err = add(ser, "c:errBars")
            add(err, "c:errDir", val="y")
            add(err, "c:errBarType", val="both")
            add(err, "c:errValType", val="cust")
            for direction in ("plus", "minus"):
                reference(add(err, "c:" + direction), err_index + 1, values)
        reference(
            add(ser, "c:xVal" if xy else "c:cat"),
            1,
            [r[0] for r in data[1:]],
            text=not xy,
        )
        reference(
            add(ser, "c:yVal" if xy else "c:val"),
            index + 1,
            [r[index] for r in data[1:]],
        )
        if kind == "bubble":
            reference(add(ser, "c:bubbleSize"), 3, [r[2] for r in data[1:]])
        if kind in ("line", "scatter"):
            add(ser, "c:smooth", val=0)
    if labels:
        dl = add(series, "c:dLbls")
        add(dl, "c:showVal", val=int(labels != "percent"))
        if kind in ROUND:
            add(dl, "c:showPercent", val=int(labels in ("percent", "both")))
    if kind == "stock":
        add(series, "c:hiLowLines")
        if len(names) == 4:
            updown = add(series, "c:upDownBars")
            add(updown, "c:upBars")
            add(updown, "c:downBars")
    if kind == "doughnut":
        add(series, "c:holeSize", val=50)
    if kind in ROUND:
        return
    if bars and stacked and not depth:
        add(series, "c:overlap", val=100)
    for axis_id in (1, 2):
        add(series, "c:axId", val=axis_id + (2 if right else 0))
    if depth or kind in SURFACE:
        add(series, "c:axId", val=5)


def add_axes(plot, obj, scatter, horizontal, secondary=False):
    for axis_id in (1, 2):
        value = axis_id == 2 or scatter
        axis = add(plot, "c:valAx" if value else "c:catAx")
        add(axis, "c:axId", val=axis_id + (2 if secondary else 0))
        scale = add(axis, "c:scaling")
        if not secondary and axis_id == 2 and obj.get("log_y", False):
            add(scale, "c:logBase", val=10)
        add(scale, "c:orientation", val="minMax")
        prefix = "right" if secondary and value else "y" if axis_id == 2 else "x"
        for bound in ("max", "min"):
            if prefix + "_" + bound in obj:
                add(scale, "c:" + bound, val=obj[prefix + "_" + bound])
        add(axis, "c:delete", val=int(secondary and axis_id == 1))
        add(
            axis,
            "c:axPos",
            val="r"
            if secondary and value
            else "l"
            if (axis_id == 2) != horizontal
            else "b",
        )
        if axis_id == 2 and not secondary and obj.get("gridlines", True):
            add(axis, "c:majorGridlines")
        title = obj.get("x_title" if axis_id == 1 else "y_title")
        if secondary:
            title = obj.get("right_title") if value else None
        if title:
            rich = add(add(add(axis, "c:title"), "c:tx"), "c:rich")
            add(rich, "a:bodyPr")
            add(rich, "a:lstStyle")
            add(add(add(rich, "a:p"), "a:r"), "a:t").text = title
        add(axis, "c:tickLblPos", val="nextTo")
        add(axis, "c:crossAx", val=3 - axis_id + (2 if secondary else 0))
        add(axis, "c:crosses", val="max" if secondary and value else "autoZero")
        if axis_id == 2 and not scatter:
            add(axis, "c:crossBetween", val="between")
        if value and prefix + "_major" in obj:
            add(axis, "c:majorUnit", val=obj[prefix + "_major"])


# Office 2016 ChartEx uses dimensions shared through dataId, not c:ser caches.
EXTENDED = {
    "histogram": "clusteredColumn",
    "box_whisker": "boxWhisker",
    "waterfall": "waterfall",
    "treemap": "treemap",
    "sunburst": "sunburst",
}


def dimension(block, rows, first, last, text):
    dim = add(
        block, "cx:strDim" if text else "cx:numDim", type="cat" if text else "val"
    )
    add(
        dim, "cx:f", dir="col"
    ).text = f"Data!${column(first + 1)}$2:${column(last + 1)}${len(rows)}"
    # Cache levels from leaf to root, just as in a multi-level category axis.
    for j in range(last, first - 1, -1):
        lvl = add(dim, "cx:lvl", ptCount=len(rows) - 1)
        if not text:
            lvl.set("formatCode", "General")
        for i, row in enumerate(rows[1:]):
            add(lvl, "cx:pt", idx=i).text = str(row[j])


def extended_layout(series, obj, count):
    kind = obj["kind"]
    layout = add(series, "cx:layoutPr")
    if kind == "histogram":
        bins = add(layout, "cx:binning", intervalClosed="r")
        if "bin_count" in obj and "bin_size" in obj:
            raise ValueError("bin_count と bin_size は併用できません")
        if "bin_count" in obj:
            n = obj["bin_count"]
            if type(n) is not int or not 1 <= n <= 65536:
                raise ValueError("bin_count は1〜65536の整数です")
            add(bins, "cx:binCount").text = str(n)
        elif "bin_size" in obj:
            width = obj["bin_size"]
            if (
                type(width) not in (float, int)
                or not math.isfinite(width)
                or width <= 0
            ):
                raise ValueError("bin_size は正の数です")
            add(bins, "cx:binSize").text = str(width)
    elif kind == "waterfall":
        add(layout, "cx:visibility", connectorLines=1)
        indices = obj.get("subtotals", [])
        if (
            not isinstance(indices, list)
            or any(type(i) is not int or not 0 <= i < count for i in indices)
            or len(set(indices)) != len(indices)
        ):
            raise ValueError("subtotals は0始まりの重複しないデータ行番号です")
        if indices:
            totals = add(layout, "cx:subtotals")
            for i in sorted(indices):
                add(totals, "cx:idx", val=i)
    elif kind == "box_whisker":
        add(layout, "cx:visibility", meanMarker=1, outliers=1)
        add(layout, "cx:statistics", quartileMethod="exclusive")
    elif kind == "treemap":
        add(layout, "cx:parentLabelLayout", val="banner")


def extended_chart(obj, rows, palette):
    kind = obj["kind"]
    hierarchy = kind in ("treemap", "sunburst")
    if obj.get("error_y") or obj.get("log_y"):
        raise ValueError("拡張グラフに誤差と対数軸は指定できません")
    if hierarchy and any(row[-1] <= 0 for row in rows[1:]):
        raise ValueError("階層グラフの値は正にしてください")
    if kind in ("histogram", "waterfall") and len(rows[0]) != 2:
        raise ValueError("行名と数値の2列が必要です")
    root = ET.Element(f"{{{CX}}}chartSpace")
    source = add(root, "cx:chartData")
    add(source, "cx:externalData").set(f"{{{R}}}id", "rId1")
    chart = add(root, "cx:chart")
    plot = add(chart, "cx:plotArea")
    region = add(plot, "cx:plotAreaRegion")
    last = len(rows[0]) - 1
    for i, j in enumerate(range(last if hierarchy else 1, last + 1)):
        block = add(source, "cx:data", id=i)
        if kind != "histogram":
            dimension(block, rows, 0, last - 1 if hierarchy else 0, True)
        dimension(block, rows, j, j, False)
        series = add(region, "cx:series", layoutId=EXTENDED[kind], formatIdx=i)
        title = add(add(series, "cx:tx"), "cx:txData")
        add(title, "cx:f").text = f"Data!${column(j + 1)}$1"
        add(title, "cx:v").text = rows[0][j]
        if kind in ("box_whisker", "histogram"):
            solid(add(series, "cx:spPr"), palette[i % len(palette)])
        if obj.get("data_labels") or hierarchy:
            labels = add(series, "cx:dataLabels")
            add(
                labels,
                "cx:visibility",
                categoryName=int(hierarchy),
                value=int(bool(obj.get("data_labels"))),
            )
        add(series, "cx:dataId", val=i)
        extended_layout(series, obj, len(rows) - 1)
        if not hierarchy:
            for axis_id in (0, 1):
                add(series, "cx:axisId").text = str(axis_id)
    if not hierarchy:
        for i in (0, 1):
            axis = add(plot, "cx:axis", id=i)
            scale = add(axis, "cx:valScaling" if i else "cx:catScaling")
            if i:
                for key, attr in (
                    ("y_min", "min"),
                    ("y_max", "max"),
                    ("y_major", "majorUnit"),
                ):
                    if key in obj:
                        scale.set(attr, str(obj[key]))
            title_text = obj.get("y_title" if i else "x_title")
            if title_text:
                tx = add(add(axis, "cx:title"), "cx:tx")
                add(add(tx, "cx:txData"), "cx:v").text = title_text
            if i and obj.get("gridlines", True):
                add(axis, "cx:majorGridlines")
            add(axis, "cx:tickLabels")
    if obj.get("legend") != "none":
        add(chart, "cx:legend", pos=obj.get("legend", "b"), align="ctr", overlay=0)
    text = add(root, "cx:txPr")
    add(text, "a:bodyPr")
    add(text, "a:lstStyle")
    defaults = add(
        add(add(text, "a:p"), "a:pPr"),
        "a:defRPr",
        sz=round(obj.get("font_pt", 16) * 100),
    )
    for script in ("latin", "ea"):
        add(defaults, "a:" + script, typeface=obj.get("font", "Meiryo UI"))
    return root
