"""DrawingML charts backed by one embedded workbook per chart."""

import math
from xml.etree import ElementTree as ET

from .data import column, workbook
from .package import C, R, add, solid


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


def chart_part(obj, rows):
    kind = obj.get("kind", "line")
    if kind not in (
        "combo",
        "scatter",
        "line",
        "bar",
        "column",
        "stacked_column",
        "stacked_bar",
    ):
        raise ValueError(f"未対応のグラフ種類 {kind}")
    if not 2 <= len(rows) <= 1048576 or not 2 <= len(rows[0]) <= 256:
        raise ValueError("グラフには見出し、データ行、X列と1〜255系列が必要です")
    scatter = kind == "scatter"
    horizontal = kind.endswith("bar")
    data = [rows[0]]
    for i, row in enumerate(rows[1:], 2):
        if not str(row[0]).strip():
            raise ValueError(f"{i}行目のX値が空です")
        x = numeric(row[0]) if scatter else str(row[0])
        data.append([x] + [numeric(n) for n in row[1:]])
    root = ET.Element(f"{{{C}}}chartSpace")
    add(root, "c:lang", val="ja-JP")
    chart = add(root, "c:chart")
    add(chart, "c:autoTitleDeleted", val=1)
    plot = add(chart, "c:plotArea")
    errors = obj.get("error_y", {})
    names = data[0][1:]
    if (
        not isinstance(errors, dict)
        or not all(
            name in names and isinstance(err, str) and err in names
            for name, err in errors.items()
        )
        or set(errors).intersection(errors.values())
    ):
        raise ValueError("error_y は系列名から誤差列名への対応表です")
    if horizontal and errors:
        raise ValueError("横棒にY誤差は指定できません")
    series_names = [name for name in names if name not in errors.values()]
    secondary = obj.get("line_series", [])
    if kind == "combo":
        if (
            not isinstance(secondary, list)
            or not all(isinstance(v, str) and v in series_names for v in secondary)
            or not 0 < len(set(secondary)) == len(secondary) < len(series_names)
        ):
            raise ValueError(
                "combo は棒と折れ線の両方が必要です。line_series を指定してください"
            )
    elif "line_series" in obj or "right_title" in obj:
        raise ValueError("line_series と right_title は combo 専用です")
    primary = [name for name in series_names if name not in secondary]
    if obj.get("log_y") and any(
        row[data[0].index(n)] <= 0 for n in primary for row in data[1:]
    ):
        raise ValueError("対数軸には正の値が必要です")
    colors = obj.get(
        "colors", ["15599C", "008478", "C86337", "775799", "4C768A", "DBAA29"]
    )
    palette = [c.lstrip("#") for c in colors]
    add_plot(plot, "column" if secondary else kind, data, primary, errors, palette)
    if secondary:
        add_plot(plot, "line", data, secondary, errors, palette, len(primary))
    add_axes(plot, obj, scatter, horizontal)
    if secondary:
        add_axes(plot, obj, False, False, True)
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


def add_plot(plot, kind, data, names, errors, palette, offset=0):
    scatter = kind == "scatter"
    horizontal = kind.endswith("bar")
    bars = horizontal or kind.endswith("column")
    series = add(plot, "c:barChart" if bars else f"c:{kind}Chart")
    stacked = kind.startswith("stacked")
    if bars:
        add(series, "c:barDir", val="bar" if horizontal else "col")
        add(series, "c:grouping", val="stacked" if stacked else "clustered")
    elif scatter:
        add(series, "c:scatterStyle", val="marker")
    else:
        add(series, "c:grouping", val="standard")
    for i, name in enumerate(names, offset):
        index = data[0].index(name)
        ser = add(series, "c:ser")
        add(ser, "c:idx", val=i)
        add(ser, "c:order", val=i)
        reference(add(ser, "c:tx"), index + 1, [name], text=True, title=True)
        props = add(ser, "c:spPr")
        color = palette[i % len(palette)]
        if scatter:
            add(add(props, "a:ln"), "a:noFill")
        else:
            target = props if bars else add(props, "a:ln", w=31750)
            solid(target, color)
        if not bars:
            marker = add(ser, "c:marker")
            add(marker, "c:symbol", val=("circle", "square", "diamond")[i % 3])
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
            add(ser, "c:xVal" if scatter else "c:cat"),
            1,
            [r[0] for r in data[1:]],
            text=not scatter,
        )
        reference(
            add(ser, "c:yVal" if scatter else "c:val"),
            index + 1,
            [r[index] for r in data[1:]],
        )
        if not bars:
            add(ser, "c:smooth", val=0)
    if stacked:
        add(series, "c:overlap", val=100)
    for axis_id in (1, 2):
        add(series, "c:axId", val=axis_id + (2 if offset else 0))


def add_axes(plot, obj, scatter, horizontal, secondary=False):
    for axis_id in (1, 2):
        value = axis_id == 2 or scatter
        axis = add(plot, "c:valAx" if value else "c:catAx")
        add(axis, "c:axId", val=axis_id + (2 if secondary else 0))
        scale = add(axis, "c:scaling")
        if not secondary and axis_id == 2 and obj.get("log_y", False):
            add(scale, "c:logBase", val=10)
        add(scale, "c:orientation", val="minMax")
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
