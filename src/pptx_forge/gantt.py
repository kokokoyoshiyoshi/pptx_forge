"""Expand calendar tasks into grouped, individually editable DrawingML shapes."""

from calendar import monthrange
from datetime import date
from typing import NamedTuple

from .drawing import COMMON, UNITS, fields, number, require, string

SYMBOLS = ("triangle", "star", "diamond", "circle", "square")
DEFAULTS = {"milestone": ("diamond", "007970"), "deadline": ("triangle", "C84828")}


def _day(value):
    try:
        day = date.fromisoformat(string(value))
    except ValueError as exc:
        raise ValueError(f"日付は YYYY-MM-DD で指定してください: {value}") from exc
    require(day.isoformat() == value, "日付は YYYY-MM-DD で指定してください")
    return day.toordinal()


def _ticks(start, stop, unit, tick_step):
    current = start
    while current < stop:
        day = date.fromordinal(current)
        if unit == "month":
            following = (
                date(day.year, day.month + 1, 1).toordinal()
                if day.month < 12
                else date(day.year, 12, 31).toordinal() + 1
            )
            label = f"{day.month}月"
        else:
            following = current + tick_step * (7 if unit == "week" else 1)
            label = f"{day.month}/{day.day}"
        yield current, min(following, stop), label
        current = following


def _event(item, defaults):
    fields(item, {"date", "kind", "symbol", "color"})
    kind = string(item.get("kind", "milestone"))
    require(kind in DEFAULTS, "kind は milestone または deadline です")
    symbol = item.get("symbol", defaults[kind])
    require(symbol in SYMBOLS, f"記号は {', '.join(SYMBOLS)} から選択してください")
    return _day(item.get("date")), kind, symbol, item.get("color", DEFAULTS[kind][1])


def status_values(item):
    progress = item.get("progress")
    if "progress" in item:
        require(0 <= number(progress) <= 100, "progress は0〜100です")
    actual = None
    if "actual" in item:
        data = item["actual"]
        fields(data, {"start", "end"})
        actual = (_day(data.get("start")), _day(data.get("end")))
        require(actual[0] <= actual[1], "実績開始日が終了日より後です")
    return progress, actual


class _Task(NamedTuple):
    key: str
    name: str
    span: tuple[int, int] | None
    color: str
    events: list
    progress: float | None
    actual: tuple[int, int] | None


def _tasks(items, defaults):
    require(isinstance(items, list) and items, "tasks が必要です")
    for index, item in enumerate(items, 1):
        fields(
            item,
            {"id", "name", "start", "end", "color", "markers", "actual", "progress"},
        )
        name = string(item.get("name"))
        key = string(item.get("id", str(index)))
        require(name.strip() and key.strip(), "工程名と ID は空にできません")
        markers = item.get("markers", [])
        require(isinstance(markers, list), "markers は配列です")
        events = [_event(marker, defaults) for marker in markers]
        span = None
        if "start" in item or "end" in item:
            begin, end = _day(item.get("start")), _day(item.get("end"))
            require(begin <= end, f"{name}: 開始日が終了日より後です")
            span = (begin, end)
        progress, actual = status_values(item)
        require(span or actual or events, f"{name}: 期間または記号が必要です")
        yield _Task(
            key, name, span, item.get("color", "2564A4"), events, progress, actual
        )


def _period(obj, tasks, unit):
    dates = []
    for task in tasks:
        dates.extend(task.actual or ())
        dates.extend(task.span or ())
        dates.extend(event[0] for event in task.events)
    start = _day(obj["start"]) if "start" in obj else min(dates)
    stop = _day(obj["end"]) + 1 if "end" in obj else max(dates) + 1
    require(
        start <= min(dates) and max(dates) < stop,
        "表示期間外の工程または記号があります",
    )
    if unit == "week" and "end" not in obj:
        stop = min(date.max.toordinal() + 1, stop + (start - stop) % 7)
    if unit == "month":
        if "start" not in obj:
            start -= date.fromordinal(start).day - 1
        if "end" not in obj:
            last = date.fromordinal(stop - 1)
            stop += monthrange(last.year, last.month)[1] - last.day

    return start, stop


def gantt_shapes(obj, scale):
    fields(
        obj,
        COMMON
        | {
            "legend",
            "today",
            "box",
            "start",
            "end",
            "unit",
            "tick_step",
            "tasks",
            "symbols",
            "font",
            "font_pt",
            "label_width",
            "marker_size",
        },
    )
    unit = obj.get("unit", "week")
    require(unit in ("day", "week", "month"), "unit は day、week、month です")
    tick_step = obj.get("tick_step", 1)
    require(
        type(tick_step) is int
        and tick_step > 0
        and (unit != "month" or tick_step == 1),
        "tick_step は正の整数です。月単位では1のみ指定できます",
    )
    symbols = obj.get("symbols", {})
    fields(symbols, set(DEFAULTS))
    require(all(v in SYMBOLS for v in symbols.values()), "未対応の記号です")
    defaults = {k: v[0] for k, v in DEFAULTS.items()} | symbols
    tasks = list(_tasks(obj.get("tasks"), defaults))
    start, stop = _period(obj, tasks, unit)
    today = _day(obj["today"]) if "today" in obj else None
    show_today = today is not None and start <= today < stop
    compare = any(task.actual for task in tasks)
    progress_column = any(task.progress is not None for task in tasks)
    box = obj.get("box")
    require(isinstance(box, list) and len(box) == 4, "box は4値です")
    x, y, width, height = map(number, box)
    mm = UNITS["mm"] / scale
    font = string(obj.get("font", "Meiryo UI"))
    pt = number(obj.get("font_pt", 14))
    require(1 <= pt <= 4000, "font_pt は1〜4000")
    size = number(obj.get("marker_size", 6 * mm))
    label_width = number(obj.get("label_width", width * 0.24))
    progress_width = (7 + pt * 1.1) * mm if progress_column else 0
    require(label_width > progress_width, "進捗列の幅が不足しています")
    legend = obj.get("legend", False)
    require(type(legend) is bool, "legend は true または false です")
    legend_height = max(size + 3 * mm, (pt * 0.42 + 5) * mm)
    if legend:
        height -= legend_height
        y += legend_height
    row = height / (len(tasks) + 1)
    require(
        0 < size < row and row >= (pt * 0.42 + 2.54) * mm,
        "行が狭すぎます。高さを増やすかページを分けてください",
    )
    left = x + label_width + size / 2
    days = stop - start
    step = (width - label_width - size) / days
    require(label_width > 0 and step * scale >= 1, "ガントチャートの幅が不足しています")
    shapes = []
    prefix = obj["id"]

    def shape(key, kind, bounds, fill, **extra):
        return {
            "id": f"{prefix}.{key}",
            "type": kind,
            "box": bounds,
            "fill": fill,
            "stroke": "none",
            **extra,
        }

    def label(key, title, bounds, **extra):
        return shape(
            key, "textbox", bounds, "none", text=title, font=font, font_pt=pt, **extra
        )

    if legend:
        entries = []
        for task in tasks:
            for _, kind, symbol, paint in task.events:
                if (kind, symbol, paint) not in entries:
                    entries.append((kind, symbol, paint))
        cursor = x + width
        if compare:
            for key, caption, paint in [
                ("actual", "下段 実績", "007970"),
                ("plan", "上段 予定", "2564A4"),
            ]:
                w = (7 + pt * 1.9) * mm
                cursor -= w
                shapes.append(
                    label(
                        "legend." + key,
                        caption,
                        [cursor, y - legend_height, w, legend_height],
                        color=paint,
                        bold=True,
                    )
                )
        for i, (kind, symbol, paint) in enumerate(reversed(entries)):
            caption = "締め切り" if kind == "deadline" else "マイルストーン"
            caption_width = (8 + pt * 0.38 * len(caption)) * mm
            cursor -= caption_width
            shapes.append(
                label(
                    f"legend.{i}.text",
                    caption,
                    [cursor, y - legend_height, caption_width, legend_height],
                    align="left",
                )
            )
            cursor -= size
            shapes.append(
                shape(
                    f"legend.{i}.symbol",
                    symbol,
                    [cursor, y - (legend_height + size) / 2, size, size],
                    paint,
                )
            )
            cursor -= 4 * mm
        require(
            cursor - x >= (6 + pt * 4.7) * mm,
            "凡例の幅が不足しています。記号の種類を減らすか legend を無効にしてください",
        )
        period = f"{date.fromordinal(start)} 〜 {date.fromordinal(stop - 1)}"
        if show_today and today is not None:
            period += f"   ｜ 基準日 {date.fromordinal(today):%m/%d}"
            require(
                cursor - x >= (8 + pt * 8.2) * mm, "基準日と凡例の幅が不足しています"
            )
        shapes.append(
            label(
                "period",
                period,
                [x, y - legend_height, cursor - x, legend_height],
                align="left",
                color="48647D",
            )
        )
    shapes.append(shape("header", "rect", [x, y, width, row], "17365A"))
    shapes.append(
        label(
            "heading",
            "工程",
            [x, y, label_width, row],
            align="left",
            color="FFFFFF",
            bold=True,
        )
    )
    if progress_column:
        shapes.append(
            label(
                "progress",
                "進捗",
                [x + label_width - progress_width, y, progress_width, row],
                color="FFFFFF",
                bold=True,
            )
        )
    for i, (a, b, title) in enumerate(_ticks(start, stop, unit, tick_step)):
        tick_x = left + (a - start) * step
        tick_w = (b - a) * step
        minimum = (5.08 + pt * 0.20 * len(title)) * mm
        # Keep the exact date scale even when a partial edge interval cannot fit text.
        partial = (
            (unit == "week" and b - a < 7 * tick_step)
            or (unit == "day" and b - a < tick_step)
            or (
                unit == "month"
                and b - a
                < monthrange(date.fromordinal(a).year, date.fromordinal(a).month)[1]
            )
        )
        if partial and tick_w < minimum:
            continue
        require(
            tick_w >= minimum,
            f"{title} の目盛り幅が不足しています。期間・表示単位・幅を調整してください",
        )
        shapes.append(
            label(
                f"tick.{i}", title, [tick_x, y, tick_w, row], color="FFFFFF", bold=True
            )
        )
        if i % 2 == 0:
            shapes.append(
                shape(
                    f"band.{i}",
                    "rect",
                    [tick_x, y + row, tick_w, height - row],
                    "F1F5F9",
                )
            )

    for i, (key, name, span, color, events, progress, actual) in enumerate(tasks, 1):
        top = y + i * row
        middle = top + row / 2
        base = f"task.{key}"
        children = [
            label(
                base + ".name",
                name,
                [x, top, label_width - progress_width, row],
                align="left",
            )
        ]
        if progress is not None:
            children.append(
                label(
                    base + ".progress",
                    f"{progress:g}%",
                    [x + label_width - progress_width, top, progress_width, row],
                    bold=True,
                    color="17365A",
                )
            )
        if span:
            begin, end = span
            bar = [
                left + (begin - start) * step,
                middle - row * (0.30 if compare else 0.17),
                (end - begin + 1) * step,
                row * (0.23 if compare else 0.34),
            ]
            children.append(
                shape(
                    base + ".bar",
                    "rect",
                    bar,
                    "2564A4" if compare else color,
                    name=f"{name} 期間",
                )
            )
        if actual:
            a, b = actual
            bounds = [
                left + (a - start) * step,
                middle + row * 0.07,
                (b - a + 1) * step,
                row * 0.23,
            ]
            children.append(
                shape(base + ".actual", "rect", bounds, "007970", name=f"{name} 実績")
            )
        positions = []
        for j, (day, kind, symbol, paint) in enumerate(events, 1):
            center = left + (day - start + 0.5) * step
            require(
                all(abs(center - other) >= size - 1e-8 for other in positions),
                f"{name}: 記号が重なります。別行に分けるか marker_size を小さくしてください",
            )
            positions.append(center)
            bounds = [center - size / 2, middle - size / 2, size, size]
            title = f"{name} {kind} {date.fromordinal(day)}"
            children.append(
                shape(
                    f"{base}.marker.{j}",
                    symbol,
                    bounds,
                    paint,
                    stroke="FFFFFF",
                    line_pt=1,
                    name=title,
                )
            )
        shapes.append(
            {
                "type": "group",
                "id": f"{prefix}.{base}",
                "name": name,
                "children": children,
            }
        )
        shapes.append(
            {
                "type": "route",
                "id": f"{prefix}.rule.{i}",
                "points": [[x, top + row], [x + width, top + row]],
                "stroke": "D9E3EC",
                "line_pt": 0.6,
            }
        )
    if show_today and today is not None:
        pos = left + (today - start + 0.5) * step
        shapes.append(
            {
                "type": "route",
                "id": f"{prefix}.today",
                "points": [[pos, y + row], [pos, y + height]],
                "stroke": "D93737",
                "line_pt": 1.5,
            }
        )
    return shapes
