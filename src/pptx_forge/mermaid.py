"""Convert a date-only subset of Mermaid Gantt into editable slide specs."""

import re
from datetime import date, timedelta
from itertools import pairwise

from .drawing import fields, require
from .gantt import _day, status_values

DAY = timedelta(days=1)
COLORS = {"crit": "C84828", "active": "007970", "done": "718598"}


def _date(value):
    return date.fromordinal(_day(value))


def _schedule(lines, dependencies):
    section = ""
    previous = None
    intervals = {}
    for line_no, line in lines:
        if line.startswith("section "):
            section = line[8:].strip()
            continue
        if line.startswith(
            (
                "dateFormat ",
                "title ",
                "axisFormat ",
                "tickInterval ",
                "todayMarker ",
                "weekday ",
            )
        ):
            if line.startswith("dateFormat "):
                require(
                    line.split()[1:] == ["YYYY-MM-DD"],
                    f"{line_no}行目: dateFormat は YYYY-MM-DD のみ対応",
                )
            continue
        try:
            name, sep, metadata = line.partition(":")
            require(sep and name.strip(), f"未対応の構文です: {line}")
            parts = [p.strip() for p in metadata.split(",")]
            tags = set()
            while parts and parts[0] in (*COLORS, "milestone"):
                tags.add(parts.pop(0))
            require(1 <= len(parts) <= 3 and all(parts), "工程の指定を確認してください")
            key = parts.pop(0) if len(parts) == 3 else f"task{len(intervals) + 1}"
            require(
                not any(c.isspace() for c in key) and key not in intervals,
                f"工程 ID が不正または重複しています: {key}",
            )
            finish = parts.pop()
            if not parts:
                if previous is None:
                    raise ValueError("最初の工程には開始日が必要です")
                dependencies[key] = [next(reversed(intervals))]
                start = previous
            elif parts[0].startswith("after "):
                dependencies[key] = parts[0].split()[1:]
                start = max(intervals[k][1] for k in dependencies[key])
            else:
                start = _date(parts[0])
            duration = re.fullmatch(r"([0-9]+)([dw])", finish)
            if duration:
                stop = start + timedelta(
                    days=int(duration[1]) * (7 if duration[2] == "w" else 1)
                )
            elif finish.startswith("until "):
                stop = intervals[finish[6:].strip()][0]
            else:
                stop = _date(finish)
            require(
                stop > start or (stop == start and "milestone" in tags),
                "期間は正の長さが必要です",
            )
        except KeyError as exc:
            raise ValueError(f"{line_no}行目: 未定義の工程 ID {exc}") from exc
        except (ValueError, OverflowError) as exc:
            raise ValueError(f"{line_no}行目: {exc}") from exc
        intervals[key] = start, stop
        previous = stop
        label = f"{section} / {name.strip()}" if section else name.strip()
        yield key, label, start, stop, tags


def _windows(value):
    require(
        re.fullmatch(r"[0-9]{4}-[0-9]{2}", value), "開始月は YYYY-MM で指定してください"
    )
    first = _date(value + "-01")
    require(first.year < 9999, "開始年は9998年までです")
    months = []
    for offset in range(13):
        years, month = divmod(first.month - 1 + offset, 12)
        months.append(date(first.year + years, month + 1, 1))
    yield "年間", months[0], months[12] - DAY, "month", 1
    for i in range(4):
        yield f"第{i + 1}四半期", months[i * 3], months[i * 3 + 3] - DAY, "week", 2
    for current, following in pairwise(months):
        yield f"{current.year}年{current.month}月", current, following - DAY, "day", 3


def convert_gantt(
    text,
    *,
    start=None,
    end=None,
    unit=None,
    symbols=None,
    start_month=None,
    status=None,
    today=None,
    delays=False,
):
    """Resolve dependencies before clipping to an inclusive calendar window."""
    lines = [
        (i, s.strip())
        for i, s in enumerate(text.splitlines(), 1)
        if s.strip() and not s.lstrip().startswith("%%")
    ]
    if lines and lines[0][1] == "```mermaid" and lines[-1][1] == "```":
        lines = lines[1:-1]
    require(lines and lines[0][1] == "gantt", "先頭に gantt が必要です")
    title = next((s[6:].strip() for _, s in lines if s.startswith("title ")), "工程表")
    dependencies = {}
    schedule = list(_schedule(lines[1:], dependencies))
    if delays:
        require(status, "--delays には工程の進捗を含む --status が必要です")
        if today is None:
            today = date.today().isoformat()
    reports = {}
    if status is not None:
        fields(status, {k for k, _, _, _, tags in schedule if "milestone" not in tags})
        for key, item in status.items():
            fields(item, {"progress", "actual"})
            reports[key] = status_values(item)
    if today is not None:
        _date(today)
    if start_month is not None:
        require(
            start is None and end is None and unit is None,
            "--start-month は --start、--end、--unit と併用できません",
        )
        slides = []
        for label, first, last, scale, step in _windows(start_month):
            slides.extend(
                _slides(
                    schedule,
                    f"{label}｜{title}",
                    first,
                    last,
                    scale,
                    symbols,
                    step,
                    reports,
                    today,
                )
            )
    else:
        first = _date(start) if start is not None else None
        last = _date(end) if end is not None else None
        slides = _slides(schedule, title, first, last, unit, symbols, 1, reports, today)
    require(slides, "表示期間内に工程または記号がありません")
    if delays:
        slides.extend(_delay_slides(schedule, dependencies, reports, _date(today)))
    return {"version": 1, "slides": slides}


def _slides(schedule, title, start, end, unit, symbols, step, reports, today):
    lower = start or date.min
    upper = end or date.max
    require(lower <= upper, "表示開始日が終了日より後です")
    tasks = []
    dates = []
    for key, name, begin, stop, tags in schedule:
        task = {"id": key, "name": name}
        if "milestone" in tags:
            point = begin + (stop - begin) / 2
            if not lower <= point <= upper:
                continue
            kind = "deadline" if "crit" in tags else "milestone"
            task["markers"] = [{"date": point.isoformat(), "kind": kind}]
            dates.append(point)
        else:
            first, last = max(lower, begin), min(upper, stop - DAY)
            progress, actual = reports.get(key, (None, None))
            if progress is not None:
                task["progress"] = progress
            if actual:
                a = max(lower, date.fromordinal(actual[0]))
                b = min(upper, date.fromordinal(actual[1]))
                if a <= b:
                    task["actual"] = {"start": a.isoformat(), "end": b.isoformat()}
                    dates.extend([a, b])
            if first <= last:
                task.update(start=first.isoformat(), end=last.isoformat())
                dates.extend([first, last])
            elif "actual" not in task:
                continue
            for tag, color in COLORS.items():
                if tag in tags:
                    task["color"] = color
                    break
        tasks.append(task)
    if not tasks:
        return []
    lower = lower if start is not None else min(dates)
    upper = upper if end is not None else max(dates)
    days = (upper - lower).days + 1
    chart = {
        "type": "gantt",
        "id": "plan",
        "box": [16, 25, 306, 150],
        "legend": True,
        "label_width": 75,
        "marker_size": 7,
        "unit": unit or ("day" if days <= 11 else "week" if days <= 77 else "month"),
        "start": lower.isoformat(),
        "end": upper.isoformat(),
        "symbols": symbols or {},
    }
    if today is not None:
        chart["today"] = today
    if step != 1:
        chart["tick_step"] = step
        chart["box"] = [16, 25, 306, min(150, 12 + 20 * (len(tasks) + 1))]
    slides = []
    for i in range(0, len(tasks), 15):
        heading = {
            "type": "textbox",
            "id": "title",
            "box": [14, 7, 310, 17],
            "text": title,
            "font_pt": 27,
            "bold": True,
            "align": "left",
        }
        slides.append({"objects": [heading, {**chart, "tasks": tasks[i : i + 15]}]})
    return slides


def _delay_rows(schedule, dependencies, reports, as_of):
    """Propagate finish boundaries, respecting actual starts and available slack."""
    finishes = {}
    names = {}
    rows = []
    for key, name, start, stop, tags in schedule:
        names[key] = name
        progress, actual = reports.get(key, (None, None))
        require(
            not actual or actual[1] <= as_of.toordinal(),
            f"{key}: 基準日より後の実績があります",
        )
        milestone = "milestone" in tags
        planned = start + (stop - start) / 2 if milestone else stop - DAY
        finishes[key] = stop
        source = "—"
        parents = dependencies.get(key, [])
        latest = max((finishes[p] for p in parents), default=start)
        started = (
            actual is not None or bool(progress) or bool(tags & {"done", "active"})
        )
        if progress == 100:
            if not actual:
                continue
            observed = date.fromordinal(actual[1])
            kind = "完了遅延"
            finishes[key] = observed + DAY
        elif progress is not None and as_of > planned:
            observed = as_of
            kind = "期限超過"
            finishes[key] = as_of + DAY
            if not started and latest > start:
                finishes[key] = max(finishes[key], latest + (stop - start))
        elif started:
            # Already started. An upstream delay no longer determines this start.
            continue
        else:
            if latest <= start:
                continue
            source = "・".join(names[p] for p in parents if finishes[p] == latest)
            shift = latest - start
            finishes[key] = stop + shift
            observed = planned + shift
            kind = "後続影響"
        days = (observed - planned).days
        if days > 0:
            rows.append(
                [
                    name,
                    kind,
                    planned.isoformat(),
                    observed.isoformat(),
                    f"{days}日",
                    source,
                ]
            )
    return rows


def _delay_slides(schedule, dependencies, reports, as_of):
    require(
        any(p is not None for p, _ in reports.values()),
        "--delays には progress が必要です",
    )
    try:
        rows = _delay_rows(schedule, dependencies, reports, as_of)
    except OverflowError as exc:
        raise ValueError("遅延の試算日が日付範囲を超えています") from exc
    counts = [
        sum(r[1] == label for r in rows)
        for label in ("完了遅延", "期限超過", "後続影響")
    ]
    for i in range(0, max(1, len(rows)), 8):
        page = rows[i : i + 8]
        objects = [
            {
                "id": "title",
                "type": "textbox",
                "box": [14, 7, 310, 17],
                "text": "遅延と後続工程への影響",
                "font_pt": 27,
                "bold": True,
                "align": "left",
            },
            {
                "id": "summary",
                "type": "textbox",
                "box": [14, 26, 310, 13],
                "text": f"全工程　｜　基準日 {as_of}　　 完了遅延 {counts[0]}件　　期限超過 {counts[1]}件　　後続影響 {counts[2]}件",
                "font_pt": 16,
                "color": "17365A",
                "bold": True,
                "align": "left",
            },
        ]
        if page:
            objects.append(
                {
                    "id": "delays",
                    "type": "table",
                    "box": [16, 44, 306, 13 * (len(page) + 1)],
                    "font_pt": 13,
                    "rows": [
                        [
                            "工程",
                            "判定",
                            "予定日",
                            "判定日・試算日",
                            "遅れ",
                            "影響元の工程",
                        ],
                        *page,
                    ],
                }
            )
        else:
            objects.append(
                {
                    "id": "empty",
                    "type": "textbox",
                    "box": [16, 55, 306, 20],
                    "text": "報告された進捗・実績から検出した遅延はありません。",
                    "font_pt": 18,
                }
            )
        objects.append(
            {
                "id": "note",
                "type": "textbox",
                "box": [14, 163, 310, 21],
                "text": "完了遅延は実績終了日、期限超過は基準日で判定します。進捗未報告の工程は遅延判定の対象外です。\n後続影響は、着手の記録がない工程の所要日数を維持し、前工程の遅れが続くと仮定した試算です。",
                "font_pt": 12,
                "align": "left",
                "color": "48647D",
            }
        )
        yield {"objects": objects}
