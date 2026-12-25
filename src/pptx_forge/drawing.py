"""Compile JSON diagrams into PowerPoint shape trees, in slide coordinates."""

import math
import re
import warnings
from itertools import count
from pathlib import Path
from urllib.parse import urlsplit
from xml.etree import ElementTree as ET

from .chart import OPTIONS, chart_part
from .chem import parse_chem_runs
from .connections import DEFAULT_ROUTING, connector_geometry, line_geometry, site
from .data import select
from .omml import math_to_omml
from .package import CX, SVG_BLIP_URI, A, C, P, R, add, solid, tree

UNITS = {"mm": 36000, "pt": 12700, "in": 914400}
SIZES = {"16:9": (12192000, 6858000), "4:3": (9144000, 6858000)}
PRESETS = {
    "triangle": "triangle",
    "star": "star5",
    "circle": "ellipse",
    "square": "rect",
    "rect": "rect",
    "round_rect": "roundRect",
    "ellipse": "ellipse",
    "diamond": "diamond",
    "cylinder": "can",
    "hexagon": "hexagon",
    "parallelogram": "parallelogram",
    "textbox": "rect",
}
TRACKING = "urn:pptx-forge:identity:v1"
COMMON = {"type", "name", "id"}
STROKE = {"stroke", "line_pt"}
ROLES = ("title", "statement", "heading", "body", "caption", "note")
ROLE_SIZES = {
    "title": 24,
    "statement": 20,
    "heading": 18,
    "body": 16,
    "caption": 16,
    "note": 12,
}
TEXT = {
    "role",
    "box",
    "text",
    "paragraphs",
    "chem",
    "math",
    "fill",
    "font",
    "font_pt",
    "color",
    "bold",
    "italic",
    "align",
    "valign",
}
ALIGNMENT = {"left": "l", "center": "ctr", "right": "r"}
VALIGN = {"top": "t", "middle": "ctr", "bottom": "b"}
SCRIPTS = {"super": "30000", "sub": "-25000", "normal": None}
AUTO_BULLETS = {
    "number": "arabicPeriod",
    "arabicPeriod": "arabicPeriod",
    "arabicParenR": "arabicParenR",
    "alphaLcPeriod": "alphaLcPeriod",
    "alphaUcPeriod": "alphaUcPeriod",
    "romanLcPeriod": "romanLcPeriod",
    "romanUcPeriod": "romanUcPeriod",
}
BULLET_INDENT = 228600
SLIDENUM_FIELD_ID = "{B6F15528-F159-4107-2D04-515F4C5B0964}"


def require(test, message):
    if not test:
        raise ValueError(message)


def fields(obj, allowed):
    require(isinstance(obj, dict), "オブジェクトを指定してください")
    extra = set(obj) - allowed
    require(not extra, f"未対応の項目 {sorted(extra)}")


def string(value) -> str:
    require(
        isinstance(value, str)
        and not re.search(
            r"[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]", value
        ),
        "有効な文字列が必要です",
    )
    assert isinstance(value, str)
    return value


def number(value):
    require(
        type(value) in (int, float) and abs(value) < 1e9 and math.isfinite(value),
        f"不正な数値 {value!r}",
    )
    return value


def valid_color(color):
    return re.fullmatch(
        r"#[0-9a-fA-F]{6}|[0-9a-fA-F]{6}|theme:(?:accent[1-6]|tx[12]|bg[12]|dk[12]|lt[12])",
        string(color),
    )


def paint(parent, color):
    if color == "none":
        add(parent, "a:noFill")
    else:
        require(valid_color(color), f"不正な色 {color}")
        solid(parent, color)


def _detect_raster_format(raw: bytes) -> str:
    if (
        raw.startswith(b"\x89PNG\r\n\x1a\n")
        and raw[12:16] == b"IHDR"
        and b"IEND" in raw[-16:]
    ):
        return "png"
    if raw.startswith(b"\xff\xd8\xff") and raw.endswith(b"\xff\xd9"):
        return "jpeg"
    raise ValueError("PNG/JPEGを指定してください。自動変換は行いません")


def normalize_svg(raw: bytes) -> bytes:
    """Validate SVG bytes, reject unsafe constructs, and normalize encoding to UTF-8."""
    require(isinstance(raw, bytes) and bool(raw), "SVG データが空です")
    require(b"\x00" not in raw, "不正な SVG データです")
    sample = raw[3:] if raw.startswith(b"\xef\xbb\xbf") else raw
    decl_match = re.match(rb"\s*<\?xml\b([^?]*)\?>", sample, re.IGNORECASE)
    declared_encoding = None
    if decl_match:
        enc_match = re.search(
            rb"""encoding\s*=\s*(?:"([^"]+)"|'([^']+)')""",
            decl_match.group(1),
            re.IGNORECASE,
        )
        if enc_match:
            declared_encoding = (
                (enc_match.group(1) or enc_match.group(2))
                .decode("ascii", errors="replace")
                .strip()
                .lower()
            )
    if declared_encoding in ("iso-8859-1", "iso8859-1", "latin-1", "latin1"):
        text = sample.decode("iso-8859-1")
    elif declared_encoding in (None, "utf-8", "utf8", "ascii", "us-ascii"):
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            if declared_encoding is None:
                text = raw.decode("iso-8859-1")
            else:
                raise ValueError("SVG の UTF-8 デコードに失敗しました") from exc
    else:
        raise ValueError(f"未対応の SVG 文字コードです: {declared_encoding}")

    def _replace_decl_encoding(match: re.Match[str]) -> str:
        return re.sub(
            r"""(encoding\s*=\s*)(["'])[^"']+\2""",
            r"\1\2utf-8\2",
            match.group(0),
            count=1,
            flags=re.IGNORECASE,
        )

    text = re.sub(
        r"^\s*<\?xml\b[^?]*\?>",
        _replace_decl_encoding,
        text,
        count=1,
        flags=re.IGNORECASE,
    )
    require(
        not re.search(r"<!\s*DOCTYPE\b", text, re.IGNORECASE),
        "DOCTYPE を含む SVG は使用できません",
    )
    require(
        not re.search(r"<\?\s*xml-stylesheet\b", text, re.IGNORECASE),
        "xml-stylesheet を含む SVG は使用できません",
    )
    require(
        not re.search(r"<\s*(?:[A-Za-z0-9_.-]+:)?script\b", text, re.IGNORECASE),
        "script タグを含む SVG は使用できません",
    )
    require(
        bool(re.search(r"<\s*(?:[A-Za-z0-9_.-]+:)?svg\b", text, re.IGNORECASE)),
        "SVG 要素 (<svg) が見つかりません",
    )
    utf8_bytes = text.encode("utf-8")
    try:
        root = ET.fromstring(utf8_bytes)
    except ET.ParseError as exc:
        raise ValueError(f"不正な SVG XML です: {exc}") from exc
    require(
        root.tag.rsplit("}", 1)[-1].lower() == "svg",
        "SVG のルート要素が <svg> ではありません",
    )
    for elem in root.iter():
        require(
            elem.tag.rsplit("}", 1)[-1].lower() != "script",
            "script タグを含む SVG は使用できません",
        )
    return utf8_bytes


def _parse_crop(obj):
    crop = obj.get("crop", [0] * 4)
    require(isinstance(crop, list) and len(crop) == 4, "crop は左上右下の4値")
    a, b, c, d = [round(number(v) * 1000) for v in crop]
    require(
        min(a, b, c, d) >= 0 and a + c < 100000 and b + d < 100000,
        "crop 範囲が不正です",
    )
    return a, b, c, d


def _resolve_molecule_alt_text(obj) -> str:
    if "alt_text" in obj:
        return string(obj["alt_text"])
    if "name" in obj:
        name = string(obj["name"])
        if name.strip():
            return name
    if "smiles" in obj:
        return string(obj["smiles"])
    if "reaction" in obj:
        return string(obj["reaction"])
    return ""


def _font_size(value):
    size = round(number(value) * 100)
    require(100 <= size <= 400000, "font_pt は1〜4000")
    return size


def _parse_link(link, assets, slide_count):
    require(assets is not None, "リンクを出力できません")
    if isinstance(link, str):
        raw = string(link)
        match = re.fullmatch(r"slide:([0-9]+)", raw)
        if match:
            target = int(match.group(1))
            require(
                slide_count is not None and 1 <= target <= slide_count,
                f"リンク先のスライド番号が範囲外です: {target}",
            )
            assets.append(("slide", target, None))
            return f"rId{1 + len(assets)}", "ppaction://hlinksldjump"
        parsed = urlsplit(raw)
        require(
            parsed.scheme in ("http", "https")
            and bool(parsed.netloc)
            and not any(ch.isspace() for ch in raw),
            f"不正なリンク URL です: {raw}",
        )
        assets.append(("hyperlink", raw, "External"))
        return f"rId{1 + len(assets)}", None
    if isinstance(link, dict):
        fields(link, {"slide"})
        target = link.get("slide")
        require(type(target) is int, "link.slide は整数で指定してください")
        assert isinstance(target, int)
        require(
            slide_count is not None and 1 <= target <= slide_count,
            f"リンク先のスライド番号が範囲外です: {target}",
        )
        assets.append(("slide", target, None))
        return f"rId{1 + len(assets)}", "ppaction://hlinksldjump"
    raise ValueError("不正な link 指定です")


def _apply_bullet(ppr, bullet, level, font):
    if bullet is False or bullet == "none":
        if level > 0:
            ppr.set("lvl", str(level))
            ppr.set("marL", str(level * BULLET_INDENT))
        add(ppr, "a:buNone")
        return
    if level > 0:
        ppr.set("lvl", str(level))
    ppr.set("marL", str((level + 1) * BULLET_INDENT))
    ppr.set("indent", str(-BULLET_INDENT))
    add(ppr, "a:buFont", typeface=font)
    if bullet is True:
        add(ppr, "a:buChar", char="•")
    elif isinstance(bullet, str):
        value = string(bullet)
        if value in AUTO_BULLETS:
            add(ppr, "a:buAutoNum", type=AUTO_BULLETS[value])
        else:
            require(len(value) == 1, f"不正な bullet 指定: {value}")
            add(ppr, "a:buChar", char=value)
    elif isinstance(bullet, dict):
        if "char" in bullet:
            fields(bullet, {"char"})
            ch = string(bullet["char"])
            require(len(ch) == 1, "bullet.char は1文字で指定してください")
            add(ppr, "a:buChar", char=ch)
        else:
            fields(bullet, {"type", "start"})
            kind = string(bullet.get("type"))
            require(kind in AUTO_BULLETS, f"不正な bullet.type: {kind}")
            attrs: dict[str, object] = {"type": AUTO_BULLETS[kind]}
            if "start" in bullet:
                start = bullet["start"]
                require(
                    type(start) is int and 1 <= start <= 32767,
                    "bullet.start は1〜32767の整数です",
                )
                attrs["startAt"] = start
            add(ppr, "a:buAutoNum", **attrs)
    else:
        raise ValueError("不正な bullet 指定です")


def _emit_run_props(
    parent,
    *,
    size,
    bold,
    color,
    font,
    italic=False,
    script=None,
    link_ref=None,
):
    attrs: dict[str, object] = {
        "lang": "ja-JP",
        "sz": size,
        "b": int(bold),
        "i": int(italic),
    }
    if script is not None:
        key = string(script)
        require(key in SCRIPTS, f"不正な script: {key}")
        baseline = SCRIPTS[key]
        if baseline is not None:
            attrs["baseline"] = baseline
    fmt = add(parent, "a:rPr", **attrs)
    paint(fmt, color)
    for family in ("latin", "ea"):
        add(fmt, "a:" + family, typeface=font)
    if link_ref is not None:
        rid, action = link_ref
        click = add(fmt, "a:hlinkClick")
        click.set(f"{{{R}}}id", rid)
        if action is not None:
            click.set("action", action)
    return fmt


def _emit_text_segments(
    para,
    text,
    *,
    size,
    bold,
    italic,
    color,
    font,
    script=None,
    link_ref=None,
):
    parts = text.split("\n")
    for part_idx, segment in enumerate(parts):
        if part_idx > 0:
            br = add(para, "a:br")
            _emit_run_props(
                br,
                size=size,
                bold=bold,
                italic=italic,
                color=color,
                font=font,
                script=script,
            )
        run = add(para, "a:r")
        _emit_run_props(
            run,
            size=size,
            bold=bold,
            italic=italic,
            color=color,
            font=font,
            script=script,
            link_ref=link_ref,
        )
        add(run, "a:t").text = segment


def _emit_chem_runs_to_para(
    para,
    expr,
    *,
    size,
    bold,
    italic,
    color,
    font,
    link_ref=None,
):
    for sub_run in parse_chem_runs(expr):
        sub_text = string(sub_run["text"])
        sub_script = sub_run.get("script")
        sub_italic = bool(sub_run.get("italic", False)) or italic
        _emit_text_segments(
            para,
            sub_text,
            size=size,
            bold=bold,
            italic=sub_italic,
            color=color,
            font=font,
            script=sub_script,
            link_ref=link_ref,
        )


def text_body(shape, obj, *, cell=False, assets=None, slide_count=None):
    content_keys = [k for k in ("text", "paragraphs", "chem", "math") if k in obj]
    require(
        len(content_keys) <= 1,
        "text / paragraphs / chem / math は併用できません",
    )
    valign = string(obj.get("valign", "middle"))
    require(valign in VALIGN, "不正な valign")
    body = add(shape, "a:txBody" if cell else "p:txBody")
    props = add(
        body,
        "a:bodyPr",
        wrap="square",
        anchor=VALIGN[valign],
        lIns=91440,
        rIns=91440,
        tIns=45720,
        bIns=45720,
    )
    add(props, "a:noAutofit")
    add(body, "a:lstStyle")
    size = _font_size(obj.get("font_pt", ROLE_SIZES[obj.get("role", "body")]))
    font = string(obj.get("font", "Meiryo UI"))
    math_font = string(obj["font"]) if "font" in obj else "Cambria Math"
    bold = obj.get("bold", False)
    require(isinstance(bold, bool), "bold は true または false")
    italic = obj.get("italic", False)
    require(isinstance(italic, bool), "italic は true または false")
    align = string(obj.get("align", "center"))
    require(align in ALIGNMENT, "不正な align")
    color = obj.get("color", "17335A")
    if "chem" in obj:
        raw_chem = string(obj["chem"])
        parse_chem_runs(raw_chem)
        for line in raw_chem.split("\n"):
            para = add(body, "a:p")
            add(add(para, "a:pPr", algn=ALIGNMENT[align]), "a:buNone")
            if line.strip():
                _emit_chem_runs_to_para(
                    para,
                    line,
                    size=size,
                    bold=bold,
                    italic=italic,
                    color=color,
                    font=font,
                )
            else:
                run = add(para, "a:r")
                _emit_run_props(
                    run,
                    size=size,
                    bold=bold,
                    italic=italic,
                    color=color,
                    font=font,
                )
                add(run, "a:t").text = ""
        return
    if "math" in obj:
        require(valid_color(color), f"不正な色 {color}")
        para = add(body, "a:p")
        add(add(para, "a:pPr", algn=ALIGNMENT[align]), "a:buNone")
        para.append(
            math_to_omml(
                string(obj["math"]),
                font_pt=size / 100,
                color=color,
                font=math_font,
                display=True,
            )
        )
        return
    if "paragraphs" in obj:
        paragraphs = obj["paragraphs"]
        require(
            isinstance(paragraphs, list) and paragraphs,
            "paragraphs は1件以上の配列です",
        )
        for item in paragraphs:
            fields(item, {"text", "runs", "chem", "math", "align", "bullet", "level"})
            p_content = [k for k in ("text", "runs", "chem", "math") if k in item]
            require(
                len(p_content) == 1,
                "段落には text / runs / chem / math のいずれか1つを指定してください",
            )
            p_align = string(item.get("align", align))
            require(p_align in ALIGNMENT, "不正な align")
            level = item.get("level", 0)
            require(type(level) is int and 0 <= level <= 8, "level は0〜8の整数です")
            bullet = item.get("bullet", False)
            para = add(body, "a:p")
            ppr = add(para, "a:pPr", algn=ALIGNMENT[p_align])
            _apply_bullet(ppr, bullet, level, font)
            if "chem" in item:
                _emit_chem_runs_to_para(
                    para,
                    string(item["chem"]),
                    size=size,
                    bold=bold,
                    italic=italic,
                    color=color,
                    font=font,
                )
                continue
            if "math" in item:
                require(valid_color(color), f"不正な色 {color}")
                para.append(
                    math_to_omml(
                        string(item["math"]),
                        font_pt=size / 100,
                        color=color,
                        font=math_font,
                        display=True,
                    )
                )
                continue
            if "text" in item:
                runs = [{"text": item["text"]}]
            else:
                runs = item["runs"]
                require(isinstance(runs, list) and runs, "runs は1件以上の配列です")
            for run_spec in runs:
                fields(
                    run_spec,
                    {
                        "text",
                        "chem",
                        "math",
                        "bold",
                        "italic",
                        "color",
                        "font_pt",
                        "font",
                        "script",
                        "link",
                    },
                )
                r_content = [k for k in ("text", "chem", "math") if k in run_spec]
                require(
                    len(r_content) == 1,
                    "run には text / chem / math のいずれか1つが必要です",
                )
                r_bold = run_spec.get("bold", bold)
                require(isinstance(r_bold, bool), "bold は true または false")
                r_italic = run_spec.get("italic", italic)
                require(isinstance(r_italic, bool), "italic は true または false")
                r_size = (
                    _font_size(run_spec["font_pt"])
                    if "font_pt" in run_spec
                    else size
                )
                r_font = string(run_spec.get("font", font))
                r_color = run_spec.get("color", color)
                if "math" in run_spec:
                    require(
                        "script" not in run_spec and "link" not in run_spec,
                        "math ランには script / link を指定できません",
                    )
                    require(valid_color(r_color), f"不正な色 {r_color}")
                    r_math_font = (
                        string(run_spec["font"]) if "font" in run_spec else math_font
                    )
                    para.append(
                        math_to_omml(
                            string(run_spec["math"]),
                            font_pt=r_size / 100,
                            color=r_color,
                            font=r_math_font,
                            display=False,
                        )
                    )
                    continue
                r_link = run_spec.get("link")
                link_ref = (
                    _parse_link(r_link, assets, slide_count)
                    if r_link is not None
                    else None
                )
                if "chem" in run_spec:
                    require(
                        "script" not in run_spec,
                        "chem ランには script を直接指定できません",
                    )
                    _emit_chem_runs_to_para(
                        para,
                        string(run_spec["chem"]),
                        size=r_size,
                        bold=r_bold,
                        italic=r_italic,
                        color=r_color,
                        font=r_font,
                        link_ref=link_ref,
                    )
                    continue
                _emit_text_segments(
                    para,
                    string(run_spec["text"]),
                    size=r_size,
                    bold=r_bold,
                    italic=r_italic,
                    color=r_color,
                    font=r_font,
                    script=run_spec.get("script"),
                    link_ref=link_ref,
                )
        return
    for line in string(obj.get("text", "")).split("\n"):
        para = add(body, "a:p")
        add(add(para, "a:pPr", algn=ALIGNMENT[align]), "a:buNone")
        run = add(para, "a:r")
        _emit_run_props(
            run, size=size, bold=bold, italic=italic, color=color, font=font
        )
        add(run, "a:t").text = line


def _resolve_col_widths(col_widths, ncols, total_w):
    if col_widths is None:
        return [total_w // ncols + int(i < total_w % ncols) for i in range(ncols)]
    require(
        isinstance(col_widths, list) and len(col_widths) == ncols,
        "col_widths の要素数は列数と一致させてください",
    )
    weights = [number(v) for v in col_widths]
    require(all(v > 0 for v in weights), "col_widths は正の数値で指定してください")
    total = sum(weights)
    raw = [total_w * v / total for v in weights]
    widths = [max(1, int(val)) for val in raw]
    diff = total_w - sum(widths)
    if diff > 0:
        order = sorted(range(ncols), key=lambda i: raw[i] - int(raw[i]), reverse=True)
        for idx in order[:diff]:
            widths[idx] += 1
    elif diff < 0:
        order = sorted(range(ncols), key=lambda i: widths[i], reverse=True)
        for idx in order:
            take = min(-diff, widths[idx] - 1)
            widths[idx] -= take
            diff += take
            if diff == 0:
                break
    return widths


def _resolve_col_align(col_align, ncols):
    if col_align is None:
        return None
    require(
        isinstance(col_align, list) and len(col_align) == ncols,
        "col_align の要素数は列数と一致させてください",
    )
    resolved = []
    for item in col_align:
        value = string(item)
        require(value in ALIGNMENT, f"不正な col_align: {value}")
        resolved.append(value)
    return resolved


def _resolve_merges(merges, nrows, ncols):
    cell_attrs: dict[tuple[int, int], dict[str, int]] = {}
    covered: set[tuple[int, int]] = set()
    if merges is None:
        return cell_attrs, covered
    require(isinstance(merges, list), "merges は配列で指定してください")
    occupied: set[tuple[int, int]] = set()
    for item in merges:
        fields(item, {"row", "col", "row_span", "col_span"})
        row = item.get("row")
        col = item.get("col")
        row_span = item.get("row_span", 1)
        col_span = item.get("col_span", 1)
        require(
            all(type(v) is int for v in (row, col, row_span, col_span)),
            "merges の座標とスパンは整数です",
        )
        require(
            row_span >= 1 and col_span >= 1 and (row_span > 1 or col_span > 1),
            "セル結合は2セル以上が必要です",
        )
        require(
            0 <= row and 0 <= col and row + row_span <= nrows and col + col_span <= ncols,
            "セル結合が表の範囲外です",
        )
        for r in range(row, row + row_span):
            for c in range(col, col + col_span):
                require((r, c) not in occupied, "セル結合が重複しています")
                occupied.add((r, c))
                attrs: dict[str, int] = {}
                if r == row:
                    if row_span > 1:
                        attrs["rowSpan"] = row_span
                else:
                    attrs["vMerge"] = 1
                if c == col:
                    if col_span > 1:
                        attrs["gridSpan"] = col_span
                else:
                    attrs["hMerge"] = 1
                cell_attrs[(r, c)] = attrs
                if (r, c) != (row, col):
                    covered.add((r, c))
    return cell_attrs, covered


def _resolve_table_styles(obj, headers, nrows, ncols):
    styles: dict[tuple[int, int], dict[str, object]] = {}
    header_index = {str(name): idx for idx, name in enumerate(headers)}
    style_keys = {
        "fill",
        "bold",
        "italic",
        "color",
        "align",
        "valign",
        "font_pt",
        "font",
        "format",
    }
    for option in ("highlights", "cell_styles"):
        if option not in obj:
            continue
        rules = obj[option]
        require(isinstance(rules, list), f"{option} は配列で指定してください")
        for rule in rules:
            fields(rule, {"row", "col", "include_header"} | style_keys)
            require(
                "row" in rule or "col" in rule,
                f"{option} には row または col が必要です",
            )
            include_header = rule.get("include_header", True)
            require(
                isinstance(include_header, bool),
                "include_header は true または false",
            )
            target_rows = range(nrows)
            if "row" in rule:
                row = rule["row"]
                require(
                    type(row) is int and 0 <= row < nrows,
                    f"{option} の row が範囲外です: {row!r}",
                )
                target_rows = range(row, row + 1)
            elif not include_header:
                target_rows = range(1, nrows)
            target_cols = range(ncols)
            if "col" in rule:
                col = rule["col"]
                if type(col) is int:
                    require(
                        0 <= col < ncols, f"{option} の col が範囲外です: {col!r}"
                    )
                    col_idx = col
                elif isinstance(col, str):
                    col_name = string(col)
                    require(
                        col_name in header_index,
                        f"{option} の col 見出しが見つかりません: {col_name}",
                    )
                    col_idx = header_index[col_name]
                else:
                    raise ValueError(f"{option} の col が不正です")
                target_cols = range(col_idx, col_idx + 1)
            patch: dict[str, object] = {}
            if "fill" in rule:
                fill = string(rule["fill"])
                require(fill == "none" or valid_color(fill), f"不正な色 {fill}")
                patch["fill"] = fill
            if "bold" in rule:
                require(isinstance(rule["bold"], bool), "bold は true または false")
                patch["bold"] = rule["bold"]
            if "italic" in rule:
                require(isinstance(rule["italic"], bool), "italic は true または false")
                patch["italic"] = rule["italic"]
            if "color" in rule:
                color = string(rule["color"])
                require(valid_color(color), f"不正な色 {color}")
                patch["color"] = color
            if "align" in rule:
                align = string(rule["align"])
                require(align in ALIGNMENT, "不正な align")
                patch["align"] = align
            if "valign" in rule:
                valign = string(rule["valign"])
                require(valign in VALIGN, "不正な valign")
                patch["valign"] = valign
            if "font_pt" in rule:
                _font_size(rule["font_pt"])
                patch["font_pt"] = rule["font_pt"]
            if "font" in rule:
                patch["font"] = string(rule["font"])
            if "format" in rule:
                fmt = string(rule["format"])
                require(fmt in ("chem", "math"), f"不正な format: {fmt}")
                patch["format"] = fmt
            require(bool(patch), f"{option} にスタイル指定がありません")
            for r in target_rows:
                for c in target_cols:
                    styles.setdefault((r, c), {}).update(patch)
    return styles


def _resolve_format_columns(obj, headers, ncols):
    header_index = {str(name): idx for idx, name in enumerate(headers)}
    resolved: dict[str, set[int]] = {"chem_columns": set(), "math_columns": set()}
    for key in ("chem_columns", "math_columns"):
        if key not in obj:
            continue
        cols = obj[key]
        require(isinstance(cols, list), f"{key} は配列で指定してください")
        for col in cols:
            if type(col) is int:
                require(0 <= col < ncols, f"{key} の列番号が範囲外です: {col!r}")
                resolved[key].add(col)
            elif isinstance(col, str):
                col_name = string(col)
                require(
                    col_name in header_index,
                    f"{key} の見出しが見つかりません: {col_name}",
                )
                resolved[key].add(header_index[col_name])
            else:
                raise ValueError(f"{key} の列指定が不正です: {col!r}")
    overlap = resolved["chem_columns"] & resolved["math_columns"]
    require(not overlap, "同じ列に chem_columns と math_columns は併用できません")
    return resolved["chem_columns"], resolved["math_columns"]


def transform(props, bounds, group=False, **flips):
    x, y, right, bottom = bounds
    xf = add(props, "a:xfrm", **flips)
    # Identical parent and child bounds keep all input coordinates slide-relative.
    for off, ext in [("off", "ext"), ("chOff", "chExt")] if group else [("off", "ext")]:
        add(xf, "a:" + off, x=x, y=y)
        add(xf, "a:" + ext, cx=right - x, cy=bottom - y)


def stroke(props, obj, default):
    width = round(number(obj.get("line_pt", 1.5)) * 12700)
    require(0 <= width <= 20116800, "不正な line_pt")
    line = add(props, "a:ln", w=width)
    paint(line, obj.get("stroke", default))
    return line


class Drawing:
    def __init__(self, size, scale, base, layout=None, slide_count=1):
        self.layout = layout
        self.base = base
        self.assets = []
        self.size = size
        self.scale = scale
        self.slide_count = slide_count
        self.ids = set()
        self.targets = {}
        self.slots = set()
        self.serial = count(2)
        self.root = ET.Element(f"{{{P}}}sld")
        self.canvas = tree(self.root)

    def coords(self, values, length):
        require(isinstance(values, list) and len(values) == length, f"座標は{length}値")
        return tuple(round(number(v) * self.scale) for v in values)

    def shape(self, parent, obj, kind, segment=None):
        suffix = {
            "sp": "Sp",
            "grpSp": "GrpSp",
            "cxnSp": "CxnSp",
            "graphicFrame": "GraphicFrame",
            "pic": "Pic",
        }[kind]
        shape = add(parent, "p:" + kind)
        nv = add(shape, "p:nv" + suffix + "Pr")
        name = string(obj.get("name", obj["id"]))
        if segment is not None:
            name += f"_{segment}"
        common = add(nv, "p:cNvPr", id=next(self.serial), name=name)
        ext = add(add(common, "a:extLst"), "a:ext", uri=TRACKING)
        identity = ET.SubElement(ext, f"{{{TRACKING}}}identity", id=obj["id"])
        if kind == "sp" and (
            "role" in obj
            or "text" in obj
            or "paragraphs" in obj
            or "chem" in obj
            or "math" in obj
        ):
            role = obj.get("role", "body")
            require(role in ROLES, "不正な role")
            identity.set("role", role)
        if segment is not None:
            identity.set("segment", str(segment))
        nvprops = add(nv, "p:cNv" + suffix + "Pr")
        if obj["type"] == "textbox":
            nvprops.set("txBox", "1")
        add(nv, "p:nvPr")
        return shape

    def node(self, parent, obj, kind, segment=None):
        shape = self.shape(parent, obj, kind, segment)
        props = add(shape, "p:grpSpPr" if kind == "grpSp" else "p:spPr")
        return shape, props

    def group(self, parent, obj, children, draw=None):
        shape, props = self.node(parent, obj, "grpSp")
        boxes = (
            [draw(shape, item) for item in children]
            if draw
            else self.draw_all(shape, children)
        )
        left, top, right, bottom = zip(*boxes)
        bounds = min(left), min(top), max(right), max(bottom)
        transform(props, bounds, group=True)
        return bounds

    def freeform(self, parent, obj):
        fields(obj, COMMON | STROKE | {"commands", "fill"})
        commands = obj.get("commands")
        require(isinstance(commands, list) and commands, "パスが空です")
        tags = {
            "M": ("moveTo", 2),
            "L": ("lnTo", 2),
            "Q": ("quadBezTo", 4),
            "C": ("cubicBezTo", 6),
            "Z": ("close", 0),
        }
        steps = []
        points = []
        for row in commands:
            require(
                isinstance(row, list) and row and string(row[0]) in tags,
                "不正なパス命令",
            )
            tag, n = tags[row[0]]
            require(steps or tag == "moveTo", "Mから開始してください")
            values = self.coords(row[1:], n)
            pts = list(zip(values[::2], values[1::2]))
            points.extend(pts)
            steps.append((tag, pts))
        xs, ys = zip(*points)
        x, y = min(xs), min(ys)
        w, h = max(xs) - x, max(ys) - y
        require(w or h, "長さ0のパス")
        bounds = x, y, x + w, y + h
        _, props = self.node(parent, obj, "sp")
        transform(props, bounds)
        geom = add(props, "a:custGeom")
        for name in ("avLst", "gdLst", "ahLst", "cxnLst"):
            add(geom, "a:" + name)
        add(geom, "a:rect", l="l", t="t", r="r", b="b")
        path = add(add(geom, "a:pathLst"), "a:path", w=max(w, 1), h=max(h, 1))
        for tag, pts in steps:
            cmd = add(path, "a:" + tag)
            for u, v in pts:
                add(cmd, "a:pt", x=u - x, y=v - y)
        paint(props, obj.get("fill", "none"))
        stroke(props, obj, "15599C")
        return bounds

    def draw_all(self, parent, objects):
        # Resolve forward references without changing the original stacking order.
        def attached(item):
            return (
                isinstance(item, dict)
                and item.get("type") == "route"
                and "connect" in item
            )

        ordered = {}
        boxes = []
        for index in sorted(range(len(objects)), key=lambda i: attached(objects[i])):
            boxes.append(self.draw(parent, objects[index]))
            ordered[index] = parent[-1]
        if objects:
            parent[-len(objects) :] = [ordered[i] for i in range(len(objects))]
        return boxes

    def route(self, parent, obj):
        fields(obj, COMMON | STROKE | {"points", "connect", "routing", "start", "end"})
        routing = obj.get("routing", DEFAULT_ROUTING)
        links = []
        sides = []
        if "connect" in obj:
            refs = obj["connect"]
            require(
                "points" not in obj and isinstance(refs, list) and len(refs) == 2,
                "connect は始終点の2件。points とは併用できません",
            )
            pts = []
            for ref in refs:
                fields(ref, {"id", "side"})
                key = string(ref.get("id"))
                require(
                    key in self.targets and self.targets[key][0] is parent,
                    f"同じ階層の標準図形が必要です: {key}",
                )
                _, numeric, preset, box = self.targets[key]
                side_name = string(ref.get("side"))
                index, point = site(preset, side_name, box)
                links.append((numeric, index))
                sides.append(side_name)
                pts.append(point)
            require(links[0][0] != links[1][0], "自己接続はできません")
        else:
            require(routing == DEFAULT_ROUTING, "routing は connect 指定時のみ使えます")
            points = obj.get("points")
            require(isinstance(points, list) and len(points) >= 2, "points は2点以上")
            pts = [self.coords(p, 2) for p in points]
        last = len(pts) - 2

        def segment(container, index):
            if links:
                geom = connector_geometry(
                    pts[0], pts[1], routing, start_side=sides[0], end_side=sides[1]
                )
                xfrm_bounds, visual_bounds = geom.xfrm_bounds, geom.bounds
                flip_h, flip_v, rot = geom.flip_h, geom.flip_v, geom.rot
                prst, adj1 = geom.preset, geom.adj1
            else:
                xfrm_bounds, flip_h, flip_v = line_geometry(*pts[index : index + 2])
                visual_bounds = xfrm_bounds
                rot = 0
                prst, adj1 = "line", None
            shape, props = self.node(
                container, obj, "cxnSp", index + 1 if last else None
            )
            for tag, (numeric, idx) in zip(("stCxn", "endCxn"), links):
                add(shape[0][1], "a:" + tag, id=numeric, idx=idx)
            if rot:
                transform(props, xfrm_bounds, flipH=flip_h, flipV=flip_v, rot=rot)
            else:
                transform(props, xfrm_bounds, flipH=flip_h, flipV=flip_v)
            av = add(add(props, "a:prstGeom", prst=prst), "a:avLst")
            if adj1 is not None:
                add(av, "a:gd", name="adj1", fmla=f"val {adj1}")
            line = stroke(props, obj, "15599C")
            for key, tag, position in (
                ("start", "headEnd", 0),
                ("end", "tailEnd", last),
            ):
                tip = obj.get(key, "none") if index == position else "none"
                require(
                    tip in ("none", "triangle", "stealth", "oval", "diamond", "arrow"),
                    f"不正な矢印 {tip}",
                )
                add(line, "a:" + tag, type=tip)
            return visual_bounds

        if last == 0:
            return segment(parent, 0)
        return self.group(parent, obj, range(last + 1), segment)

    def frame(self, parent, obj, x, y, w, h):
        chart = obj["type"] == "chart"
        options = (
            {
                "kind",
                "legend",
                "gridlines",
                "colors",
                "font",
                "font_pt",
                "x_title",
                "y_title",
                "log_y",
                "error_y",
                "line_series",
                *OPTIONS,
                "right_title",
            }
            if chart
            else {
                "font",
                "font_pt",
                "header_fill",
                "align",
                "valign",
                "col_widths",
                "col_align",
                "merges",
                "highlights",
                "cell_styles",
                "chem_columns",
                "math_columns",
            }
        )
        fields(obj, COMMON | {"box", "rows", "source", "sheet", "columns"} | options)
        chart_rows = None
        series_rows = None
        rows = []
        if chart:
            if "series" in obj and obj.get("kind") not in ("combo", "scatter"):
                raise ValueError("series は combo または scatter 専用です")
            if obj.get("kind") == "scatter" and "series" in obj:
                require(
                    not ({"rows", "source", "sheet", "columns", "error_y"} & obj.keys()),
                    "scatter の series と rows/source/sheet/columns/error_y は併用できません",
                )
                specs = obj["series"]
                require(
                    isinstance(specs, list) and specs,
                    "scatter の series は1件以上の配列です",
                )
                series_rows = []
                for item in specs:
                    fields(
                        item,
                        {
                            "rows",
                            "source",
                            "sheet",
                            "columns",
                            "name",
                            "error_y",
                            "style",
                            "color",
                            "line_pt",
                            "dash",
                        },
                    )
                    if "name" in item:
                        string(item["name"])
                    if "error_y" in item:
                        string(item["error_y"])
                    if "color" in item:
                        require(
                            valid_color(item["color"]), f"不正な色 {item['color']}"
                        )
                    item_rows = select(item, self.base, skip_empty_rows=True)
                    for row in item_rows:
                        for value in row:
                            string(str(value))
                    series_rows.append(item_rows)
            else:
                chart_rows = select(obj, self.base)
                for row in chart_rows:
                    for value in row:
                        string(str(value))
        else:
            rows = select(obj, self.base)
            for row in rows:
                for value in row:
                    string(str(value))
        frame = self.shape(parent, obj, "graphicFrame")
        xf = add(frame, "p:xfrm")
        add(xf, "a:off", x=x, y=y)
        add(xf, "a:ext", cx=w, cy=h)
        data = add(
            add(frame, "a:graphic"),
            "a:graphicData",
            uri=C if chart else A.rsplit("/", 1)[0] + "/table",
        )
        if chart:
            for label in ("x_title", "y_title", "right_title"):
                title = obj.get(label, "")
                if isinstance(title, dict):
                    fields(title, {"chem"})
                    require("chem" in title, f"{label} には chem が必要です")
                    parse_chem_runs(string(title["chem"]))
                else:
                    string(title)
            require(type(obj.get("log_y", False)) is bool, "log_y は true または false")
            require(
                type(obj.get("gridlines", True)) is bool,
                "gridlines は true または false",
            )
            require(
                obj.get("legend", "b") in ("b", "t", "l", "r", "none"),
                "legend が不正です",
            )
            if "colors" in obj:
                colors = obj["colors"]
                require(
                    isinstance(colors, list)
                    and colors
                    and all(valid_color(c) for c in colors),
                    "colors はRGBの配列です",
                )
            string(obj.get("font", "Meiryo UI"))
            require(1 <= number(obj.get("font_pt", 16)) <= 4000, "font_pt が不正です")
            part, book = chart_part(obj, chart_rows, series_rows=series_rows)
            extended = part.tag == f"{{{CX}}}chartSpace"
            if extended:
                data.set("uri", CX)
            self.assets.append(("chartEx" if extended else "chart", part, book))
            add(data, "cx:chart" if extended else "c:chart").set(
                f"{{{R}}}id", f"rId{1 + len(self.assets)}"
            )
            return
        table = add(data, "a:tbl")
        add(table, "a:tblPr", firstRow=1)
        ncols = len(rows[0])
        nrows = len(rows)
        col_widths = _resolve_col_widths(obj.get("col_widths"), ncols, w)
        col_align = _resolve_col_align(obj.get("col_align"), ncols)
        merge_attrs, covered_cells = _resolve_merges(obj.get("merges"), nrows, ncols)
        cell_styles = _resolve_table_styles(obj, rows[0], nrows, ncols)
        chem_cols, math_cols = _resolve_format_columns(obj, rows[0], ncols)
        table_valign = string(obj.get("valign", "middle"))
        require(table_valign in VALIGN, "不正な valign")
        grid = add(table, "a:tblGrid")
        for col_w in col_widths:
            add(grid, "a:gridCol", w=col_w)
        for i, row in enumerate(rows):
            tr = add(table, "a:tr", h=h // nrows + int(i < h % nrows))
            for j, value in enumerate(row):
                tc_attrs = merge_attrs.get((i, j), {})
                cell = add(tr, "a:tc", **tc_attrs)
                override = cell_styles.get((i, j), {})
                cell_valign = str(override.get("valign", table_valign))
                cell_align = str(
                    override.get(
                        "align",
                        col_align[j] if col_align is not None else obj.get("align", "center"),
                    )
                )
                cell_fill = str(
                    override.get(
                        "fill",
                        obj.get("header_fill", "17335A")
                        if not i
                        else ("EDF4FA" if i % 2 else "FFFFFF"),
                    )
                )
                cell_text = "" if (i, j) in covered_cells else str(value)
                cell_format = override.get("format")
                if cell_format is None and i > 0:
                    if j in chem_cols:
                        cell_format = "chem"
                    elif j in math_cols:
                        cell_format = "math"
                cell_obj: dict[str, object] = {
                    "bold": override.get("bold", i == 0),
                    "color": override.get("color", "FFFFFF" if not i else "17335A"),
                    "align": cell_align,
                    "valign": cell_valign,
                }
                if "italic" in override:
                    cell_obj["italic"] = override["italic"]
                if cell_format in ("chem", "math") and cell_text.strip():
                    cell_obj[str(cell_format)] = cell_text
                else:
                    cell_obj["text"] = cell_text
                if "font" in override:
                    cell_obj["font"] = override["font"]
                elif "font" in obj:
                    cell_obj["font"] = obj["font"]
                if "font_pt" in override:
                    cell_obj["font_pt"] = override["font_pt"]
                elif "font_pt" in obj:
                    cell_obj["font_pt"] = obj["font_pt"]
                text_body(
                    cell,
                    cell_obj,
                    cell=True,
                    assets=self.assets,
                    slide_count=self.slide_count,
                )
                props = add(cell, "a:tcPr", anchor=VALIGN[cell_valign])
                for side in "LRTB":
                    paint(add(props, "a:ln" + side, w=6350), "CEDDEB")
                paint(props, cell_fill)

    def _emit_picture(
        self,
        parent,
        obj,
        bounds,
        raster_fmt,
        raster_raw,
        *,
        crop,
        svg_raw=None,
        alt_text="",
    ):
        if len(raster_raw) > 10_000_000:
            warnings.warn(
                f"{obj['id']}: 画像が10MB超です。原画質で保持します", stacklevel=3
            )
        self.assets.append(("image", raster_fmt, raster_raw))
        raster_rid = f"rId{1 + len(self.assets)}"
        svg_rid = None
        if svg_raw is not None:
            self.assets.append(("image", "svg", svg_raw))
            svg_rid = f"rId{1 + len(self.assets)}"
        pic = self.shape(parent, obj, "pic")
        if alt_text:
            pic[0][0].set("descr", alt_text)
        fill = add(pic, "p:blipFill")
        blip = add(fill, "a:blip")
        blip.set(f"{{{R}}}embed", raster_rid)
        if svg_rid is not None:
            ext_lst = add(blip, "a:extLst")
            ext = add(ext_lst, "a:ext", uri=SVG_BLIP_URI)
            add(ext, "asvg:svgBlip").set(f"{{{R}}}embed", svg_rid)
        a, b, c, d = crop
        add(fill, "a:srcRect", l=a, t=b, r=c, b=d)
        add(add(fill, "a:stretch"), "a:fillRect")
        props = add(pic, "p:spPr")
        transform(props, bounds)
        add(add(props, "a:prstGeom", prst="rect"), "a:avLst")

    def image(self, parent, obj, bounds):
        fields(obj, COMMON | {"box", "source", "svg_source", "crop", "alt_text"})
        crop = _parse_crop(obj)
        alt_text = string(obj["alt_text"]) if "alt_text" in obj else ""
        path = self.base / string(obj.get("source"))
        raw = path.read_bytes()
        fmt = _detect_raster_format(raw)
        svg_bytes = None
        if "svg_source" in obj:
            svg_path = self.base / string(obj["svg_source"])
            svg_bytes = normalize_svg(svg_path.read_bytes())
        self._emit_picture(
            parent,
            obj,
            bounds,
            fmt,
            raw,
            crop=crop,
            svg_raw=svg_bytes,
            alt_text=alt_text,
        )

    def molecule(self, parent, obj, bounds):
        fields(
            obj,
            COMMON
            | {
                "box",
                "smiles",
                "reaction",
                "style",
                "highlight_smarts",
                "highlight_atoms",
                "highlight_color",
                "legend",
                "transparent",
                "dpi",
                "alt_text",
                "crop",
                "rdkit_python",
            },
        )
        crop = _parse_crop(obj)
        alt_text = _resolve_molecule_alt_text(obj)
        width_mm = (bounds[2] - bounds[0]) / UNITS["mm"]
        height_mm = (bounds[3] - bounds[1]) / UNITS["mm"]
        from .molecule import render_molecule

        svg_raw, png_raw = render_molecule(obj, width_mm, height_mm)
        svg_bytes = normalize_svg(svg_raw)
        fmt = _detect_raster_format(png_raw)
        self._emit_picture(
            parent,
            obj,
            bounds,
            fmt,
            png_raw,
            crop=crop,
            svg_raw=svg_bytes,
            alt_text=alt_text,
        )

    @staticmethod
    def with_theme(obj):
        kind = obj["type"]
        if kind in PRESETS:
            defaults = {"color": "theme:tx1"}
            if kind != "textbox":
                defaults.update(fill="theme:bg1", stroke="theme:accent1")
        elif kind == "chart":
            defaults = {"colors": [f"theme:accent{i}" for i in range(1, 7)]}
        elif kind == "table":
            defaults = {"header_fill": "theme:accent1"}
        elif kind == "route":
            defaults = {"stroke": "theme:accent1"}
        else:
            defaults = {}
        return defaults | obj

    def draw(self, parent, obj):
        require(isinstance(obj, dict), "図形はオブジェクトで指定")
        key = string(obj.get("id"))
        require(key.strip() and key not in self.ids, f"空または重複したID {key}")
        self.ids.add(key)
        try:
            kind = string(obj.get("type"))
            from .diagrams import PATTERNS, diagram_shapes

            if kind in PATTERNS:
                return self.group(parent, obj, diagram_shapes(obj, self.scale))
            if kind == "gantt":
                from .gantt import gantt_shapes

                return self.group(parent, obj, gantt_shapes(obj, self.scale))
            if kind == "group":
                fields(obj, COMMON | {"children"})
                children = obj.get("children")
                require(isinstance(children, list) and children, "空のグループ")
                return self.group(parent, obj, children)
            if self.layout:
                obj = self.with_theme(obj)
            if kind == "route":
                bounds = self.route(parent, obj)
            elif kind == "freeform":
                bounds = self.freeform(parent, obj)
            else:
                if "slot" in obj:
                    require(
                        self.layout is not None
                        and parent is self.canvas
                        and "box" not in obj,
                        "slot はテンプレートの最上位で box の代わりに使います",
                    )
                    obj = obj.copy()
                    assert self.layout is not None
                    slot = obj.pop("slot")
                    x, y, w, h = self.layout.bounds(slot)
                    require(
                        slot not in self.slots,
                        f"同じ配置枠が複数回指定されました: {slot}",
                    )
                    self.slots.add(slot)
                else:
                    x, y, w, h = self.coords(obj.get("box"), 4)
                require(w > 0 and h > 0, "幅と高さは正の値")
                bounds = x, y, x + w, y + h
                if kind in ("table", "chart"):
                    require(
                        parent is self.canvas, "表・グラフは最上位に指定してください"
                    )
                    self.frame(parent, obj, x, y, w, h)
                elif kind == "image":
                    self.image(parent, obj, bounds)
                elif kind == "molecule":
                    self.molecule(parent, obj, bounds)
                else:
                    require(kind in PRESETS, f"未対応の図形 {kind}")
                    fields(obj, COMMON | TEXT | STROKE)
                    shape, props = self.node(parent, obj, "sp")
                    transform(props, bounds)
                    add(add(props, "a:prstGeom", prst=PRESETS[kind]), "a:avLst")
                    self.targets[key] = (
                        parent,
                        shape[0][0].attrib["id"],
                        PRESETS[kind],
                        bounds,
                    )
                    plain = kind == "textbox"
                    paint(props, obj.get("fill", "none" if plain else "EDF4FA"))
                    stroke(props, obj, "none" if plain else "15599C")
                    text_body(
                        shape,
                        obj,
                        assets=self.assets,
                        slide_count=self.slide_count,
                    )
            lft, top, right, bottom = bounds
            require(
                lft >= 0
                and top >= 0
                and right <= self.size[0]
                and bottom <= self.size[1],
                "スライド領域外",
            )
            return bounds
        except ValueError as exc:
            raise ValueError(f"{key}: {exc}") from exc


    def _reserve_internal_id(self, base):
        candidate = base
        suffix = 1
        while candidate in self.ids:
            suffix += 1
            candidate = f"{base}_{suffix}"
        self.ids.add(candidate)
        return candidate

    def _chrome_box(self, box_spec, default_bounds):
        if box_spec is None:
            x, y, w, h = default_bounds
        else:
            x, y, w, h = self.coords(box_spec, 4)
        require(w > 0 and h > 0, "幅と高さは正の値")
        bounds = (x, y, x + w, y + h)
        require(
            x >= 0 and y >= 0 and x + w <= self.size[0] and y + h <= self.size[1],
            "スライド領域外",
        )
        return bounds

    def add_footer(self, footer):
        require(
            isinstance(footer, (str, dict)),
            "footer は文字列またはオブジェクトで指定してください",
        )
        if isinstance(footer, str):
            text = string(footer)
            if not text:
                return
            cfg: dict[str, object] = {"text": text}
        else:
            fields(footer, {"text", "font", "font_pt", "color", "align", "box"})
            text = string(footer.get("text", ""))
            if not text:
                return
            cfg = footer
        margin = 432000
        height = 288000
        bottom_margin = 144000
        num_reserve = 1260000
        default_w = max(1, self.size[0] - 2 * margin - num_reserve)
        default_y = max(0, self.size[1] - bottom_margin - height)
        bounds = self._chrome_box(
            cfg.get("box"), (margin, default_y, default_w, min(height, self.size[1]))
        )
        obj: dict[str, object] = {
            "id": self._reserve_internal_id("__footer__"),
            "name": "Footer",
            "type": "textbox",
            "role": "note",
            "text": text,
            "font": cfg.get("font", "Meiryo UI"),
            "font_pt": cfg.get("font_pt", 10),
            "color": cfg.get("color", "theme:tx2" if self.layout else "5B6E87"),
            "align": cfg.get("align", "left"),
            "valign": "middle",
        }
        shape, props = self.node(self.canvas, obj, "sp")
        transform(props, bounds)
        add(add(props, "a:prstGeom", prst="rect"), "a:avLst")
        paint(props, "none")
        stroke(props, obj, "none")
        text_body(shape, obj, assets=self.assets, slide_count=self.slide_count)

    def add_slide_number(self, slide_number, page_num):
        require(
            isinstance(slide_number, (bool, dict)),
            "slide_number は真偽値またはオブジェクトで指定してください",
        )
        if isinstance(slide_number, bool):
            if not slide_number:
                return
            cfg: dict[str, object] = {}
        else:
            fields(
                slide_number,
                {
                    "enabled",
                    "font",
                    "font_pt",
                    "color",
                    "align",
                    "box",
                    "show_total",
                    "prefix",
                    "suffix",
                },
            )
            enabled = slide_number.get("enabled", True)
            require(isinstance(enabled, bool), "slide_number.enabled は真偽値です")
            if not enabled:
                return
            cfg = slide_number
        show_total = cfg.get("show_total", False)
        require(isinstance(show_total, bool), "show_total は真偽値です")
        prefix = string(cfg.get("prefix", ""))
        suffix = string(cfg.get("suffix", ""))
        font = string(cfg.get("font", "Meiryo UI"))
        size = _font_size(cfg.get("font_pt", 10))
        color = string(cfg.get("color", "theme:tx2" if self.layout else "5B6E87"))
        require(valid_color(color), f"不正な色 {color}")
        align = string(cfg.get("align", "right"))
        require(align in ALIGNMENT, "不正な align")
        margin = 432000
        width = 1080000
        height = 288000
        bottom_margin = 144000
        default_x = max(0, self.size[0] - margin - width)
        default_y = max(0, self.size[1] - bottom_margin - height)
        bounds = self._chrome_box(
            cfg.get("box"),
            (default_x, default_y, min(width, self.size[0]), min(height, self.size[1])),
        )
        obj: dict[str, object] = {
            "id": self._reserve_internal_id("__slide_number__"),
            "name": "Slide Number",
            "type": "textbox",
            "role": "note",
        }
        shape, props = self.node(self.canvas, obj, "sp")
        transform(props, bounds)
        add(add(props, "a:prstGeom", prst="rect"), "a:avLst")
        paint(props, "none")
        stroke(props, obj, "none")
        body = add(shape, "p:txBody")
        body_props = add(
            body,
            "a:bodyPr",
            wrap="square",
            anchor="ctr",
            lIns=91440,
            rIns=91440,
            tIns=45720,
            bIns=45720,
        )
        add(body_props, "a:noAutofit")
        add(body, "a:lstStyle")
        para = add(body, "a:p")
        add(add(para, "a:pPr", algn=ALIGNMENT[align]), "a:buNone")
        if prefix:
            pre = add(para, "a:r")
            _emit_run_props(pre, size=size, bold=False, color=color, font=font)
            add(pre, "a:t").text = prefix
        fld = add(para, "a:fld", id=SLIDENUM_FIELD_ID, type="slidenum")
        _emit_run_props(fld, size=size, bold=False, color=color, font=font)
        add(fld, "a:pPr")
        add(fld, "a:t").text = str(page_num)
        tail = (f" / {self.slide_count}" if show_total else "") + suffix
        if tail:
            post = add(para, "a:r")
            _emit_run_props(post, size=size, bold=False, color=color, font=font)
            add(post, "a:t").text = tail


def compile_deck(spec, base_dir: str | Path = ".", template=None, layout=None):
    fields(spec, {"version", "unit", "aspect", "slides", "footer", "slide_number"})
    require(type(spec.get("version")) is int and spec["version"] == 1, "version は1")
    unit = string(spec.get("unit", "mm"))
    aspect = string(spec.get("aspect", "16:9"))
    require(unit in UNITS and aspect in SIZES, "不正な unit または aspect")
    require(
        isinstance(spec.get("slides"), list) and spec["slides"], "slides が必要です"
    )
    require(
        template is not None or layout is None,
        "layout の指定にはテンプレートが必要です",
    )
    size = template.size if template else SIZES[aspect]
    existing_slides = len(template.slide_paths) if template else 0
    total_slides = existing_slides + len(spec["slides"])
    deck_footer = spec.get("footer")
    deck_slide_number = spec.get("slide_number")
    allowed_slide = {"objects", "notes", "footer", "slide_number"} | (
        {"layout"} if template else set()
    )
    slides = []
    for i, slide in enumerate(spec["slides"], 1):
        try:
            fields(slide, allowed_slide)
            require(isinstance(slide.get("objects"), list), "objects が必要です")
            selected = (
                template.choose(slide.get("layout", layout)) if template else None
            )
            drawing = Drawing(
                size, UNITS[unit], Path(base_dir), selected, slide_count=total_slides
            )
            drawing.draw_all(drawing.canvas, slide["objects"])
            slide_footer = slide.get("footer", deck_footer)
            if slide_footer is not None:
                drawing.add_footer(slide_footer)
            slide_num = slide.get("slide_number", deck_slide_number)
            if slide_num is not None:
                drawing.add_slide_number(slide_num, existing_slides + i)
            if "notes" in slide:
                notes_text = string(slide["notes"])
                if notes_text:
                    drawing.assets.append(("notesSlide", notes_text, None))
            slides.append((drawing.root, drawing.assets, selected))
        except ValueError as exc:
            raise ValueError(f"slide {i}: {exc}") from exc
    return size, slides
