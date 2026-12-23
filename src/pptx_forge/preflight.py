"""Offline inspection of slide geometry with an approximate SVG preview."""

import base64
import math
import re
import unicodedata
from html import escape
from itertools import combinations
from xml.etree import ElementTree as ET

from .data import column
from .drawing import require
from .package import CX, A, C, P, R
from .sync import EMU, Slide, attr, body_text, child, children
from .template import Template, _relationships, _rels_path

PT = 25.4 / 72


def _color(node, theme, default="none"):
    fill = child(node, A, "solidFill")
    rgb = attr(child(fill, A, "srgbClr"), "val")
    key = attr(child(fill, A, "schemeClr"), "val")
    mapped = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2"}.get(key, key)
    value = rgb or theme.get(mapped, "")
    return "#" + value if re.fullmatch("[0-9a-fA-F]{6}", value) else default


def _luma(rgb):
    channels = [int(rgb[i : i + 2], 16) / 255 for i in (1, 3, 5)]
    return sum(
        w * (v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4)
        for w, v in zip((0.2126, 0.7152, 0.0722), channels)
    )


def _advance(c, size):
    return size * (1 if unicodedata.east_asian_width(c) in "WF" else 0.55)


def _wrap(text, width, size):
    for para in text.split("\n"):
        line = ""
        used = 0
        for c in para:
            advance = _advance(c, size)
            if line and used + advance > width:
                yield line
                line = ""
                used = 0
            line += c
            used += advance
        yield line


def _rect(box, style):
    x, y, w, h = box
    return f'<rect x="{x}" y="{y}" width="{w}" height="{h}" {style}/>'


def _measure(text, lines, size, box, margins, target, capacity):
    width = box[2] - margins
    widths = [sum(_advance(c, size) for c in line) for line in lines]
    widest = max(widths)
    usage = widest / width if width > 0 else None
    risk = next(
        (
            percent
            for percent in (5, 10, 15)
            if sum(1 for _ in _wrap(text, width, size * (1 + percent / 100)))
            > len(lines)
        ),
        None,
    )
    # Preserve explicit breaks. For paragraphs, find the width needed to fit
    # within the available line count without assuming uniform character widths.
    minimum = widest
    explicit = text.count("\n") + 1
    if len(lines) > explicit:
        lo = 0.0
        hi = sum(widths) + size
        for _ in range(18):
            mid = (lo + hi) / 2
            if sum(1 for _ in _wrap(text, mid, size)) > max(
                explicit, min(len(lines), capacity)
            ):
                lo = mid
            else:
                hi = mid
        minimum = max(hi, max(_advance(c, size) for c in text))
        # Automatic reflow can fill a line to the edge even in a spacious box.
        usage = minimum / width if width > 0 else None
    required = margins + minimum * max(1 / target, 1.15)
    recommended = math.ceil(required * 10) / 10 if required > box[2] + 1e-6 else box[2]
    if len(lines) > capacity or usage is None or usage > 1.0001:
        severity = "overflow"
    elif risk == 5:
        severity = "high"
    elif risk or usage > target:
        severity = "warning"
    else:
        severity = "ok"
    return {
        "severity": severity,
        "width_usage": round(usage, 4) if usage is not None else None,
        "target_usage": target,
        "wrap_risk_pct": risk,
        "line_count": len(lines),
        "current_width_mm": round(box[2], 3),
        "recommended_width_mm": round(recommended, 3),
        "extra_width_mm": round(recommended - box[2], 3),
        "width_alone_insufficient": explicit > capacity,
    }


def _text(
    body, box, theme, fill, limit, warn, measurements, target, ink=None, cell=None
):
    text = body_text(body)
    if not text.strip():
        return ""
    x, y, w, h = box
    props = child(body, A, "bodyPr")
    l, r, t, b = [
        int(attr(props, key + "Ins") or default) / EMU
        for key, default in zip("lrtb", (91440, 91440, 45720, 45720))
    ]
    runs = body.getElementsByTagNameNS(A, "rPr")
    run = runs[0] if runs else None
    sizes = [int(attr(a, "sz")) / 100 for a in runs if attr(a, "sz")]
    size = max(sizes, default=16) * PT
    if sizes and min(sizes) < limit:
        warn("small", f"小さい文字　{min(sizes):g} pt")
    color = _color(run, theme, "#17365A")
    if fill != "none" and _color(run, theme) != "none":
        low, high = sorted((_luma(color), _luma(fill)))
        if (high + 0.05) / (low + 0.05) < 3:
            warn("contrast", "文字と背景の色が近い")
    lines = list(_wrap(text, w - l - r, size))
    leading = size * 1.18
    if sizes:
        capacity = math.floor((h - t - b + 0.35) / leading)
        metrics = _measure(text, lines, size, box, l + r, target, capacity)
        if cell:
            metrics["cell"] = cell
        measurements.append(metrics)
        risk = metrics["wrap_risk_pct"]
        usage = metrics["width_usage"]
        if metrics["severity"] == "overflow":
            code, label = "overflow", "文字が枠を超える可能性"
        elif risk:
            code, label = "wrap_risk", f"文字幅 +{risk}% で改行増"
        elif metrics["severity"] == "warning":
            code, label = "width_usage", "文字幅の余裕不足"
        else:
            code, label = None, ""
        if code:
            if cell:
                label = cell + "　" + label
            if usage is not None:
                label += f"　収容率 {usage:.0%}"
            warn(code, label, box=box, **metrics)
    else:
        warn("inherited", "文字サイズを取得できないため目視確認", box=box)
    align = attr(child(child(body, A, "p"), A, "pPr"), "algn")
    anchor, px = {"ctr": ("middle", x + (w + l - r) / 2), "r": ("end", x + w - r)}.get(
        align, ("start", x + l)
    )
    top = y + t
    if attr(props, "anchor") == "ctr":
        top += (h - t - b - leading * len(lines)) / 2
    if ink is not None and fill == "none":
        width = max(sum(_advance(c, size) for c in line) for line in lines)
        left = px - {"middle": 0.5, "start": 0, "end": 1}[anchor] * width
        ink[:] = [left, top, width, leading * len(lines)]
    weight = 700 if attr(run, "b") in ("1", "true") else 400
    return "".join(
        f'<text text-anchor="{anchor}" x="{px}" y="{top + leading * (i + 0.8)}" fill="{color}" font-weight="{weight}" font-size="{size}">{escape(line)}</text>'
        for i, line in enumerate(lines)
    )


def _shape(obj, node, theme, limit, warn, images, ink, measurements):
    box = obj["box_mm"]
    x, y, w, h = box
    props = child(node, P, "spPr")
    line = child(props, A, "ln")
    stroke = _color(line, theme)
    width = int(attr(line, "w") or 12700) / EMU
    fill = _color(props, theme)
    style = f'fill="{fill}" stroke="{stroke}" stroke-width="{width}"'
    if obj["type"] == "cxnSp":
        (a, b), (c, d) = obj["points_mm"]
        markers = ""
        for position, tag in (("start", "headEnd"), ("end", "tailEnd")):
            if attr(child(line, A, tag), "type") not in ("", "none"):
                markers += f' marker-{position}="url(#arrow)"'
        if stroke == "none":
            stroke = "#56718b"
        return f'<line x1="{a}" y1="{b}" x2="{c}" y2="{d}" stroke="{stroke}" stroke-width="{width}"{markers}/>'
    if obj["type"] == "pic":
        blip = child(child(node, P, "blipFill"), A, "blip")
        uri = images.get(blip.getAttributeNS(R, "embed") if blip else "")
        crop = child(child(node, P, "blipFill"), A, "srcRect")
        if uri and all(attr(crop, k) in ("", "0") for k in "ltrb"):
            return f'<image x="{x}" y="{y}" width="{w}" height="{h}" href="{uri}" preserveAspectRatio="none"/>'
    if obj["type"] == "graphicFrame":
        tables = node.getElementsByTagNameNS(A, "tbl")
        if tables:
            table = tables[0]
            rows = children(table, A, "tr")
            cols = children(child(table, A, "tblGrid"), A, "gridCol")
            widths = [int(attr(col, "w") or 1) for col in cols]
            heights = [int(attr(row, "h") or 1) for row in rows]
            tw, th = sum(widths), sum(heights)
            if (
                tw > 0
                and th > 0
                and all(len(children(row, A, "tc")) == len(cols) for row in rows)
            ):
                out = []
                for i, row in enumerate(rows):
                    left = x
                    for j, cell in enumerate(children(row, A, "tc")):
                        bounds = [left, y, w * widths[j] / tw, h * heights[i] / th]
                        bg = _color(child(cell, A, "tcPr"), theme, "#ffffff")
                        out.append(
                            _rect(
                                bounds,
                                f'fill="{bg}" stroke="#d5e0ea" stroke-width=".2"',
                            )
                        )
                        body = child(cell, A, "txBody")
                        if body:
                            out.append(
                                _text(
                                    body,
                                    bounds,
                                    theme,
                                    bg,
                                    limit,
                                    warn,
                                    measurements,
                                    0.85,
                                    cell=column(j + 1) + str(i + 1),
                                )
                            )
                        left += bounds[2]
                    y += h * heights[i] / th
                return "".join(out)
    if obj["type"] in ("pic", "graphicFrame"):
        label = (
            "画像"
            if obj["type"] == "pic"
            else "グラフ"
            if any(node.getElementsByTagNameNS(ns, "chart") for ns in (C, CX))
            else "埋め込み要素"
        )
        warn("partial", label + "は外枠のみ表示")
        return (
            _rect(box, 'fill="#eef3f8" stroke="#8498aa" stroke-dasharray="2 1"')
            + f'<text x="{x + w / 2}" y="{y + h / 2}" text-anchor="middle" font-size="5">{label}</text>'
        )
    kind = attr(child(props, A, "prstGeom"), "prst")
    if kind == "ellipse":
        svg = f'<ellipse cx="{x + w / 2}" cy="{y + h / 2}" rx="{w / 2}" ry="{h / 2}" {style}/>'
    elif kind in ("triangle", "diamond", "star5", "hexagon"):
        n = {"triangle": 3, "diamond": 4, "star5": 10, "hexagon": 6}[kind]
        points = []
        for i in range(n):
            angle = math.tau * i / n
            r = 0.42 if kind == "star5" and i % 2 else 1
            points.append((r * math.sin(angle), -r * math.cos(angle)))
        xs, ys = zip(*points)
        coords = " ".join(
            f"{x + w * (a - min(xs)) / (max(xs) - min(xs))},{y + h * (b - min(ys)) / (max(ys) - min(ys))}"
            for a, b in points
        )
        svg = f'<polygon points="{coords}" {style}/>'
    else:
        svg = _rect(box, style + (' rx="3"' if kind == "roundRect" else ""))
        if kind not in ("rect", "roundRect", "textBox", "") or child(
            props, A, "custGeom"
        ):
            warn("partial", "特殊図形を矩形で近似")
    body = child(node, P, "txBody")
    role = obj.get("role")
    placeholder = child(child(child(node, P, "nvSpPr"), P, "nvPr"), P, "ph")
    if obj.get("id") == "title" or attr(placeholder, "type") in ("ctrTitle", "title"):
        role = "title"
    target = {"title": 0.85, "caption": 0.75, "note": 0.75}.get(
        role, 0.90 if fill == "none" else 0.80
    )
    return svg + (
        _text(body, box, theme, fill, limit, warn, measurements, target, ink)
        if body
        else ""
    )


def _images(deck, rels, assets):
    result = {}
    for ref, (kind, path) in rels.items():
        if kind != R + "/image" or path not in deck.parts:
            continue
        raw = deck.parts[path]
        for sig, mime in [(b"\x89PNG\r\n\x1a\n", "png"), (b"\xff\xd8\xff", "jpeg")]:
            if raw.startswith(sig):
                if path not in assets:
                    assets[path] = (
                        f"data:image/{mime};base64," + base64.b64encode(raw).decode()
                    )
                result[ref] = assets[path]
    return result


def _width_hint(metrics, obj, objects, slide_width, gap):
    """Only suggest a single horizontal expansion with clear bounding boxes."""
    if not metrics["extra_width_mm"] and not metrics["width_alone_insufficient"]:
        return ""
    width = metrics.pop("recommended_width_mm")
    metrics["estimated_width_mm"] = width
    if metrics["width_alone_insufficient"]:
        return "　幅だけでは解消できません"
    if (
        obj["parent"]
        or obj.get("conflict")
        or obj["type"] != "sp"
        or metrics.get("cell")
    ):
        return "　配置を目視確認"
    x, y, w, h = obj["box_mm"]
    left, right = x, slide_width - x - w
    for other in objects:
        if other is obj:
            continue
        if "box_mm" not in other:
            return "　位置不明の要素あり"
        a, b, u, v = other["box_mm"]
        if b > y + h or b + v < y:
            continue
        if a + u <= x:
            left = min(left, x - a - u - gap)
        elif a >= x + w:
            right = min(right, a - x - w - gap)
        else:
            return "　他の要素と重なるため目視確認"
    if min(left, right) < -1e-6:
        return "　既存の余白不足または領域外を先に確認"
    left, right = [math.floor(max(0, n) * 1000) / 1000 for n in (left, right)]
    metrics.update(left_mm=left, right_mm=right)
    extra = width - w
    if extra > left + right + 1e-8:
        return "　横に広げる空きが不足"
    shift = min(left, max(extra - right, extra / 2))
    metrics.update(recommended_width_mm=width, suggested_x_mm=round(x - shift, 7))
    return f"　幅の候補 {width:g} mm（左へ {shift:.2f} mm）"


def inspect_deck(source, min_font=12, min_gap=0):
    require(
        math.isfinite(min_gap) and min_gap >= 0, "最小余白は0以上のmmで指定してください"
    )
    require(0 <= min_font <= 4000, "文字サイズの下限が不正です")
    deck = Template(source)
    w, h = [s / EMU for s in deck.size]
    require(w > 0 and h > 0 and deck.slide_paths, "表示できるスライドがありません")
    pages = []
    assets = {}
    for path in deck.slide_paths:
        slide = Slide(deck.parts[path])
        try:
            rels = (
                _relationships(deck.parts, path)
                if _rels_path(path) in deck.parts
                else {}
            )
        except (ET.ParseError, KeyError) as exc:
            raise ValueError("スライドの参照情報が不正です") from exc
        layouts = {p for kind, p in rels.values() if kind == R + "/slideLayout"}
        theme = next(
            (layout.colors for layout in deck.layouts if layout.path in layouts), {}
        )
        images = _images(deck, rels, assets)
        issues = []
        visual = []
        objects = [obj for obj, _, _ in slide.items if obj["type"] != "grpSp"]
        svg = []
        targets = []
        checks = []
        for message in slide.warnings:
            if not message.startswith("追跡IDなし"):
                visual.append(
                    {"code": "partial", "message": message, "ids": [], "boxes": []}
                )
        for obj, node, _ in slide.items:
            if obj["type"] == "grpSp":
                continue
            name = obj["id"] or obj["name"] or obj["shape_id"]
            box = obj.get("box_mm")

            def warn(
                code,
                message,
                name=name,
                box=box,
                issues=issues,
                visual=visual,
                **metrics,
            ):
                issue = {
                    **metrics,
                    "code": code,
                    "message": message,
                    "ids": [name],
                    "boxes": [box] if box else [],
                }
                bucket = issues if code == "outside" else visual
                if issue not in bucket:
                    bucket.append(issue)

            if not box:
                warn("partial", "回転・継承などで位置を取得できません")
                continue
            x, y, bw, bh = box
            if min(x, y, w - x - bw, h - y - bh) < -0.01:
                warn("outside", "スライド領域外")
            ink = box.copy()
            measurements = []
            before = len(visual)
            content = _shape(
                obj, node, theme, min_font, warn, images, ink, measurements
            )
            for entry in measurements:
                hint = _width_hint(entry, obj, objects, w, min_gap)
                if hint:
                    for review in visual[before:]:
                        if "width_usage" in review and review.get("cell") == entry.get(
                            "cell"
                        ):
                            review.pop("recommended_width_mm", None)
                            review.update(entry)
                            review["message"] += hint
                checks.append({"id": name, **entry})
            if obj.get("text", "").strip() or obj["type"] in ("pic", "graphicFrame"):
                targets.append((name, ink, ink != box))
            svg.append(f"<g><title>{escape(name)}</title>{content}</g>")
        for (a, first, estimated_a), (b, second, estimated_b) in combinations(
            targets, 2
        ):
            bucket = visual if estimated_a or estimated_b else issues
            x, y, u, v = first
            p, q, r, s = second
            dx = min(x + u, p + r) - max(x, p)
            dy = min(y + v, q + s) - max(y, q)
            if min(dx, dy) > 0.5:
                bucket.append(
                    {
                        "code": "overlap",
                        "message": "内容の重なり",
                        "ids": [a, b],
                        "boxes": [first, second],
                    }
                )
            elif max(dx, dy) > 0.5 and 1e-6 < -min(dx, dy) < min_gap - 1e-6:
                gap = round(-min(dx, dy), 3)
                extra = round(min_gap - gap, 3)
                axis = "x" if dx < 0 else "y"
                direction = "横" if dx < 0 else "縦"
                bucket.append(
                    {
                        "code": "gap",
                        "ids": [a, b],
                        "boxes": [first, second],
                        "axis": axis,
                        "gap_mm": gap,
                        "target_gap_mm": min_gap,
                        "extra_gap_mm": extra,
                        "message": f"{direction}の余白 {gap:g} mm（あと {extra:g} mm）",
                    }
                )
        pages.append(
            {
                "issues": issues,
                "visual_review": visual,
                "svg": "".join(svg),
                "text_checks": checks,
            }
        )
        slide.doc.unlink()
    return {"width": w, "height": h, "pages": pages}


def viewer(report, name):
    import json

    compact = {
        **report,
        "pages": [
            {
                "issues": p["issues"],
                "visual_review": p["visual_review"],
                "svg": p["svg"],
            }
            for p in report["pages"]
        ],
    }
    data = json.dumps(compact, ensure_ascii=False).replace("<", "\\u003c")
    return _HTML.replace("@NAME@", escape(name).replace("@", "&#64;")).replace(
        "@DATA@", data
    )


_HTML = """<!doctype html><html lang="ja"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; script-src 'unsafe-inline'">
<title>スライド検査</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#eef2f6;color:#1b344c;font:14px system-ui,sans-serif}
header,nav,main{display:flex;align-items:center;gap:14px}header{background:#152f48;color:white;padding:16px 3vw}
header strong{font-size:18px}header span{color:#a6e8df}header b{margin-left:auto}
nav{padding:18px 3vw;flex-wrap:wrap}button,select{border:1px solid #c9d5e0;background:white;padding:8px 14px;border-radius:7px;font:inherit;color:inherit;cursor:pointer}
button:hover,button.active{background:#fff1d9;border-color:#cf7a00}button:disabled{opacity:.4}label{cursor:pointer}
main{align-items:flex-start;padding:0 3vw;gap:2vw}article{flex:1;min-width:0;overflow:auto}
svg{display:block;background:white;width:100%;font-family:"Meiryo UI","Noto Sans CJK JP",sans-serif}
aside{background:white;border-radius:10px;width:295px;padding:18px;max-height:74vh;overflow:auto}
h2{font-size:17px;margin:0 0 14px}aside button{width:100%;text-align:left;margin:4px 0;overflow-wrap:anywhere}
small{display:block;color:#607487;margin-top:5px}footer{margin:15px 3vw;line-height:1.8;color:#53687d}
#highlight{pointer-events:none}#zoom{margin-left:auto}input{accent-color:#007970}
@media(max-width:850px){main{display:block}aside{margin-top:15px;width:100%}header{flex-wrap:wrap}}
</style>
<header><strong>スライド検査</strong><span>簡易表示</span> @NAME@ <b id="total"></b></header>
<nav><button id="prev">← 前へ</button><select aria-label="ページ" id="pages"></select><button id="next">次へ →</button>
<select id="mode" aria-label="確認方法"><option value="issues">機械検査</option><option value="visual_review">目視確認</option></select><button id="jump">次の指摘へ</button><label><input type="checkbox" id="show" checked> 指摘を表示</label>
<select aria-label="倍率" id="zoom"><option value="100">全体表示</option><option>150%</option><option>200%</option></select></nav>
<main><article><svg id="canvas" xmlns="http://www.w3.org/2000/svg">
<defs><marker id="arrow" viewBox="0 0 10 10" refX="10" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse"><path d="M0 0L10 5L0 10Z" fill="#396781"/></marker></defs>
<g id="slide"></g><g id="highlight"></g></svg></article>
<aside><h2 id="heading"></h2><div id="list"></div></aside></main>
<footer>← → キーで移動。指摘を選ぶと対象を強調します。再選択で解除できます。<br>
目視候補は推定です。指摘がないページも画像で確認してください。背景、テーマ、特殊図形、グラフなどは簡略化しています。最終確認は PowerPoint で行ってください。</footer>
<script>
const data=@DATA@;
const el=id=>document.getElementById(id), pages=data.pages, menu=el('pages');
let index=0, selected=-1;
el('canvas').setAttribute('viewBox',[0,0,data.width,data.height].join(' '));
const items=p=>p[el('mode').value];
function populate(){
 menu.replaceChildren();
 pages.forEach((p,i)=>menu.add(new Option((i+1)+' / '+pages.length+'　'+items(p).length+' 件',i)));
 el('jump').disabled=!pages.some(p=>items(p).length);
 render(index);
}
el('total').textContent=pages.length+' 枚　機械検査 '+pages.reduce((s,p)=>s+p.issues.length,0)+' 件　目視候補 '+pages.reduce((s,p)=>s+p.visual_review.length,0)+' 件';
function mark(){
 const g=el('highlight');g.replaceChildren();
 items(pages[index]).forEach((issue,i)=>{
 el('list').children[i].classList.toggle('active',selected===i);
 if(!el('show').checked || selected>=0 && selected!==i)return;
 for(const [x,y,w,h] of issue.boxes){
 const rect=document.createElementNS(g.namespaceURI,'rect');
 const color=issue.code==='partial'?'#2675d9':issue.severity==='warning'||issue.code==='gap'?'#c47900':'#e14616';
 for(const [k,v] of Object.entries({x:Math.max(0,x),y:Math.max(0,y),width:Math.max(1,Math.min(x+w,data.width)-Math.max(0,x)),height:Math.max(1,Math.min(y+h,data.height)-Math.max(0,y)),stroke:color,'stroke-width':.85,fill:color,'fill-opacity':.08}))rect.setAttribute(k,v);
 g.append(rect);
 }
 });
}
function render(i){
 if(i<0||i>=pages.length)return;
 menu.selectedIndex=index=i;selected=-1;
 el('prev').disabled=i===0;el('next').disabled=i===pages.length-1;
 const page=pages[i];el('slide').innerHTML=page.svg;
 el('heading').textContent=(el('mode').value==='issues'?'機械検査　':'目視候補　')+items(page).length+' 件';
 el('list').replaceChildren();
 items(page).forEach((item,j)=>{
 const b=document.createElement('button'),s=document.createElement('small');
 b.textContent=item.message;s.textContent=item.ids.join(' / ');b.append(s);
 b.onclick=()=>{selected=selected===j?-1:j;el('show').checked=true;mark()};el('list').append(b);
 });mark();
}
menu.onchange=()=>render(menu.selectedIndex);
el('prev').onclick=()=>render(index-1);el('next').onclick=()=>render(index+1);
el('mode').onchange=populate;
el('jump').onclick=()=>{for(let k=1;k<=pages.length;k++){let i=(index+k)%pages.length;if(items(pages[i]).length){render(i);break}}};
el('show').onchange=mark;
el('zoom').onchange=e=>el('canvas').style.width=parseInt(e.target.value)+'%';
document.onkeydown=e=>{if(e.target.tagName!=='SELECT'&&['ArrowLeft','ArrowRight'].includes(e.key))render(index+(e.key==='ArrowLeft'?-1:1))};
populate();
</script></html>"""
