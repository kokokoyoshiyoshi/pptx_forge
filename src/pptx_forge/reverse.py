"""Round-trip a presentation as editable JSON and its original OPC parts."""

import filecmp
import json
import re
import struct
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from .drawing import require
from .office import preview
from .ole import unpack
from .package import A, P, R
from .patch import Presentation
from .sync import Slide, attr, child, elements, inventory, save_json
from .template import Template, _relationships, _rels_path

FORMAT = "pptx-forge-reverse-v1"


def is_reverse(spec):
    return isinstance(spec, dict) and spec.get("format") == FORMAT


def _links(deck, part):
    if _rels_path(part) not in deck.parts:
        return {}
    try:
        return _relationships(deck.parts, part)
    except (KeyError, ET.ParseError) as exc:
        raise ValueError(f"参照情報が不正です: {part}") from exc


def _asset_path(name, index, chart_book):
    # Archive names are untrusted. Generate unique local paths even on Windows.
    path = PurePosixPath(name)
    require(
        name
        and not path.is_absolute()
        and ".." not in path.parts
        and "\\" not in name
        and ":" not in name,
        "不正なパッケージ内パスです",
    )
    basename = re.sub(r"[^a-zA-Z0-9._-]", "_", path.name)[:100].rstrip(".")
    folder = "parts"
    if chart_book:
        folder = "charts"
    elif name.startswith("ppt/embeddings/"):
        folder = "attachments"
    elif name.startswith("ppt/media/"):
        folder = (
            "media"
            if path.suffix.lower()
            in {".mp4", ".avi", ".mov", ".wav", ".m4a", ".mp3", ".wmv", ".wma"}
            else "images"
        )
    return f"{folder}/{index:05}_{basename}"


def _chart_books(deck):
    return {
        target
        for name in deck.parts
        if name.startswith("ppt/charts/") and name.endswith(".xml")
        for kind, target in _links(deck, name).values()
        if kind == R + "/package" and target.lower().endswith(".xlsx")
    }


def _notes(raw):
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise ValueError("ノートの XML が不正です") from exc
    lines = []
    for shape in root.iter(f"{{{P}}}sp"):
        placeholder = shape.find(f".//{{{P}}}ph")
        if placeholder is not None and placeholder.get("type") != "body":
            continue
        for paragraph in shape.iter(f"{{{A}}}p"):
            lines.append(
                "".join(
                    "\n" if n.tag == f"{{{A}}}br" else n.text or ""
                    for n in paragraph.iter()
                    if n.tag in (f"{{{A}}}t", f"{{{A}}}br")
                )
            )
    return "\n".join(lines)


def _appearance(node):
    """Expose directly specified styles. Inherited values stay in the master/theme."""
    props = child(node, P, "spPr")
    style = {}
    preset = attr(child(props, A, "prstGeom"), "prst")
    if preset:
        style["preset"] = preset
    line = child(props, A, "ln")
    for key, part in (("fill", props), ("stroke", line)):
        if child(part, A, "noFill"):
            style[key] = "none"
        for color in elements(child(part, A, "solidFill")):
            style[key] = {color.localName: attr(color, "val")}
    if line:
        for key in ("headEnd", "tailEnd", "prstDash"):
            value = attr(child(line, A, key), "val" if key == "prstDash" else "type")
            if value:
                style[key] = value
        if attr(line, "w").isdigit():
            style["line_pt"] = int(attr(line, "w")) / 12700
    body = child(node, P, "txBody")
    if body:
        runs = []
        for run in body.getElementsByTagNameNS(A, "rPr"):
            details = {
                key: attr(run, key) for key in ("b", "i", "u") if run.hasAttribute(key)
            }
            for script in ("latin", "ea", "cs"):
                font = attr(child(run, A, script), "typeface")
                if font:
                    details[script] = font
            for color in elements(child(run, A, "solidFill")):
                details["color"] = {color.localName: attr(color, "val")}
            runs.append(details)
        style["runs"] = runs
    return style


def _description(deck, files):
    state = inventory(deck)
    # Normalize tuple-valued group identifiers for comparison with reloaded JSON.
    slides = json.loads(json.dumps(state["slides"]))
    for slide, path in zip(slides, deck.slide_paths):
        slide["part"] = path
        slide["references"] = {
            rid: {"kind": kind.rsplit("/", 1)[-1], "part": target}
            for rid, (kind, target) in _links(deck, path).items()
        }
        for obj, (_, node, _) in zip(slide["objects"], Slide(deck.parts[path]).items):
            appearance = _appearance(node)
            if appearance:
                obj["appearance"] = appearance
            if obj["type"] not in ("pic", "graphicFrame"):
                continue
            refs = set()
            for element in node.getElementsByTagName("*"):
                for key in ("id", "embed", "link"):
                    rid = element.getAttributeNS(R, key)
                    if rid in slide["references"]:
                        refs.add(rid)
            obj["references"] = sorted(refs)
        for ref in slide["references"].values():
            if ref["kind"] in ("chart", "chartEx"):
                ref["workbooks"] = [
                    target
                    for kind, target in _links(deck, ref["part"]).values()
                    if kind == R + "/package"
                ]
        if any(ref["kind"] == "diagramData" for ref in slide["references"].values()):
            slide["warnings"].append("SmartArt は元の XML を保持します")
    return {
        "format": FORMAT,
        "size_mm": state["size_mm"],
        "layouts": json.loads(json.dumps(deck.describe()["layouts"])),
        "slides": slides,
        "parts": files,
        "changes": [],
    }


def _object_edit(before, after, page):
    require(
        isinstance(after, dict) and before.keys() == after.keys(),
        "図形の項目が異なります",
    )
    edit = {}
    for key, value in after.items():
        old = before[key]
        if key == "chart_cells" and isinstance(value, dict):
            require(
                all(type(v) is not bool for v in value.values()), "グラフの値が不正です"
            )
        if old == value:
            continue
        if key in ("chart_cells", "table_cells"):
            require(
                isinstance(value, dict) and value.keys() == old.keys(),
                "セル範囲を変更できません",
            )
            edit[key] = {k: v for k, v in value.items() if v != old[k]}
        elif key == "font_pt":
            if isinstance(value, list) and value and all(v == value[0] for v in value):
                value = value[0]
            require(
                type(value) in (int, float),
                "font_pt の変更には単一の数値を指定してください",
            )
            edit[key] = value
        elif (
            key == "box_mm"
            and isinstance(value, list)
            and len(value) == 4
            and value[2:] == old[2:]
        ):
            require(all(type(v) in (int, float) for v in value), "座標が不正です")
            edit["move_mm"] = [value[i] - old[i] for i in (0, 1)]
        elif key in ("name", "text", "box_mm", "points_mm"):
            edit[key] = value
        else:
            raise ValueError(f"{page}ページの {key} は参照専用です")
    if edit:
        edit["slide"] = page
        if before["id"]:
            edit["id"] = before["id"]
            if before["segment"]:
                edit["segment"] = int(before["segment"])
        else:
            edit["shape_id"] = int(before["shape_id"])
            edit["expected_name"] = before["name"]
    return edit


def _changes(original, spec):
    require(original.keys() == spec.keys(), "逆変換 JSON の項目が異なります")
    for key in ("layouts", "size_mm"):
        require(spec[key] == original[key], f"{key} は参照専用です")
    edits = []
    slides = spec["slides"]
    require(
        isinstance(slides, list) and len(slides) == len(original["slides"]),
        "ページ数が異なります",
    )
    for page, (before, after) in enumerate(zip(original["slides"], slides), 1):
        require(
            isinstance(after, dict) and before.keys() == after.keys(),
            "ページの項目が異なります",
        )
        require(
            all(before[k] == after[k] for k in before if k != "objects"),
            "ページ情報は参照専用です",
        )
        objects = after["objects"]
        require(
            isinstance(objects, list) and len(objects) == len(before["objects"]),
            "図形数が異なります",
        )
        for old, new in zip(before["objects"], objects):
            edit = _object_edit(old, new, page)
            if edit:
                edits.append(edit)
    extra = spec["changes"]
    require(isinstance(extra, list), "changes は変更配列です")
    require(
        not edits or not any(isinstance(e, dict) and "slide_order" in e for e in extra),
        "並べ替え時は図形の修正も changes に指定してください",
    )
    return edits + extra


def _files(spec, base):
    files = spec.get("parts")
    require(isinstance(files, dict) and files, "パッケージの部品一覧が必要です")
    root = Path(base).resolve()
    for index, (name, relative) in enumerate(sorted(files.items()), 1):
        require(isinstance(name, str) and isinstance(relative, str), "不正な部品名です")
        expected = _asset_path(name, index, relative.startswith("charts/"))
        require(relative == expected, f"部品のパスが不正です: {name}")
        path = root / relative
        require(
            path.resolve().is_relative_to(root) and path.is_file(),
            f"部品を読み込めません: {relative}",
        )
        yield name, path


def snapshot_parts(spec, base, revision):
    for _, path in _files(spec, base):
        dest = revision / path.parent.name / path.name
        dest.parent.mkdir(exist_ok=True)
        with dest.open("xb") as stream:
            stream.write(path.read_bytes())


def rebuild(spec, base, output=None, *, template=None, layout=None):
    require(
        template is None and layout is None, "逆変換 JSON は元のレイアウトを使用します"
    )
    with TemporaryDirectory() as work:
        source = Path(work) / "source.pptx"
        with ZipFile(source, "w", ZIP_DEFLATED) as archive:
            for name, path in _files(spec, base):
                archive.writestr(name, path.read_bytes())
        deck = Template(source)
        edits = _changes(_description(deck, spec["parts"]), spec)
        if edits:
            plan = Presentation(source).plan(edits)
            if output is not None:
                plan.save_as(output)
        elif output is not None:
            output.parent.mkdir(parents=True, exist_ok=True)
            dest = output.open("xb")
            try:
                with dest:
                    dest.write(source.read_bytes())
            except OSError:
                output.unlink(missing_ok=True)
                raise


def reverse(source, output, renderer="auto"):
    """Extract, rebuild and compare all part bytes before publishing the directory."""
    require(
        renderer in ("auto", "powerpoint", "libreoffice", "none"), "描画方法が不正です"
    )
    deck = Template(source)
    target = Path(output)
    if target.exists() or target.is_symlink():
        raise FileExistsError(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=target.parent) as work:
        folder = Path(work) / "extracted"
        folder.mkdir()
        books = _chart_books(deck)
        files = {}
        for index, (name, data) in enumerate(sorted(deck.parts.items()), 1):
            relative = _asset_path(name, index, name in books)
            dest = folder / relative
            dest.parent.mkdir(exist_ok=True)
            dest.write_bytes(data)
            files[name] = relative
        spec = _description(deck, files)
        warnings = []
        unpacked = {}
        for name, relative in files.items():
            if not relative.startswith("attachments/") or not name.lower().endswith(
                ".bin"
            ):
                continue
            try:
                label, payload = unpack(deck.parts[name])
            except (ValueError, struct.error, BadZipFile) as exc:
                warnings.append(f"{name}: OLE 原本のみ保存 ({exc})")
                continue
            attachment = f"attachments/{Path(relative).stem}_{label}"
            (folder / attachment).write_bytes(payload)
            unpacked[name] = attachment
        for i, page in enumerate(spec["slides"], 1):
            warnings.extend(f"{i}: {item}" for item in page["warnings"])
            for ref in page["references"].values():
                if ref["kind"] == "notesSlide" and ref["part"] in deck.parts:
                    dest = folder / "notes" / f"slide_{i:02}.txt"
                    dest.parent.mkdir(exist_ok=True)
                    dest.write_text(_notes(deck.parts[ref["part"]]), encoding="utf-8")
        save_json(folder / "spec.json", spec)
        rebuilt = Path(work) / "rebuilt.pptx"
        rebuild(
            json.loads((folder / "spec.json").read_text(encoding="utf-8")),
            folder,
            rebuilt,
        )
        checked = Template(rebuilt)
        different = sorted(
            k
            for k in deck.parts.keys() | checked.parts.keys()
            if deck.parts.get(k) != checked.parts.get(k)
        )
        report = {
            "pages": len(deck.ids),
            "source_sha256": deck.digest,
            "parts_compared": len(files),
            "changed_parts": different,
            "unpacked": unpacked,
            "assets": {k: v for k, v in files.items() if not v.startswith("parts/")},
            "warnings": warnings,
            "preview": {"renderer": "none"},
            "changed_preview_pages": None,
        }
        if renderer != "none":
            try:
                previews = folder / "previews"
                report["preview"] = preview(rebuilt, previews, renderer)
                engine = report["preview"]["renderer"]
                if engine != "none":
                    reference = Path(work) / "original"
                    preview(deck.path, reference, engine)
                    report["changed_preview_pages"] = [
                        i
                        for i in range(1, len(deck.ids) + 1)
                        if not filecmp.cmp(
                            reference / f"slide_{i:02}.png",
                            previews / f"slide_{i:02}.png",
                            shallow=False,
                        )
                    ]
            except (ValueError, OSError) as exc:
                warnings.append(str(exc))
        save_json(folder / "report.json", report)
        folder.rename(target)
    return report
