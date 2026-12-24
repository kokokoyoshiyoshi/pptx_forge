"""Pre-distribution hygiene inspection, safe sanitization, and cross-slide consistency checks."""

import math
import posixpath
import re
import unicodedata
from collections import defaultdict
from contextlib import suppress
from pathlib import Path
from urllib.parse import unquote
from xml.dom import minidom
from xml.etree import ElementTree as ET
from xml.parsers.expat import ExpatError
from zipfile import ZIP_DEFLATED, ZipFile

from .chart_edit import read_chart, text_content
from .data import column
from .drawing import TRACKING, require
from .package import CX, A, C, P, R, opc_xml
from .sync import Slide, body_text, child, save_json, table_cells
from .template import (
    P14,
    PRESENTATION,
    RELATIONS,
    TYPES,
    Template,
    _relationships,
    _rels_path,
)

CORE_PROPS_PATH = "docProps/core.xml"
APP_PROPS_PATH = "docProps/app.xml"
CUSTOM_PROPS_PATH = "docProps/custom.xml"

CORE_SENSITIVE_FIELDS = (
    "creator",
    "lastModifiedBy",
    "title",
    "subject",
    "description",
    "keywords",
    "category",
    "lastPrinted",
)
APP_SENSITIVE_FIELDS = ("Company", "Manager", "Template", "HyperlinkBase")
NON_NOTE_PLACEHOLDERS = {"sldNum", "sldImg", "hdr", "ftr", "dt"}
COMMENT_REL_SUFFIXES = (
    "/comments",
    "/comment",
    "/threadedComment",
    "/commentAuthors",
    "/authors",
)

# Units recognized when attached to numbers (longer alternatives first).
_UNIT_PATTERNS = (
    "%",
    "％",
    "℃",
    "°C",
    "°c",
    "°",
    "GWh",
    "MWh",
    "kWh",
    "GW",
    "MW",
    "kW",
    "GHz",
    "MHz",
    "kHz",
    "Hz",
    "MPa",
    "kPa",
    "Pa",
    "mL",
    "ml",
    "mg",
    "kg",
    "km",
    "cm",
    "mm",
    "ms",
    "mV",
    "mA",
    "ppm",
    "ppb",
    "mol",
    "pt",
    "sec",
    "min",
    "hr",
    "USD",
    "JPY",
    "兆円",
    "億円",
    "万円",
    "千円",
    "円",
    "ドル",
    "週間",
    "ヶ月",
    "か月",
    "カ月",
    "時間",
    "ページ",
    "ポイント",
    "項目",
    "件",
    "人",
    "名",
    "社",
    "台",
    "個",
    "回",
    "倍",
    "点",
    "日",
    "週",
    "月",
    "年",
    "分",
    "秒",
    "頁",
    "枚",
    "種",
    "W",
    "V",
    "A",
    "L",
    "g",
    "m",
    "s",
    "h",
)
_UNIT_REGEX = "|".join(re.escape(u) for u in _UNIT_PATTERNS)
_NUMBER_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_.Ａ-Ｚａ-ｚ０-９])"
    r"(?P<prefix>[¥￥$])?"
    r"(?P<num>[+\-－−]?(?:[0-9０-９]{1,3}(?:[,，][0-9０-９]{3})+|[0-9０-９]+)(?:[.．][0-9０-９]+)?)"
    r"(?![.．][0-9０-９])"
    r"(?P<space>[ \t\u3000]*)"
    r"(?P<unit>" + _UNIT_REGEX + r")?"
    r"(?![A-Za-z0-9_])"
)
_HEADER_UNIT_RE = re.compile(
    r"[\(（\[【]\s*(?P<unit>" + _UNIT_REGEX + r")\s*[\)）\]】]"
)
_CLAUSE_SPLIT_RE = re.compile(r"[\n。、，;；]|(?:\s*/\s*)")
_SUMMARY_WORDS_RE = re.compile(
    r"合計|総計|小計|全体|平均|差分|差|増減|total|sum|avg|mean|diff",
    re.IGNORECASE,
)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rels_owner_dir(rels_path: str) -> str:
    if rels_path == "_rels/.rels":
        return ""
    return posixpath.dirname(posixpath.dirname(rels_path))


def _resolve_target(base_dir: str, target: str) -> str:
    joined = posixpath.join(base_dir, unquote(target))
    return posixpath.normpath(joined).lstrip("/")


def _all_referenced_parts(parts: dict[str, bytes]) -> set[str]:
    referenced: set[str] = set()
    for name, raw in parts.items():
        if not name.endswith(".rels"):
            continue
        base_dir = _rels_owner_dir(name)
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            continue
        for rel in root:
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            if not target:
                continue
            resolved = _resolve_target(base_dir, target)
            referenced.add(resolved.casefold())
    return referenced


def _extract_notes_text(raw: bytes) -> str:
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        return ""
    chunks: list[str] = []
    for sp in root.iter(f"{{{P}}}sp"):
        ph = sp.find(f"{{{P}}}nvSpPr/{{{P}}}nvPr/{{{P}}}ph")
        if ph is not None and ph.get("type", "") in NON_NOTE_PLACEHOLDERS:
            continue
        tx = sp.find(f"{{{P}}}txBody")
        if tx is None:
            continue
        paras: list[str] = []
        for p in tx.findall(f"{{{A}}}p"):
            parts_text: list[str] = []
            for child_el in p:
                local = _local(child_el.tag)
                if local == "br":
                    parts_text.append("\n")
                elif local in ("r", "fld"):
                    for t in child_el.findall(f"{{{A}}}t"):
                        if t.text:
                            parts_text.append(t.text)
            paras.append("".join(parts_text))
        text = "\n".join(paras).strip()
        if text:
            chunks.append(text)
    return "\n".join(chunks)


def _load_comment_authors(parts: dict[str, bytes]) -> dict[str, str]:
    authors: dict[str, str] = {}
    for candidate in ("ppt/commentAuthors.xml", "ppt/authors.xml"):
        raw = parts.get(candidate)
        if not raw:
            continue
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            continue
        for el in root.iter():
            local = _local(el.tag)
            if local in ("cmAuthor", "author"):
                aid = el.get("id")
                name = el.get("name") or el.get("initials") or el.get("userId")
                if aid is not None and name:
                    authors[aid] = name
    return authors


def _extract_comments_from_part(
    raw: bytes, path: str, slide_num: int | None, authors: dict[str, str]
) -> list[dict]:
    entries: list[dict] = []
    try:
        root = ET.fromstring(raw)
    except ET.ParseError:
        return [
            {
                "slide": slide_num,
                "path": path,
                "author": None,
                "date": None,
                "text": "",
            }
        ]
    for el in root.iter():
        if _local(el.tag) != "cm":
            continue
        author_id = el.get("authorId")
        author = authors.get(author_id, author_id) if author_id else None
        dt = el.get("dt") or el.get("created")
        text_parts: list[str] = []
        for sub in el:
            sub_local = _local(sub.tag)
            if sub_local == "text" and sub.text:
                text_parts.append(sub.text)
            elif sub_local == "txBody":
                for t in sub.iter(f"{{{A}}}t"):
                    if t.text:
                        text_parts.append(t.text)
        entries.append(
            {
                "slide": slide_num,
                "path": path,
                "author": author,
                "date": dt,
                "text": "".join(text_parts).strip(),
            }
        )
    if not entries:
        entries.append(
            {
                "slide": slide_num,
                "path": path,
                "author": None,
                "date": None,
                "text": "",
            }
        )
    return entries


def _is_comment_rel(rel_type: str) -> bool:
    return any(rel_type.endswith(suffix) for suffix in COMMENT_REL_SUFFIXES)


def _inspect_cropped_images(
    slide_num: int, slide_raw: bytes, rels: dict[str, tuple[str, str]]
) -> list[dict]:
    cropped: list[dict] = []
    try:
        root = ET.fromstring(slide_raw)
    except ET.ParseError:
        return cropped
    for container_tag in (f"{{{P}}}pic", f"{{{P}}}sp"):
        for node in root.iter(container_tag):
            is_pic = container_tag == f"{{{P}}}pic"
            blip_fill = (
                node.find(f"{{{P}}}blipFill")
                if is_pic
                else node.find(f"{{{P}}}spPr/{{{A}}}blipFill")
            )
            if blip_fill is None:
                continue
            src_rect = blip_fill.find(f"{{{A}}}srcRect")
            if src_rect is None:
                continue
            vals: dict[str, int] = {}
            for key in ("l", "t", "r", "b"):
                raw_val = src_rect.get(key, "0")
                try:
                    vals[key] = int(raw_val)
                except ValueError:
                    vals[key] = 0
            if not any(v > 0 for v in vals.values()):
                continue
            nv_tag = "nvPicPr" if is_pic else "nvSpPr"
            meta = node.find(f"{{{P}}}{nv_tag}/{{{P}}}cNvPr")
            shape_id = meta.get("id") if meta is not None else None
            name = meta.get("name") if meta is not None else None
            ident = (
                meta.find(f".//{{{TRACKING}}}identity") if meta is not None else None
            )
            track_id = ident.get("id") if ident is not None else None
            blip = blip_fill.find(f"{{{A}}}blip")
            rid = blip.get(f"{{{R}}}embed") if blip is not None else None
            img_part = rels.get(rid, ("", ""))[1] if rid else None
            cropped.append(
                {
                    "slide": slide_num,
                    "id": track_id,
                    "shape_id": shape_id,
                    "name": name,
                    "image_part": img_part or None,
                    "crop_pct": {
                        "left": round(vals["l"] / 1000, 3),
                        "top": round(vals["t"] / 1000, 3),
                        "right": round(vals["r"] / 1000, 3),
                        "bottom": round(vals["b"] / 1000, 3),
                    },
                }
            )
    return cropped


def _inspect_document_properties(parts: dict[str, bytes]) -> list[dict]:
    found: list[dict] = []
    for path, fields in (
        (CORE_PROPS_PATH, CORE_SENSITIVE_FIELDS),
        (APP_PROPS_PATH, APP_SENSITIVE_FIELDS),
    ):
        raw = parts.get(path)
        if not raw:
            continue
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            continue
        allowed = set(fields)
        for el in root:
            field = _local(el.tag)
            value = (el.text or "").strip()
            if field in allowed and value:
                found.append({"part": path, "field": field, "value": value})
    custom_raw = parts.get(CUSTOM_PROPS_PATH)
    if custom_raw:
        try:
            root = ET.fromstring(custom_raw)
        except ET.ParseError:
            root = None
        if root is not None:
            for el in root:
                if _local(el.tag) != "property":
                    continue
                prop_name = el.get("name", "")
                prop_val = "".join(el.itertext()).strip()
                if prop_name or prop_val:
                    found.append(
                        {
                            "part": CUSTOM_PROPS_PATH,
                            "field": prop_name or "custom",
                            "value": prop_val,
                        }
                    )
    return found


def inspect_hygiene(pptx_path: str | Path) -> dict:
    """Inspect a PPTX package read-only for pre-distribution hygiene risks."""
    path = Path(pptx_path)
    deck = Template(path)
    hidden_slides: list[dict] = []
    notes: list[dict] = []
    comments: list[dict] = []
    cropped_images: list[dict] = []

    authors = _load_comment_authors(deck.parts)
    seen_notes: set[str] = set()
    seen_comments: set[str] = set()

    for idx, (sid, slide_path) in enumerate(zip(deck.ids, deck.slide_paths), 1):
        slide_raw = deck.parts[slide_path]
        slide_root = ET.fromstring(slide_raw)
        show = slide_root.get("show")
        if show in ("0", "false"):
            hidden_slides.append(
                {"slide": idx, "slide_id": sid, "path": slide_path, "show": show}
            )
        rels: dict[str, tuple[str, str]] = {}
        if _rels_path(slide_path) in deck.parts:
            rels = _relationships(deck.parts, slide_path)
        for rel_type, target in rels.values():
            if rel_type == R + "/notesSlide" and target in deck.parts:
                seen_notes.add(target)
                text = _extract_notes_text(deck.parts[target])
                if text:
                    notes.append(
                        {
                            "slide": idx,
                            "path": target,
                            "text": text,
                            "chars": len(text),
                        }
                    )
            elif _is_comment_rel(rel_type) and target in deck.parts:
                seen_comments.add(target)
                comments.extend(
                    _extract_comments_from_part(deck.parts[target], target, idx, authors)
                )
        cropped_images.extend(_inspect_cropped_images(idx, slide_raw, rels))

    # Detect any unlinked notesSlide or comment parts still stored in the package.
    for part_name in sorted(deck.parts):
        lower = part_name.lower()
        if (
            lower.startswith("ppt/notesslides/notesslide")
            and lower.endswith(".xml")
            and part_name not in seen_notes
        ):
            text = _extract_notes_text(deck.parts[part_name])
            if text:
                notes.append(
                    {
                        "slide": None,
                        "path": part_name,
                        "text": text,
                        "chars": len(text),
                    }
                )
        elif (
            lower.startswith("ppt/comments/")
            and lower.endswith(".xml")
            and part_name not in seen_comments
        ):
            seen_comments.add(part_name)
            comments.extend(
                _extract_comments_from_part(
                    deck.parts[part_name], part_name, None, authors
                )
            )

    document_properties = _inspect_document_properties(deck.parts)

    referenced = _all_referenced_parts(deck.parts)
    unreferenced_media = [
        {"path": part_name, "size_bytes": len(deck.parts[part_name])}
        for part_name in sorted(deck.parts)
        if part_name.startswith("ppt/media/")
        and not part_name.endswith("/")
        and part_name.casefold() not in referenced
    ]

    summary = {
        "hidden_slides": len(hidden_slides),
        "notes": len(notes),
        "comments": len(comments),
        "cropped_images": len(cropped_images),
        "document_properties": len(document_properties),
        "unreferenced_media": len(unreferenced_media),
    }
    summary["total"] = sum(summary.values())
    return {
        "source": str(path),
        "sha256": deck.digest,
        "slides": len(deck.slide_paths),
        "hidden_slides": hidden_slides,
        "notes": notes,
        "comments": comments,
        "cropped_images": cropped_images,
        "document_properties": document_properties,
        "unreferenced_media": unreferenced_media,
        "summary": summary,
    }


def _drop_content_type_overrides(types_root: ET.Element, removed_paths: set[str]) -> None:
    targets = {p.lstrip("/").casefold() for p in removed_paths}
    for el in list(types_root):
        part_name = el.get("PartName")
        if part_name and part_name.lstrip("/").casefold() in targets:
            types_root.remove(el)


def _clear_notes_body(raw: bytes) -> tuple[bytes, bool]:
    """Remove text from presenter note bodies while preserving valid OOXML structure."""
    try:
        doc = minidom.parseString(raw)
    except ExpatError:
        return raw, False
    changed = False
    for sp in doc.getElementsByTagNameNS(P, "sp"):
        ph = next(iter(sp.getElementsByTagNameNS(P, "ph")), None)
        if ph is not None and ph.getAttribute("type") in NON_NOTE_PLACEHOLDERS:
            continue
        tx = next(iter(sp.getElementsByTagNameNS(P, "txBody")), None)
        if tx is None:
            continue
        paragraphs = [
            n
            for n in list(tx.childNodes)
            if n.nodeType == n.ELEMENT_NODE
            and n.namespaceURI == A
            and n.localName == "p"
        ]
        has_text = any(
            (t.firstChild is not None and getattr(t.firstChild, "data", "").strip())
            for p_node in paragraphs
            for t in p_node.getElementsByTagNameNS(A, "t")
        )
        if not has_text:
            continue
        prefix = (paragraphs[0].prefix + ":") if paragraphs and paragraphs[0].prefix else "a:"
        for p_node in paragraphs:
            tx.removeChild(p_node)
        empty_p = doc.createElementNS(A, prefix + "p")
        if not empty_p.prefix:
            empty_p.setAttribute("xmlns", A)
        tx.appendChild(empty_p)
        changed = True
    return (doc.toxml(encoding="utf-8") if changed else raw), changed


def _strip_xml_fields(raw: bytes, fields: tuple[str, ...]) -> tuple[bytes, list[str]]:
    try:
        doc = minidom.parseString(raw)
    except ExpatError:
        return raw, []
    root = doc.documentElement
    if root is None:
        return raw, []
    removed: list[str] = []
    allowed = set(fields)
    for node in list(root.childNodes):
        if node.nodeType != node.ELEMENT_NODE:
            continue
        if node.localName in allowed:
            if text_content(node).strip():
                removed.append(node.localName)
            root.removeChild(node)
    if not removed:
        return raw, []
    return doc.toxml(encoding="utf-8"), removed


def _delete_part(parts: dict[str, bytes], path: str, removed_paths: set[str]) -> None:
    if path in parts:
        del parts[path]
        removed_paths.add(path)
    rels = _rels_path(path)
    if rels in parts:
        del parts[rels]
        removed_paths.add(rels)


def _remove_rels_matching(
    parts: dict[str, bytes], predicate
) -> list[tuple[str, str]]:
    """Remove matching relationships from all .rels files and return (rel_type, resolved_target)."""
    dropped: list[tuple[str, str]] = []
    for name in list(parts):
        if not name.endswith(".rels"):
            continue
        base_dir = _rels_owner_dir(name)
        try:
            root = ET.fromstring(parts[name])
        except ET.ParseError:
            continue
        changed = False
        for rel in list(root):
            if rel.get("TargetMode") == "External":
                continue
            rel_type = rel.get("Type", "")
            target = rel.get("Target", "")
            resolved = _resolve_target(base_dir, target) if target else ""
            if predicate(name, rel_type, resolved):
                root.remove(rel)
                dropped.append((rel_type, resolved))
                changed = True
        if changed:
            parts[name] = opc_xml(root)
    return dropped


def sanitize_deck(
    source: str | Path,
    output: str | Path,
    *,
    remove_hidden_slides: bool = True,
    remove_notes: bool = True,
    remove_comments: bool = True,
    remove_properties: bool = True,
    remove_unreferenced_media: bool = True,
) -> dict:
    """Write a sanitized copy of a PPTX to a new file without modifying the original."""
    source_path = Path(source)
    output_path = Path(output)
    require(output_path.suffix.lower() == ".pptx", "出力は .pptx を指定してください")
    require(
        output_path.resolve() != source_path.resolve(),
        "出力先は入力と別のパスを指定してください",
    )
    require(not output_path.exists(), "出力ファイルが既に存在します")

    deck = Template(source_path)
    parts = dict(deck.parts)
    types_root = ET.fromstring(parts[TYPES])
    removed_paths: set[str] = set()
    removed_log: dict[str, list] = {
        "hidden_slides": [],
        "notes": [],
        "comments": [],
        "document_properties": [],
        "unreferenced_media": [],
    }

    # 1. Remove hidden slides and any slide-exclusive notes/comments left orphaned.
    if remove_hidden_slides:
        hidden_entries: list[tuple[int, int, str]] = []
        for idx, (sid, slide_path) in enumerate(zip(deck.ids, deck.slide_paths), 1):
            slide_root = ET.fromstring(parts[slide_path])
            if slide_root.get("show") in ("0", "false"):
                hidden_entries.append((idx, sid, slide_path))
        if hidden_entries:
            require(
                len(hidden_entries) < len(deck.slide_paths),
                "すべてのスライドが非表示のため除去できません",
            )
            hidden_sids = {sid for _, sid, _ in hidden_entries}
            hidden_paths = {slide_path for _, _, slide_path in hidden_entries}
            pres_dom = minidom.parseString(parts[PRESENTATION])
            pres_root = pres_dom.documentElement
            assert pres_root is not None
            removed_rids: set[str] = set()
            for sld_id in list(pres_root.getElementsByTagNameNS(P, "sldId")):
                if int(sld_id.getAttribute("id")) in hidden_sids:
                    rid = sld_id.getAttributeNS(R, "id")
                    if rid:
                        removed_rids.add(rid)
                    if sld_id.parentNode is not None:
                        sld_id.parentNode.removeChild(sld_id)
            for sec_sld in list(pres_root.getElementsByTagNameNS(P14, "sldId")):
                if (
                    int(sec_sld.getAttribute("id")) in hidden_sids
                    and sec_sld.parentNode is not None
                ):
                    sec_sld.parentNode.removeChild(sec_sld)
            parts[PRESENTATION] = pres_dom.toxml(encoding="utf-8")

            pres_rels = ET.fromstring(parts[RELATIONS])
            for rel in list(pres_rels):
                if rel.get("Id") in removed_rids:
                    pres_rels.remove(rel)
            parts[RELATIONS] = opc_xml(pres_rels)

            orphan_candidates: set[str] = set()
            for idx, sid, slide_path in hidden_entries:
                if _rels_path(slide_path) in parts:
                    for rel_type, target in _relationships(parts, slide_path).values():
                        if rel_type == R + "/notesSlide" or _is_comment_rel(rel_type):
                            orphan_candidates.add(target)
                _delete_part(parts, slide_path, removed_paths)
                removed_log["hidden_slides"].append(
                    {"slide": idx, "slide_id": sid, "path": slide_path}
                )
            still_referenced = _all_referenced_parts(parts)
            for candidate in sorted(orphan_candidates):
                if candidate not in hidden_paths and candidate.casefold() not in still_referenced:
                    _delete_part(parts, candidate, removed_paths)

    # 2. Clear presenter note bodies (keep valid notesSlide structure).
    if remove_notes:
        for part_name in sorted(parts):
            lower = part_name.lower()
            if lower.startswith("ppt/notesslides/notesslide") and lower.endswith(".xml"):
                updated, changed = _clear_notes_body(parts[part_name])
                if changed:
                    parts[part_name] = updated
                    removed_log["notes"].append(part_name)

    # 3. Remove comments and comment author parts + relationships.
    if remove_comments:
        dropped = _remove_rels_matching(
            parts, lambda _rels_name, rel_type, _target: _is_comment_rel(rel_type)
        )
        comment_targets = {target for _, target in dropped if target}
        for part_name in list(parts):
            lower = part_name.lower()
            if (
                (lower.startswith("ppt/comments/") and lower.endswith(".xml"))
                or lower in ("ppt/commentauthors.xml", "ppt/authors.xml")
                or part_name in comment_targets
            ):
                _delete_part(parts, part_name, removed_paths)
                removed_log["comments"].append(part_name)
        removed_log["comments"].sort()

    # 4. Strip author / organization metadata from document properties.
    if remove_properties:
        for path, fields in (
            (CORE_PROPS_PATH, CORE_SENSITIVE_FIELDS),
            (APP_PROPS_PATH, APP_SENSITIVE_FIELDS),
        ):
            if path in parts:
                updated, stripped = _strip_xml_fields(parts[path], fields)
                if stripped:
                    parts[path] = updated
                    for field in stripped:
                        removed_log["document_properties"].append(
                            {"part": path, "field": field}
                        )
        if CUSTOM_PROPS_PATH in parts:
            _remove_rels_matching(
                parts,
                lambda _rels_name, _rel_type, target: target.casefold()
                == CUSTOM_PROPS_PATH.casefold(),
            )
            _delete_part(parts, CUSTOM_PROPS_PATH, removed_paths)
            removed_log["document_properties"].append(
                {"part": CUSTOM_PROPS_PATH, "field": "*"}
            )

    # 5. Remove unreferenced media (run after hidden-slide/comment removal).
    if remove_unreferenced_media:
        referenced = _all_referenced_parts(parts)
        for part_name in sorted(parts):
            if (
                part_name.startswith("ppt/media/")
                and not part_name.endswith("/")
                and part_name.casefold() not in referenced
            ):
                _delete_part(parts, part_name, removed_paths)
                removed_log["unreferenced_media"].append(part_name)

    if removed_paths:
        _drop_content_type_overrides(types_root, removed_paths)
    parts[TYPES] = opc_xml(types_root)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with output_path.open("xb") as stream, ZipFile(stream, "w", ZIP_DEFLATED) as archive:
            for name, raw in parts.items():
                archive.writestr(name, raw)
    except Exception:
        with suppress(OSError):
            output_path.unlink()
        raise

    after = inspect_hygiene(output_path)
    return {
        "source": str(source_path),
        "output": str(output_path),
        "removed": removed_log,
        "remaining": after["summary"],
    }


def _normalize_unit(unit: str) -> str:
    if not unit:
        return ""
    if unit in ("%", "％"):
        return "%"
    if unit in ("℃", "°C", "°c"):
        return "℃"
    if unit in ("¥", "￥"):
        return "円"
    if unit == "ml":
        return "mL"
    if unit in ("ヶ月", "か月", "カ月"):
        return "か月"
    return unicodedata.normalize("NFKC", unit)


def _parse_number(raw_num: str) -> float | None:
    normalized = unicodedata.normalize("NFKC", raw_num)
    normalized = normalized.replace("−", "-").replace(",", "")
    try:
        value = float(normalized)
    except ValueError:
        return None
    return value if math.isfinite(value) else None


def _extract_mentions(text: str) -> list[dict]:
    mentions: list[dict] = []
    for match in _NUMBER_TOKEN_RE.finditer(text):
        raw_num = match.group("num")
        value = _parse_number(raw_num)
        if value is None:
            continue
        prefix = match.group("prefix") or ""
        space = match.group("space") or ""
        unit = match.group("unit") or ""
        raw_unit = unit or prefix
        norm_unit = _normalize_unit(raw_unit)
        has_fullwidth_digit = any("０" <= ch <= "９" for ch in raw_num)
        has_halfwidth_digit = any("0" <= ch <= "9" for ch in raw_num)
        mentions.append(
            {
                "raw": match.group(0),
                "raw_number": raw_num,
                "value": value,
                "raw_unit": raw_unit,
                "unit": norm_unit,
                "has_space": bool(space) if unit else None,
                "digit_width": "mixed"
                if (has_fullwidth_digit and has_halfwidth_digit)
                else ("fullwidth" if has_fullwidth_digit else "halfwidth"),
                "start": match.start(),
                "end": match.end(),
            }
        )
    return mentions


def _header_unit(text: str) -> str:
    match = _HEADER_UNIT_RE.search(text)
    if match:
        return _normalize_unit(match.group("unit"))
    return ""


def _read_chart_fallback(parts: dict[str, bytes], slide_path: str, node) -> tuple[dict[str, str | float], list[str]]:
    """Fallback reader for chart caches and titles when formula ranges are non-standard."""
    values: dict[str, str | float] = {}
    titles: list[str] = []
    refs = [ref for ns in (C, CX) for ref in node.getElementsByTagNameNS(ns, "chart")]
    if not refs:
        return values, titles
    rels = _relationships(parts, slide_path) if _rels_path(slide_path) in parts else {}
    rid = refs[0].getAttributeNS(R, "id")
    if rid not in rels:
        return values, titles
    chart_path = rels[rid][1]
    if chart_path not in parts:
        return values, titles
    try:
        root = ET.fromstring(parts[chart_path])
    except ET.ParseError:
        return values, titles
    for title_el in root.iter(f"{{{C}}}title"):
        t_text = "".join(t.text or "" for t in title_el.iter(f"{{{A}}}t")).strip()
        if t_text:
            titles.append(t_text)
    for title_el in root.iter(f"{{{CX}}}title"):
        t_text = "".join(v.text or "" for v in title_el.iter(f"{{{CX}}}v")).strip()
        if t_text:
            titles.append(t_text)
    # Extract cached series values if standard read_chart couldn't parse them.
    row_offset = 1
    for ser_idx, ser in enumerate(root.iter(f"{{{C}}}ser"), 1):
        col_letter = column(ser_idx + 1)
        tx_vals = [v.text for v in ser.findall(f".//{{{C}}}tx//{{{C}}}v") if v.text]
        if tx_vals:
            values[f"{col_letter}1"] = tx_vals[0]
        cat_pts = ser.findall(f".//{{{C}}}cat//{{{C}}}pt")
        for pt in cat_pts:
            idx = int(pt.get("idx", "0"))
            v = pt.find(f"{{{C}}}v")
            if v is not None and v.text:
                values.setdefault(f"A{idx + 1 + row_offset}", v.text)
        for val_tag in ("val", "yVal"):
            for pt in ser.findall(f".//{{{C}}}{val_tag}//{{{C}}}pt"):
                idx = int(pt.get("idx", "0"))
                v = pt.find(f"{{{C}}}v")
                if v is not None and v.text:
                    parsed = _parse_number(v.text)
                    if parsed is not None:
                        values[f"{col_letter}{idx + 1 + row_offset}"] = parsed
    return values, titles


def _split_addr(address: str) -> tuple[int, int]:
    match = re.fullmatch(r"([A-Z]+)([0-9]+)", address)
    if not match:
        return 0, 0
    col_str, row_str = match.groups()
    col_idx = 0
    for ch in col_str:
        col_idx = col_idx * 26 + ord(ch) - ord("A") + 1
    return int(row_str), col_idx


def _values_close(a: float, b: float, *, unit: str = "") -> bool:
    if math.isclose(a, b, rel_tol=1e-4, abs_tol=1e-6):
        return True
    # Allow percent representation difference (0.85 in chart cache vs 85% in text).
    return unit == "%" and (
        math.isclose(a * 100, b, rel_tol=1e-4, abs_tol=1e-6)
        or math.isclose(a, b * 100, rel_tol=1e-4, abs_tol=1e-6)
    )


def _clean_label(raw: str) -> str:
    cleaned = _HEADER_UNIT_RE.sub("", raw).strip()
    return cleaned


def _label_usable(label: str) -> bool:
    if not label:
        return False
    # Exclude purely numeric labels so numbers aren't treated as entity labels.
    if _parse_number(label) is not None:
        return False
    # Require at least 2 characters (or 2+ CJK/alnum chars).
    return len(label) >= 2


def _collect_notation_variants(all_texts: list[dict]) -> list[dict]:
    variants: list[dict] = []

    # 1. Digit width (halfwidth vs fullwidth digits across deck)
    half_occ: list[dict] = []
    full_occ: list[dict] = []
    # 2. Unit surface forms for the same normalized unit (e.g. % vs ％, ℃ vs °C)
    unit_forms: dict[str, dict[str, list[dict]]] = defaultdict(lambda: defaultdict(list))
    # 3. Space vs no-space between number and unit for the same normalized unit
    unit_spacing: dict[str, dict[str, list[dict]]] = defaultdict(lambda: defaultdict(list))

    for item in all_texts:
        for mention in _extract_mentions(item["text"]):
            occ = {
                "slide": item["slide"],
                "source": item["source"],
                "id": item["id"],
                "raw": mention["raw"],
            }
            if mention["digit_width"] in ("halfwidth", "mixed"):
                half_occ.append(occ)
            if mention["digit_width"] in ("fullwidth", "mixed"):
                full_occ.append(occ)
            norm_unit = mention["unit"]
            if norm_unit:
                unit_forms[norm_unit][mention["raw_unit"]].append(occ)
                if mention["has_space"] is not None:
                    key = "spaced" if mention["has_space"] else "compact"
                    unit_spacing[norm_unit][key].append(occ)

    if half_occ and full_occ:
        variants.append(
            {
                "kind": "digit_width",
                "message": "半角数字と全角数字が混在しています",
                "forms": {
                    "halfwidth": half_occ[:10],
                    "fullwidth": full_occ[:10],
                },
            }
        )

    for norm_unit, forms_map in sorted(unit_forms.items()):
        if len(forms_map) > 1:
            variants.append(
                {
                    "kind": "unit_notation",
                    "unit": norm_unit,
                    "message": f"単位表記が揺れています（{' / '.join(sorted(forms_map))}）",
                    "forms": {k: v[:10] for k, v in sorted(forms_map.items())},
                }
            )

    for norm_unit, space_map in sorted(unit_spacing.items()):
        if "spaced" in space_map and "compact" in space_map:
            variants.append(
                {
                    "kind": "number_unit_spacing",
                    "unit": norm_unit,
                    "message": f"数値と単位「{norm_unit}」の間の空白有無が混在しています",
                    "forms": {
                        "spaced": space_map["spaced"][:10],
                        "compact": space_map["compact"][:10],
                    },
                }
            )

    return variants


def check_consistency(pptx_path: str | Path) -> dict:
    """Check numeric and notation consistency across tables, charts, and body text (read-only)."""
    path = Path(pptx_path)
    deck = Template(path)

    data_points: list[dict] = []
    text_mentions: list[dict] = []
    all_texts: list[dict] = []

    for slide_num, slide_path in enumerate(deck.slide_paths, 1):
        slide = Slide(deck.parts[slide_path])
        try:
            for obj, node, _ in slide.items:
                name = obj["id"] or obj["name"] or obj["shape_id"]
                if obj["type"] == "graphicFrame":
                    cells = table_cells(node)
                    if cells:
                        grid: dict[tuple[int, int], str] = {}
                        for addr, cell_node in cells.items():
                            r_idx, c_idx = _split_addr(addr)
                            tx = child(cell_node, A, "txBody")
                            cell_text = body_text(tx).strip() if tx else ""
                            grid[(r_idx, c_idx)] = cell_text
                            if cell_text:
                                all_texts.append(
                                    {
                                        "slide": slide_num,
                                        "source": "table",
                                        "id": f"{name}:{addr}",
                                        "text": cell_text,
                                    }
                                )
                        for (r_idx, c_idx), cell_text in sorted(grid.items()):
                            if not cell_text:
                                continue
                            row_label = _clean_label(grid.get((r_idx, 1), "")) if c_idx > 1 else ""
                            col_header = grid.get((1, c_idx), "") if r_idx > 1 else ""
                            col_label = _clean_label(col_header)
                            inferred_unit = _header_unit(col_header) or _header_unit(
                                grid.get((r_idx, 1), "")
                            )
                            for mention in _extract_mentions(cell_text):
                                unit = mention["unit"] or inferred_unit
                                labels = [
                                    lbl
                                    for lbl in (row_label, col_label)
                                    if _label_usable(lbl)
                                ]
                                data_points.append(
                                    {
                                        "slide": slide_num,
                                        "source": "table",
                                        "id": name,
                                        "address": f"{column(c_idx)}{r_idx}",
                                        "raw": mention["raw"],
                                        "value": mention["value"],
                                        "unit": unit,
                                        "labels": labels,
                                    }
                                )
                    if any(node.getElementsByTagNameNS(ns, "chart") for ns in (C, CX)):
                        chart_titles: list[str] = []
                        try:
                            chart_values = read_chart(deck.parts, slide_path, node).values
                            _, chart_titles = _read_chart_fallback(
                                deck.parts, slide_path, node
                            )
                        except ValueError:
                            chart_values, chart_titles = _read_chart_fallback(
                                deck.parts, slide_path, node
                            )
                        for title_text in chart_titles:
                            all_texts.append(
                                {
                                    "slide": slide_num,
                                    "source": "chart_title",
                                    "id": name,
                                    "text": title_text,
                                }
                            )
                        title_unit = next(
                            (u for u in (_header_unit(t) for t in chart_titles) if u), ""
                        )
                        chart_grid: dict[tuple[int, int], str | float] = {}
                        for addr, val in chart_values.items():
                            r_idx, c_idx = _split_addr(addr)
                            chart_grid[(r_idx, c_idx)] = val
                            if isinstance(val, str) and val.strip():
                                all_texts.append(
                                    {
                                        "slide": slide_num,
                                        "source": "chart_label",
                                        "id": f"{name}:{addr}",
                                        "text": val.strip(),
                                    }
                                )
                        for (r_idx, c_idx), val in sorted(chart_grid.items()):
                            if not isinstance(val, (int, float)):
                                continue
                            row_raw = str(chart_grid.get((r_idx, 1), "")) if c_idx > 1 else ""
                            col_raw = str(chart_grid.get((1, c_idx), "")) if r_idx > 1 else ""
                            row_label = _clean_label(row_raw)
                            col_label = _clean_label(col_raw)
                            inferred_unit = (
                                _header_unit(col_raw)
                                or _header_unit(row_raw)
                                or title_unit
                            )
                            labels = [
                                lbl
                                for lbl in (row_label, col_label)
                                if _label_usable(lbl)
                            ]
                            data_points.append(
                                {
                                    "slide": slide_num,
                                    "source": "chart",
                                    "id": name,
                                    "address": f"{column(c_idx)}{r_idx}",
                                    "raw": str(val),
                                    "value": float(val),
                                    "unit": inferred_unit,
                                    "labels": labels,
                                }
                            )
                elif obj["type"] == "sp" and obj.get("text", "").strip():
                    full_text = obj["text"]
                    all_texts.append(
                        {
                            "slide": slide_num,
                            "source": "body",
                            "id": name,
                            "text": full_text,
                        }
                    )
                    for clause in _CLAUSE_SPLIT_RE.split(full_text):
                        clause = clause.strip()
                        if not clause:
                            continue
                        for mention in _extract_mentions(clause):
                            text_mentions.append(
                                {
                                    "slide": slide_num,
                                    "id": name,
                                    "role": obj.get("role"),
                                    "clause": clause,
                                    "raw": mention["raw"],
                                    "value": mention["value"],
                                    "unit": mention["unit"],
                                    "raw_unit": mention["raw_unit"],
                                }
                            )
        finally:
            slide.doc.unlink()

    # Index data points by label and by (slide, unit) for cross-checking.
    by_label: dict[str, list[dict]] = defaultdict(list)
    by_slide_unit: dict[tuple[int, str], list[dict]] = defaultdict(list)
    for dp in data_points:
        for lbl in dp["labels"]:
            by_label[lbl].append(dp)
        if dp["unit"]:
            by_slide_unit[(dp["slide"], dp["unit"])].append(dp)

    sorted_labels = sorted(by_label.keys(), key=len, reverse=True)
    mismatches: list[dict] = []
    seen_mismatch_keys: set[tuple] = set()

    def _add_mismatch(entry: dict, dedup_key: tuple) -> None:
        if dedup_key not in seen_mismatch_keys:
            seen_mismatch_keys.add(dedup_key)
            mismatches.append(entry)

    for tm in text_mentions:
        clause = tm["clause"]
        matched_labels = [lbl for lbl in sorted_labels if lbl in clause]
        # Prefer the most specific (longest / intersection) matching label set.
        if matched_labels:
            candidates: list[dict] = []
            # If both row and column labels appear in the clause, intersect them first.
            if len(matched_labels) >= 2:
                inter = [
                    dp
                    for dp in data_points
                    if sum(1 for lbl in matched_labels if lbl in dp["labels"]) >= 2
                ]
                if inter:
                    candidates = inter
            if not candidates:
                primary_label = matched_labels[0]
                candidates = by_label[primary_label]

            # Check unit mismatch when numeric value matches a candidate with a different unit.
            same_value_diff_unit = [
                dp
                for dp in candidates
                if dp["unit"]
                and tm["unit"]
                and dp["unit"] != tm["unit"]
                and _values_close(tm["value"], dp["value"])
            ]
            exact_match = any(
                _values_close(tm["value"], dp["value"], unit=tm["unit"] or dp["unit"])
                and (not tm["unit"] or not dp["unit"] or tm["unit"] == dp["unit"])
                for dp in candidates
            )
            if not exact_match and same_value_diff_unit:
                dp = same_value_diff_unit[0]
                _add_mismatch(
                    {
                        "reason": "unit_mismatch",
                        "label": matched_labels[0],
                        "text_slide": tm["slide"],
                        "text_id": tm["id"],
                        "text_raw": tm["raw"],
                        "text_value": tm["value"],
                        "text_unit": tm["unit"],
                        "clause": clause,
                        "data_matches": [
                            {
                                "slide": d["slide"],
                                "source": d["source"],
                                "id": d["id"],
                                "address": d["address"],
                                "value": d["value"],
                                "unit": d["unit"],
                            }
                            for d in same_value_diff_unit[:5]
                        ],
                        "message": f"「{matched_labels[0]}」の単位不一致候補: 本文 {tm['raw']} vs データ {dp['value']:g}{dp['unit']}",
                    },
                    ("unit_mismatch", tm["slide"], tm["id"], tm["raw"], matched_labels[0]),
                )
                continue

            if not exact_match:
                # Filter candidates to matching unit if any share the text's unit.
                unit_filtered = (
                    [dp for dp in candidates if not dp["unit"] or dp["unit"] == tm["unit"]]
                    if tm["unit"]
                    else candidates
                )
                compare_set = unit_filtered or candidates
                # If the clause explicitly refers to a total/average, allow aggregate values.
                if _SUMMARY_WORDS_RE.search(clause) and len(compare_set) > 1:
                    vals = [dp["value"] for dp in compare_set]
                    aggregates = [sum(vals), sum(vals) / len(vals), max(vals) - min(vals)]
                    if any(_values_close(tm["value"], agg, unit=tm["unit"]) for agg in aggregates):
                        continue
                data_preview = [
                    {
                        "slide": d["slide"],
                        "source": d["source"],
                        "id": d["id"],
                        "address": d["address"],
                        "value": d["value"],
                        "unit": d["unit"],
                    }
                    for d in compare_set[:5]
                ]
                expected_str = ", ".join(
                    f"{d['value']:g}{d['unit']}" for d in compare_set[:3]
                )
                _add_mismatch(
                    {
                        "reason": "label_value_mismatch",
                        "label": matched_labels[0],
                        "text_slide": tm["slide"],
                        "text_id": tm["id"],
                        "text_raw": tm["raw"],
                        "text_value": tm["value"],
                        "text_unit": tm["unit"],
                        "clause": clause,
                        "data_matches": data_preview,
                        "message": f"「{matched_labels[0]}」の数値不一致候補: 本文 {tm['raw']} vs データ {expected_str}",
                    },
                    ("label_value_mismatch", tm["slide"], tm["id"], tm["raw"], matched_labels[0]),
                )
                continue

        # Fallback: same slide and same explicit unit, but value not in slide's table/chart data.
        if tm["unit"]:
            same_slide_data = by_slide_unit.get((tm["slide"], tm["unit"]), [])
            if same_slide_data:
                vals = [dp["value"] for dp in same_slide_data]
                exact_or_agg = any(
                    _values_close(tm["value"], v, unit=tm["unit"]) for v in vals
                )
                if not exact_or_agg and len(vals) > 1:
                    aggs = [sum(vals), sum(vals) / len(vals), max(vals) - min(vals)]
                    exact_or_agg = any(
                        _values_close(tm["value"], a, unit=tm["unit"]) for a in aggs
                    )
                if not exact_or_agg:
                    expected_str = ", ".join(
                        f"{d['value']:g}{d['unit']}" for d in same_slide_data[:4]
                    )
                    _add_mismatch(
                        {
                            "reason": "unit_value_not_in_data",
                            "label": None,
                            "text_slide": tm["slide"],
                            "text_id": tm["id"],
                            "text_raw": tm["raw"],
                            "text_value": tm["value"],
                            "text_unit": tm["unit"],
                            "clause": clause,
                            "data_matches": [
                                {
                                    "slide": d["slide"],
                                    "source": d["source"],
                                    "id": d["id"],
                                    "address": d["address"],
                                    "value": d["value"],
                                    "unit": d["unit"],
                                }
                                for d in same_slide_data[:5]
                            ],
                            "message": f"スライド {tm['slide']} の数値不一致候補: 本文 {tm['raw']} が図表データ（{expected_str}）に見つかりません",
                        },
                        ("unit_value_not_in_data", tm["slide"], tm["id"], tm["raw"]),
                    )

    notation_variants = _collect_notation_variants(all_texts)

    return {
        "source": str(path),
        "sha256": deck.digest,
        "slides": len(deck.slide_paths),
        "data_points": data_points,
        "text_mentions": text_mentions,
        "numeric_mismatches": mismatches,
        "notation_variants": notation_variants,
        "summary": {
            "data_points": len(data_points),
            "text_mentions": len(text_mentions),
            "numeric_mismatches": len(mismatches),
            "notation_variants": len(notation_variants),
        },
    }


def hygiene_commands(commands) -> None:
    """Register the `hygiene` subcommand on an argparse subparsers group."""
    cmd = commands.add_parser(
        "hygiene",
        help="配布前の機密情報・メタ情報検査、別名サニタイズ、数値整合チェック",
    )
    cmd.add_argument("source", type=Path)
    cmd.add_argument("--report", type=Path, help="検査結果を新規 .json に保存")
    cmd.add_argument(
        "--check-consistency",
        action="store_true",
        help="スライド横断の数値・表記整合チェックも実行",
    )
    cmd.add_argument(
        "--sanitize",
        action="store_true",
        help="検出項目を除去した別名 PPTX を -o に出力（原本は変更しない）",
    )
    cmd.add_argument("-o", "--out", type=Path, help="--sanitize 時の出力先 .pptx")
    cmd.add_argument("--keep-hidden", action="store_true", help="非表示スライドを残す")
    cmd.add_argument("--keep-notes", action="store_true", help="発表者ノートを残す")
    cmd.add_argument("--keep-comments", action="store_true", help="コメントを残す")
    cmd.add_argument("--keep-properties", action="store_true", help="文書プロパティを残す")
    cmd.add_argument("--keep-media", action="store_true", help="未参照メディアを残す")


def run_hygiene_command(args) -> dict:
    """Execute the `hygiene` CLI subcommand and return its JSON-serializable result."""
    if args.report:
        require(
            args.report.suffix.lower() == ".json",
            "--report は .json を指定してください",
        )
        require(not args.report.exists(), "レポートファイルが既に存在します")
    if args.sanitize:
        require(args.out is not None, "--sanitize には -o/--out の指定が必要です")
    else:
        require(
            args.out is None,
            "-o/--out は --sanitize と併用してください",
        )
    result: dict = {"hygiene": inspect_hygiene(args.source)}
    if args.check_consistency:
        result["consistency"] = check_consistency(args.source)
    if args.sanitize:
        result["sanitized"] = sanitize_deck(
            args.source,
            args.out,
            remove_hidden_slides=not args.keep_hidden,
            remove_notes=not args.keep_notes,
            remove_comments=not args.keep_comments,
            remove_properties=not args.keep_properties,
            remove_unreferenced_media=not args.keep_media,
        )
    if args.report:
        save_json(args.report, result)
    return result
