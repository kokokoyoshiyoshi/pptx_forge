"""Validate presentation outlines and profile external tabular data (read-only)."""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from .data import S, read_rows, worksheet_path

VALID_MODES = frozenset({"standard", "brainstorm"})
VALID_SECTIONS = frozenset({"main", "appendix"})

STRUCTURAL_ROLES = frozenset(
    {
        "title",
        "cover",
        "agenda",
        "toc",
        "divider",
        "section",
        "coi",
        "disclosure",
        "references",
        "reference",
        "qna",
        "qa",
        "表紙",
        "タイトル",
        "目次",
        "中表紙",
        "区切り",
        "利益相反",
        "参考文献",
        "出典一覧",
        "質疑",
    }
)

EXPLORATORY_ROLES = frozenset(
    {
        "question",
        "hypothesis",
        "brainstorm",
        "discussion",
        "workspace",
        "blank",
        "open_question",
        "ideation",
        "問い",
        "仮説",
        "論点",
        "発散",
        "ブレスト",
        "議論",
        "追記枠",
        "余白",
        "空欄",
    }
)

CLAIM_ROLES = frozenset(
    {
        "claim",
        "conclusion",
        "recommendation",
        "proposal",
        "result",
        "results",
        "finding",
        "findings",
        "key_finding",
        "comparison",
        "evidence",
        "analysis",
        "decision",
        "impact",
        "risk",
        "summary",
        "argument",
        "assertion",
        "thesis",
        "evaluation",
        "takeaway",
        "key_message",
        "core",
        "main",
        "主張",
        "結論",
        "推奨",
        "推奨案",
        "提案",
        "結果",
        "比較",
        "根拠",
        "分析",
        "判断",
        "影響",
        "リスク",
        "要点",
        "まとめ",
        "考察",
        "評価",
        "検証結果",
        "主要根拠",
    }
)

CLAIM_JP_KEYWORDS = (
    "主張",
    "結論",
    "推奨",
    "提案",
    "結果",
    "比較",
    "根拠",
    "分析",
    "判断",
    "影響",
    "リスク",
    "要点",
    "評価",
    "考察",
)

PLACEHOLDER_PATTERN = re.compile(
    r"^(?:"
    r"tbd|todo|n/?a|未定|要検討|空欄|記入欄|追記|"
    r"[\(\[（【]\s*(?:tbd|todo|未定|空欄|記入欄|追記|会議中追記|仮)\s*[\)\]）】]|"
    r"[_\-‐―─\.・…\s\[\]\(\)（）【】]+"
    r")$",
    re.IGNORECASE,
)

QUESTION_PREFIX_PATTERN = re.compile(r"^(?:q|問い|仮説)\s*[:：]", re.IGNORECASE)
INT_PATTERN = re.compile(r"^[+-]?(?:0|[1-9]\d*)$")


def _is_finite_number(value: Any) -> bool:
    return (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and math.isfinite(value)
    )


def _clean_number(value: float) -> int | float:
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    rounded = round(float(value), 3)
    return int(rounded) if rounded.is_integer() else rounded


def _normalize_role(role: str) -> str:
    return role.strip().lower()


def _is_structural_role(role: str) -> bool:
    norm = _normalize_role(role)
    return norm in STRUCTURAL_ROLES or role.strip() in STRUCTURAL_ROLES


def _is_exploratory_role(role: str) -> bool:
    norm = _normalize_role(role)
    return norm in EXPLORATORY_ROLES or role.strip() in EXPLORATORY_ROLES


def _is_claim_role(role: str) -> bool:
    if _is_structural_role(role) or _is_exploratory_role(role):
        return False
    stripped = role.strip()
    norm = stripped.lower()
    if norm in CLAIM_ROLES or stripped in CLAIM_ROLES:
        return True
    return any(keyword in stripped for keyword in CLAIM_JP_KEYWORDS)


def _is_placeholder_statement(text: str) -> bool:
    return bool(PLACEHOLDER_PATTERN.match(text.strip()))


def _is_non_declarative(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return True
    if stripped.endswith(("?", "？")):
        return True
    if QUESTION_PREFIX_PATTERN.match(stripped):
        return True
    return _is_placeholder_statement(stripped)


def _issue(
    code: str,
    path: str,
    message: str,
    slide: int | None = None,
    **extra: Any,
) -> dict[str, Any]:
    item: dict[str, Any] = {
        "code": code,
        "path": path,
        "slide": slide,
        "message": message,
    }
    item.update(extra)
    return item


def validate_outline(outline: Any) -> dict[str, Any]:
    """Validate an outline.json payload and return structured errors and warnings."""
    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    if not isinstance(outline, dict):
        errors.append(
            _issue(
                "invalid_outline",
                "$",
                "outline.json は JSON オブジェクトで指定してください",
            )
        )
        return {
            "ok": False,
            "mode": "standard",
            "purpose": None,
            "audience": None,
            "delivery": None,
            "duration_min": None,
            "duration_seconds": None,
            "main_seconds": 0,
            "appendix_seconds": 0,
            "slide_counts": {"total": 0, "main": 0, "appendix": 0},
            "errors": errors,
            "warnings": warnings,
        }

    raw_mode = outline.get("mode")
    if raw_mode is None:
        mode = "standard"
    elif isinstance(raw_mode, str) and raw_mode in VALID_MODES:
        mode = raw_mode
    else:
        mode = "standard"
        errors.append(
            _issue(
                "invalid_mode",
                "mode",
                f"mode は {', '.join(sorted(VALID_MODES))} のいずれかを指定してください",
            )
        )

    meta: dict[str, str | None] = {}
    for field in ("purpose", "audience", "delivery"):
        if field not in outline or outline[field] is None:
            meta[field] = None
            errors.append(
                _issue("missing_field", field, f"{field} は必須項目です")
            )
        elif not isinstance(outline[field], str) or not outline[field].strip():
            meta[field] = None
            errors.append(
                _issue(
                    "invalid_field",
                    field,
                    f"{field} は空でない文字列で指定してください",
                )
            )
        else:
            meta[field] = outline[field].strip()

    duration_min: int | float | None = None
    duration_seconds: int | float | None = None
    if "duration_min" not in outline or outline["duration_min"] is None:
        errors.append(
            _issue("missing_field", "duration_min", "duration_min は必須項目です")
        )
    elif not _is_finite_number(outline["duration_min"]) or outline["duration_min"] <= 0:
        errors.append(
            _issue(
                "invalid_duration",
                "duration_min",
                "duration_min は 0 より大きい数値で指定してください",
            )
        )
    else:
        duration_min = _clean_number(outline["duration_min"])
        duration_seconds = _clean_number(outline["duration_min"] * 60)

    slides = outline.get("slides")
    main_seconds: float = 0.0
    appendix_seconds: float = 0.0
    main_count = 0
    appendix_count = 0
    total_count = 0

    if not isinstance(slides, list) or len(slides) == 0:
        errors.append(
            _issue(
                "invalid_slides",
                "slides",
                "slides は1件以上のスライド定義を含む配列で指定してください",
            )
        )
    else:
        total_count = len(slides)
        for index, slide in enumerate(slides, 1):
            prefix = f"slides[{index - 1}]"
            if not isinstance(slide, dict):
                errors.append(
                    _issue(
                        "invalid_slide",
                        prefix,
                        "各スライドは JSON オブジェクトで指定してください",
                        slide=index,
                    )
                )
                continue

            section = slide.get("section")
            if not isinstance(section, str) or section not in VALID_SECTIONS:
                errors.append(
                    _issue(
                        "invalid_section",
                        f"{prefix}.section",
                        'section は "main" または "appendix" を指定してください',
                        slide=index,
                    )
                )
                section = None
            elif section == "main":
                main_count += 1
            else:
                appendix_count += 1

            raw_role = slide.get("role")
            if not isinstance(raw_role, str) or not raw_role.strip():
                errors.append(
                    _issue(
                        "invalid_role",
                        f"{prefix}.role",
                        "role は空でない文字列で指定してください",
                        slide=index,
                    )
                )
                role = ""
            else:
                role = raw_role.strip()

            structural = _is_structural_role(role) if role else False
            exploratory = _is_exploratory_role(role) if role else False
            claim_slide = _is_claim_role(role) if role else False

            raw_statement = slide.get("statement")
            if raw_statement is not None and not isinstance(raw_statement, str):
                errors.append(
                    _issue(
                        "invalid_statement",
                        f"{prefix}.statement",
                        "statement は文字列で指定してください",
                        slide=index,
                    )
                )
            elif mode == "standard":
                if raw_statement is None or not raw_statement.strip():
                    if not structural:
                        errors.append(
                            _issue(
                                "missing_statement",
                                f"{prefix}.statement",
                                "statement が空または未指定です",
                                slide=index,
                            )
                        )
                elif section == "main" and claim_slide and _is_non_declarative(raw_statement):
                    errors.append(
                        _issue(
                            "non_declarative_statement",
                            f"{prefix}.statement",
                            "主張系スライドの statement は言い切り形式で記述してください（問い・仮説・空欄枠を残す場合は mode: 'brainstorm' を使用）",
                            slide=index,
                        )
                    )
                elif (
                    section == "main"
                    and not structural
                    and not exploratory
                    and _is_placeholder_statement(raw_statement)
                ):
                    errors.append(
                        _issue(
                            "non_declarative_statement",
                            f"{prefix}.statement",
                            "標準モードでは未定・空欄枠の statement は使用できません（発散時は mode: 'brainstorm' を使用）",
                            slide=index,
                        )
                    )

            evidence_valid = True
            has_evidence = False
            if "evidence" in slide and slide["evidence"] is not None:
                raw_evidence = slide["evidence"]
                if isinstance(raw_evidence, str):
                    has_evidence = bool(raw_evidence.strip())
                elif isinstance(raw_evidence, list):
                    if any(
                        not isinstance(item, str) or not item.strip()
                        for item in raw_evidence
                    ):
                        evidence_valid = False
                        errors.append(
                            _issue(
                                "invalid_evidence",
                                f"{prefix}.evidence",
                                "evidence の配列要素は空でない文字列で指定してください",
                                slide=index,
                            )
                        )
                    else:
                        has_evidence = len(raw_evidence) > 0
                else:
                    evidence_valid = False
                    errors.append(
                        _issue(
                            "invalid_evidence",
                            f"{prefix}.evidence",
                            "evidence は文字列または文字列配列で指定してください",
                            slide=index,
                        )
                    )

            if evidence_valid and claim_slide and not has_evidence:
                if mode == "standard" and section == "main":
                    errors.append(
                        _issue(
                            "missing_evidence",
                            f"{prefix}.evidence",
                            "主張系スライドに根拠（evidence）が指定されていません",
                            slide=index,
                        )
                    )
                elif mode == "standard" and section == "appendix":
                    warnings.append(
                        _issue(
                            "missing_evidence",
                            f"{prefix}.evidence",
                            "付録の主張系スライドに根拠（evidence）が指定されていません",
                            slide=index,
                        )
                    )
                elif mode == "brainstorm":
                    warnings.append(
                        _issue(
                            "missing_evidence",
                            f"{prefix}.evidence",
                            "ブレストモードの主張系スライドに根拠（evidence）が未記入です",
                            slide=index,
                        )
                    )

            if "archetype" in slide and slide["archetype"] is not None:
                raw_archetype = slide["archetype"]
                if not isinstance(raw_archetype, str) or not raw_archetype.strip():
                    errors.append(
                        _issue(
                            "invalid_archetype",
                            f"{prefix}.archetype",
                            "archetype は空でない文字列で指定してください",
                            slide=index,
                        )
                    )

            if "est_seconds" not in slide or slide["est_seconds"] is None:
                if section == "main":
                    errors.append(
                        _issue(
                            "missing_est_seconds",
                            f"{prefix}.est_seconds",
                            "本編（main）スライドには est_seconds が必要です",
                            slide=index,
                        )
                    )
            else:
                est = slide["est_seconds"]
                if not _is_finite_number(est) or est < 0:
                    errors.append(
                        _issue(
                            "invalid_est_seconds",
                            f"{prefix}.est_seconds",
                            "est_seconds は 0 以上の数値で指定してください",
                            slide=index,
                        )
                    )
                elif section == "main":
                    main_seconds += float(est)
                elif section == "appendix":
                    appendix_seconds += float(est)

            if (
                "notes_draft" in slide
                and slide["notes_draft"] is not None
                and not isinstance(slide["notes_draft"], str)
            ):
                errors.append(
                    _issue(
                        "invalid_notes_draft",
                        f"{prefix}.notes_draft",
                        "notes_draft は文字列で指定してください",
                        slide=index,
                    )
                )

        if main_count == 0:
            warnings.append(
                _issue(
                    "no_main_slides",
                    "slides",
                    'section が "main" のスライドがありません',
                )
            )

    clean_main = _clean_number(main_seconds)
    clean_appendix = _clean_number(appendix_seconds)
    if duration_seconds is not None and main_seconds > float(duration_seconds):
        over = _clean_number(main_seconds - float(duration_seconds))
        warnings.append(
            _issue(
                "duration_exceeded",
                "slides",
                f"本編の想定時間（{clean_main}秒）が持ち時間（{duration_seconds}秒）を{over}秒超過しています",
                main_seconds=clean_main,
                duration_seconds=duration_seconds,
                over_seconds=over,
            )
        )

    return {
        "ok": len(errors) == 0,
        "mode": mode,
        "purpose": meta["purpose"],
        "audience": meta["audience"],
        "delivery": meta["delivery"],
        "duration_min": duration_min,
        "duration_seconds": duration_seconds,
        "main_seconds": clean_main,
        "appendix_seconds": clean_appendix,
        "slide_counts": {
            "total": total_count,
            "main": main_count,
            "appendix": appendix_count,
        },
        "errors": errors,
        "warnings": warnings,
    }


def _inspect_xlsx_formulas(path: Path, sheet: str | None) -> list[dict[str, Any]]:
    """Inspect an XLSX worksheet read-only for uncached formulas and error cells."""
    uncalculated: list[str] = []
    error_cells: list[str] = []
    try:
        with ZipFile(path, "r") as archive:
            target = worksheet_path(archive, sheet)
            root = ET.fromstring(archive.read(target))
    except (BadZipFile, KeyError, IndexError, ET.ParseError, RuntimeError) as exc:
        raise ValueError(f"不正なXLSX: {exc}") from exc

    for cell in root.findall(f".//{{{S}}}c"):
        address = cell.get("r", "")
        kind = cell.get("t", "n")
        if kind == "e":
            error_cells.append(address)
        if cell.find(f"{{{S}}}f") is not None:
            value_elem = cell.find(f"{{{S}}}v")
            has_cached = value_elem is not None and (
                kind == "str"
                or (value_elem.text is not None and value_elem.text.strip() != "")
            )
            if not has_cached:
                uncalculated.append(address)

    warnings: list[dict[str, Any]] = []
    if uncalculated:
        preview_cells = ", ".join(uncalculated[:10])
        suffix = " など" if len(uncalculated) > 10 else ""
        warnings.append(
            {
                "code": "uncalculated_formula",
                "cells": uncalculated,
                "count": len(uncalculated),
                "message": (
                    f"キャッシュ値（<v>）のない未計算の数式セルが {len(uncalculated)} 件あります"
                    f"（{preview_cells}{suffix}）。Excel で再計算・保存してから使用してください。"
                ),
            }
        )
    if error_cells:
        preview_cells = ", ".join(error_cells[:10])
        suffix = " など" if len(error_cells) > 10 else ""
        warnings.append(
            {
                "code": "formula_error",
                "cells": error_cells,
                "count": len(error_cells),
                "message": (
                    f"エラー値を含むセルが {len(error_cells)} 件あります"
                    f"（{preview_cells}{suffix}）。"
                ),
            }
        )
    return warnings


def _classify_cell(value: Any) -> tuple[str, int | float | None]:
    """Classify a single cell value without guessing or interpolating missing values."""
    if value is None:
        return "missing", None
    if isinstance(value, bool):
        return "boolean", None
    if isinstance(value, int):
        return "integer", value
    if isinstance(value, float):
        if math.isnan(value):
            return "missing_nan", None
        if not math.isfinite(value):
            return "non_finite", None
        return "number", value
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return "missing", None
        if INT_PATTERN.match(stripped):
            return "integer", int(stripped)
        if "_" not in stripped:
            try:
                parsed = float(stripped)
            except ValueError:
                parsed = None
            if parsed is not None and math.isfinite(parsed):
                return "number", parsed
        if stripped.lower() in {"true", "false"}:
            return "boolean", None
        return "string", None
    return "other", None


def profile_data(path: str | Path, sheet: str | None = None) -> dict[str, Any]:
    """Profile CSV/TSV/XLSX/JSON/Markdown tabular data read-only without imputation."""
    source = Path(path)
    rows = read_rows(source, sheet)
    if not isinstance(rows, list) or not all(isinstance(row, list) for row in rows):
        raise ValueError("データは見出し行を含む二次元配列で指定してください")

    ext = source.suffix.lower()
    warnings: list[dict[str, Any]] = []
    if ext == ".xlsx":
        warnings.extend(_inspect_xlsx_formulas(source, sheet))

    if not rows:
        warnings.append(
            {
                "code": "empty_data",
                "message": "データが空です（見出し行がありません）。",
            }
        )
        return {
            "source": str(source),
            "format": ext.lstrip("."),
            "sheet": sheet,
            "row_count": 0,
            "column_count": 0,
            "missing_total": 0,
            "columns": [],
            "warnings": warnings,
        }

    header = rows[0]
    data_rows = rows[1:]
    col_count = len(header)
    names: list[str] = []
    seen_names: dict[str, list[int]] = {}

    for col_index, raw_name in enumerate(header, 1):
        name = "" if raw_name is None else str(raw_name).strip()
        names.append(name)
        if not name:
            warnings.append(
                {
                    "code": "empty_header",
                    "column_index": col_index,
                    "message": f"{col_index}列目の見出しが空です。",
                }
            )
        else:
            seen_names.setdefault(name, []).append(col_index)

    for dup_name, positions in seen_names.items():
        if len(positions) > 1:
            warnings.append(
                {
                    "code": "duplicate_header",
                    "column": dup_name,
                    "column_indices": positions,
                    "message": f"見出し「{dup_name}」が重複しています（列: {', '.join(map(str, positions))}）。",
                }
            )

    uneven_rows: list[dict[str, int]] = []
    for row_index, row in enumerate(data_rows, 2):
        if len(row) != col_count:
            uneven_rows.append(
                {
                    "row": row_index,
                    "actual_columns": len(row),
                    "expected_columns": col_count,
                }
            )
    if uneven_rows:
        warnings.append(
            {
                "code": "uneven_columns",
                "count": len(uneven_rows),
                "rows": uneven_rows,
                "message": f"見出し列数（{col_count}列）と列数が一致しない行が {len(uneven_rows)} 行あります。",
            }
        )

    if not data_rows:
        warnings.append(
            {
                "code": "no_data_rows",
                "message": "見出し行のみでデータ行がありません。",
            }
        )

    columns: list[dict[str, Any]] = []
    missing_total = 0

    for col_offset in range(col_count):
        col_index = col_offset + 1
        col_name = names[col_offset]
        missing_count = 0
        non_finite_count = 0
        observed_types: set[str] = set()
        numeric_values: list[int | float] = []

        for row in data_rows:
            value = row[col_offset] if col_offset < len(row) else None
            kind, num = _classify_cell(value)
            if kind == "missing":
                missing_count += 1
            elif kind == "missing_nan":
                missing_count += 1
                non_finite_count += 1
            elif kind == "non_finite":
                non_finite_count += 1
                observed_types.add("non_finite")
            else:
                observed_types.add(kind)
                if num is not None:
                    numeric_values.append(num)

        non_missing_count = len(data_rows) - missing_count
        missing_total += missing_count

        if not observed_types:
            inferred_type = "empty"
        elif observed_types == {"integer"}:
            inferred_type = "integer"
        elif observed_types <= {"integer", "number"}:
            inferred_type = "number"
        elif observed_types == {"boolean"}:
            inferred_type = "boolean"
        elif observed_types == {"string"}:
            inferred_type = "string"
        else:
            inferred_type = "mixed"

        col_min: int | float | None = None
        col_max: int | float | None = None
        if inferred_type in {"integer", "number"} and numeric_values:
            col_min = min(numeric_values)
            col_max = max(numeric_values)

        columns.append(
            {
                "index": col_index,
                "name": col_name,
                "inferred_type": inferred_type,
                "non_missing_count": non_missing_count,
                "missing_count": missing_count,
                "min": col_min,
                "max": col_max,
            }
        )

        label = col_name or f"{col_index}列目"
        if missing_count > 0:
            warnings.append(
                {
                    "code": "missing_values",
                    "column": col_name,
                    "column_index": col_index,
                    "missing_count": missing_count,
                    "message": (
                        f"列「{label}」に欠損値が {missing_count} 件あります。"
                        "推測・補間せず、除外するか注記するかを確認してください。"
                    ),
                }
            )
        if inferred_type == "mixed":
            warnings.append(
                {
                    "code": "mixed_types",
                    "column": col_name,
                    "column_index": col_index,
                    "observed_types": sorted(observed_types),
                    "message": f"列「{label}」に複数の型（{', '.join(sorted(observed_types))}）が混在しています。",
                }
            )
        if non_finite_count > 0:
            warnings.append(
                {
                    "code": "non_finite_value",
                    "column": col_name,
                    "column_index": col_index,
                    "count": non_finite_count,
                    "message": f"列「{label}」に非有限値（NaN / Inf）が {non_finite_count} 件あります。",
                }
            )

    return {
        "source": str(source),
        "format": ext.lstrip("."),
        "sheet": sheet,
        "row_count": len(data_rows),
        "column_count": col_count,
        "missing_total": missing_total,
        "columns": columns,
        "warnings": warnings,
    }
