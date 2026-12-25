"""Optional RDKit-based organic molecule and reaction rendering (SVG + PNG fallback).

Top-level imports are restricted to the Python standard library so core pptx-forge
remains zero-dependency. RDKit is imported lazily in-process or invoked via an
external Python subprocess (explicit `rdkit_python` or `PPTX_FORGE_RDKIT_PYTHON`).
"""

from __future__ import annotations

import base64
import importlib
import json
import math
import os
import re
import subprocess
import sys
from contextlib import suppress
from pathlib import Path
from typing import Any

DEFAULT_DPI = 300.0
MIN_DPI = 72.0
MAX_DPI = 600.0
MIN_PX = 120
MAX_PX = 4096
DEFAULT_HIGHLIGHT_COLOR = "FFB3B3"
SUBPROCESS_TIMEOUT_SEC = 30
RDKIT_PYTHON_ENV = "PPTX_FORGE_RDKIT_PYTHON"
STYLES = ("acs1996", "standard")
_HEX_COLOR_RE = re.compile(r"^#?([0-9a-fA-F]{6})$")
_CONTROL_CHAR_RE = re.compile(
    r"[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]"
)


def _require(test: object, message: str) -> None:
    if not test:
        raise ValueError(message)


def _valid_str(value: object, message: str = "有効な文字列が必要です") -> str:
    _require(isinstance(value, str) and not _CONTROL_CHAR_RE.search(value), message)
    assert isinstance(value, str)
    return value


def _valid_number(value: object, message: str) -> float:
    _require(
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and math.isfinite(float(value)),
        message,
    )
    assert isinstance(value, (int, float)) and not isinstance(value, bool)
    return float(value)


def _parse_hex_rgb(value: object) -> str:
    raw = _valid_str(value, "色は 6 桁の RGB 16 進文字列で指定してください")
    match = _HEX_COLOR_RE.fullmatch(raw)
    _require(match is not None, f"不正な色 {raw}")
    assert match is not None
    return match.group(1).upper()


def _hex_to_rgb_tuple(hex_rgb: str) -> tuple[float, float, float]:
    return (
        int(hex_rgb[0:2], 16) / 255.0,
        int(hex_rgb[2:4], 16) / 255.0,
        int(hex_rgb[4:6], 16) / 255.0,
    )


def _pixel_dimensions(width_mm: float, height_mm: float, dpi: float) -> tuple[int, int]:
    w_mm = _valid_number(width_mm, "width_mm は正の有限数値で指定してください")
    h_mm = _valid_number(height_mm, "height_mm は正の有限数値で指定してください")
    _require(w_mm > 0 and h_mm > 0, "width_mm と height_mm は正の値が必要です")
    raw_w = w_mm / 25.4 * dpi
    raw_h = h_mm / 25.4 * dpi
    scale = 1.0
    if max(raw_w, raw_h) > MAX_PX:
        scale = MAX_PX / max(raw_w, raw_h)
    elif min(raw_w, raw_h) < MIN_PX:
        scale = min(MIN_PX / min(raw_w, raw_h), MAX_PX / max(raw_w, raw_h))
    px_w = max(MIN_PX, min(MAX_PX, round(raw_w * scale)))
    px_h = max(MIN_PX, min(MAX_PX, round(raw_h * scale)))
    return px_w, px_h


def _normalize_svg_xml_declaration(svg_text: str) -> bytes:
    def _replace_encoding(match: re.Match[str]) -> str:
        decl = match.group(0)
        return re.sub(
            r"""(encoding\s*=\s*)(["'])[^"']+\2""",
            r"\1\2utf-8\2",
            decl,
            count=1,
            flags=re.IGNORECASE,
        )

    normalized = re.sub(
        r"^\s*<\?xml\b[^?]*\?>",
        _replace_encoding,
        svg_text,
        count=1,
        flags=re.IGNORECASE,
    )
    return normalized.encode("utf-8")


def prepare_molecule_payload(
    obj: dict[str, Any], width_mm: float, height_mm: float
) -> tuple[dict[str, Any], str | None]:
    """Validate molecule options and build a JSON-serializable render payload."""
    _require(isinstance(obj, dict), "molecule はオブジェクトで指定してください")
    has_smiles = "smiles" in obj
    has_reaction = "reaction" in obj
    _require(
        has_smiles != has_reaction,
        "smiles または reaction のいずれか一方のみを指定してください",
    )
    smiles: str | None = None
    reaction: str | None = None
    if has_smiles:
        smiles = _valid_str(obj["smiles"], "smiles は文字列で指定してください").strip()
        _require(bool(smiles), "smiles が空です")
    else:
        reaction = _valid_str(
            obj["reaction"], "reaction は文字列で指定してください"
        ).strip()
        _require(bool(reaction), "reaction が空です")

    style = _valid_str(obj.get("style", "acs1996"), "style は文字列で指定してください")
    _require(style in STYLES, f"不正な style: {style}（acs1996 / standard）")

    transparent = obj.get("transparent", False)
    _require(type(transparent) is bool, "transparent は true または false")

    dpi = _valid_number(
        obj.get("dpi", DEFAULT_DPI), "dpi は 72〜600 の数値で指定してください"
    )
    _require(MIN_DPI <= dpi <= MAX_DPI, "dpi は 72〜600 の範囲で指定してください")
    px_w, px_h = _pixel_dimensions(width_mm, height_mm, dpi)

    base_color = (
        _parse_hex_rgb(obj["highlight_color"])
        if "highlight_color" in obj
        else DEFAULT_HIGHLIGHT_COLOR
    )

    smarts_list: list[dict[str, str]] = []
    if "highlight_smarts" in obj:
        raw_smarts = obj["highlight_smarts"]
        if isinstance(raw_smarts, str):
            pattern = _valid_str(raw_smarts).strip()
            _require(bool(pattern), "highlight_smarts が空です")
            smarts_list.append({"smarts": pattern, "color": base_color})
        elif isinstance(raw_smarts, list):
            for entry in raw_smarts:
                _require(
                    isinstance(entry, dict),
                    "highlight_smarts の各要素はオブジェクトで指定してください",
                )
                extra = set(entry) - {"smarts", "color"}
                _require(not extra, f"highlight_smarts に未対応の項目 {sorted(extra)}")
                _require(
                    "smarts" in entry,
                    "highlight_smarts の各要素には smarts が必要です",
                )
                pattern = _valid_str(entry["smarts"]).strip()
                _require(bool(pattern), "highlight_smarts の smarts が空です")
                color = (
                    _parse_hex_rgb(entry["color"]) if "color" in entry else base_color
                )
                smarts_list.append({"smarts": pattern, "color": color})
        else:
            raise ValueError(
                "highlight_smarts は文字列またはオブジェクト配列で指定してください"
            )

    highlight_atoms: list[int] = []
    if "highlight_atoms" in obj:
        raw_atoms = obj["highlight_atoms"]
        _require(
            isinstance(raw_atoms, list),
            "highlight_atoms は非負整数の配列で指定してください",
        )
        for item in raw_atoms:
            _require(
                type(item) is int and item >= 0,
                f"highlight_atoms は 0 以上の整数で指定してください: {item!r}",
            )
            highlight_atoms.append(item)

    legend = _valid_str(obj.get("legend", ""), "legend は文字列で指定してください")

    if has_reaction:
        _require(
            not smarts_list and not highlight_atoms,
            "reaction では highlight_smarts / highlight_atoms は指定できません",
        )
        _require(not legend, "reaction では legend は指定できません")

    rdkit_python: str | None = None
    if "rdkit_python" in obj and obj["rdkit_python"] is not None:
        rdkit_python = _valid_str(
            obj["rdkit_python"], "rdkit_python は文字列で指定してください"
        ).strip()
        _require(bool(rdkit_python), "rdkit_python が空です")

    payload: dict[str, Any] = {
        "smiles": smiles,
        "reaction": reaction,
        "width_px": px_w,
        "height_px": px_h,
        "width_mm": float(width_mm),
        "height_mm": float(height_mm),
        "style": style,
        "highlight_smarts": smarts_list,
        "highlight_atoms": highlight_atoms,
        "highlight_color": base_color,
        "legend": legend,
        "transparent": transparent,
    }
    return payload, rdkit_python


def _configure_draw_options(
    opts: Any,
    draw2d_mod: Any,
    *,
    style: str,
    transparent: bool,
    width_px: int,
    height_px: int,
    width_mm: float,
    height_mm: float,
    mean_bond_len: float = 1.5,
    is_reaction: bool = False,
) -> None:
    """Apply style options scaled to physical slide points regardless of DPI."""
    width_pt = width_mm / 25.4 * 72.0
    height_pt = height_mm / 25.4 * 72.0
    px_per_pt = min(width_px / width_pt, height_px / height_pt)
    box_scale = min(1.0, max(0.65, min(width_mm, height_mm) / 60.0))

    if style == "acs1996":
        if hasattr(draw2d_mod, "SetACS1996Mode"):
            draw2d_mod.SetACS1996Mode(
                opts, mean_bond_len if mean_bond_len > 0 else 1.5
            )
        opts.fixedBondLength = -1.0
        opts.fixedFontSize = -1
        bond_pt = 1.4
    else:
        bond_pt = 1.8

    bond_px = round(max(1.0, bond_pt * box_scale * px_per_pt), 2)
    opts.bondLineWidth = bond_px
    min_font_pt = 11.0 if is_reaction else 9.0
    opts.minFontSize = max(6, round(min_font_pt * box_scale * px_per_pt))
    opts.maxFontSize = max(12, round(24.0 * box_scale * px_per_pt))
    opts.legendFontSize = max(10, round(13.0 * box_scale * px_per_pt))
    opts.legendFraction = 0.14
    opts.highlightBondWidthMultiplier = max(2, round(18.0 / bond_px))
    opts.clearBackground = not transparent


def _render_payload_with_rdkit(payload: dict[str, Any]) -> dict[str, str]:
    """Render SVG and PNG bytes using RDKit in the current Python process."""
    chem_mod: Any = importlib.import_module("rdkit.Chem")
    allchem_mod: Any = importlib.import_module("rdkit.Chem.AllChem")
    draw2d_mod: Any = importlib.import_module("rdkit.Chem.Draw.rdMolDraw2D")
    with suppress(ImportError, AttributeError):
        rdlogger: Any = importlib.import_module("rdkit.RDLogger")
        rdlogger.DisableLog("rdApp.*")

    width_px = int(payload["width_px"])
    height_px = int(payload["height_px"])
    width_mm = float(payload.get("width_mm", width_px * 25.4 / DEFAULT_DPI))
    height_mm = float(payload.get("height_mm", height_px * 25.4 / DEFAULT_DPI))
    style = str(payload["style"])
    transparent = bool(payload["transparent"])

    if payload.get("smiles") is not None:
        smiles = str(payload["smiles"])
        mol = chem_mod.MolFromSmiles(smiles)
        if mol is None or mol.GetNumAtoms() == 0:
            raise ValueError(f"不正な SMILES です: {smiles}")

        num_atoms = mol.GetNumAtoms()
        highlight_atom_colors: dict[int, tuple[float, float, float]] = {}
        highlight_bond_pairs: dict[tuple[int, int], tuple[float, float, float]] = {}

        for entry in payload.get("highlight_smarts", []):
            smarts = str(entry["smarts"])
            query = chem_mod.MolFromSmarts(smarts)
            if query is None:
                raise ValueError(f"不正な SMARTS です: {smarts}")
            rgb = _hex_to_rgb_tuple(str(entry["color"]))
            for match in mol.GetSubstructMatches(query):
                for atom_idx in match:
                    highlight_atom_colors[int(atom_idx)] = rgb
                for qbond in query.GetBonds():
                    a1 = int(match[qbond.GetBeginAtomIdx()])
                    a2 = int(match[qbond.GetEndAtomIdx()])
                    if mol.GetBondBetweenAtoms(a1, a2) is not None:
                        pair = (a1, a2) if a1 < a2 else (a2, a1)
                        highlight_bond_pairs[pair] = rgb

        raw_atoms = [int(a) for a in payload.get("highlight_atoms", [])]
        if raw_atoms:
            atom_rgb = _hex_to_rgb_tuple(str(payload["highlight_color"]))
            atom_set = set(raw_atoms)
            for idx in raw_atoms:
                if idx < 0 or idx >= num_atoms:
                    raise ValueError(
                        f"highlight_atoms の原子番号が範囲外です: {idx}（0〜{num_atoms - 1}）"
                    )
                highlight_atom_colors[idx] = atom_rgb
            for bond in mol.GetBonds():
                b1 = int(bond.GetBeginAtomIdx())
                b2 = int(bond.GetEndAtomIdx())
                if b1 in atom_set and b2 in atom_set:
                    pair = (b1, b2) if b1 < b2 else (b2, b1)
                    highlight_bond_pairs[pair] = atom_rgb

        try:
            prepared = draw2d_mod.PrepareMolForDrawing(mol)
        except (ValueError, RuntimeError):
            prepared = draw2d_mod.PrepareMolForDrawing(mol, kekulize=False)

        highlight_bond_colors: dict[int, tuple[float, float, float]] = {}
        for (a1, a2), rgb in highlight_bond_pairs.items():
            bond = prepared.GetBondBetweenAtoms(a1, a2)
            if bond is not None:
                highlight_bond_colors[int(bond.GetIdx())] = rgb

        mean_bond_len = (
            float(draw2d_mod.MeanBondLength(prepared))
            if prepared.GetNumBonds() > 0
            else 0.0
        )
        legend = str(payload.get("legend", ""))
        h_atoms = sorted(highlight_atom_colors)
        h_bonds = sorted(highlight_bond_colors)

        def _draw_mol(drawer: Any) -> None:
            _configure_draw_options(
                drawer.drawOptions(),
                draw2d_mod,
                style=style,
                transparent=transparent,
                width_px=width_px,
                height_px=height_px,
                width_mm=width_mm,
                height_mm=height_mm,
                mean_bond_len=mean_bond_len,
                is_reaction=False,
            )
            if h_atoms or h_bonds:
                drawer.DrawMolecule(
                    prepared,
                    highlightAtoms=h_atoms,
                    highlightBonds=h_bonds,
                    highlightAtomColors=highlight_atom_colors,
                    highlightBondColors=highlight_bond_colors,
                    legend=legend,
                )
            else:
                drawer.DrawMolecule(prepared, legend=legend)
            drawer.FinishDrawing()

        svg_drawer = draw2d_mod.MolDraw2DSVG(width_px, height_px)
        _draw_mol(svg_drawer)
        svg_bytes = _normalize_svg_xml_declaration(str(svg_drawer.GetDrawingText()))

        png_drawer = draw2d_mod.MolDraw2DCairo(width_px, height_px)
        _draw_mol(png_drawer)
        png_raw = png_drawer.GetDrawingText()
        png_bytes = (
            png_raw if isinstance(png_raw, bytes) else str(png_raw).encode("latin-1")
        )
    else:
        reaction_str = str(payload["reaction"])
        try:
            rxn = allchem_mod.ReactionFromSmarts(reaction_str, useSmiles=True)
        except (ValueError, RuntimeError) as exc:
            raise ValueError(f"不正な反応式です: {reaction_str} ({exc})") from exc
        if rxn is None or (
            rxn.GetNumReactantTemplates() == 0 and rxn.GetNumProductTemplates() == 0
        ):
            raise ValueError(f"不正な反応式です: {reaction_str}")

        def _draw_rxn(drawer: Any) -> None:
            _configure_draw_options(
                drawer.drawOptions(),
                draw2d_mod,
                style=style,
                transparent=transparent,
                width_px=width_px,
                height_px=height_px,
                width_mm=width_mm,
                height_mm=height_mm,
                is_reaction=True,
            )
            drawer.DrawReaction(rxn)
            drawer.FinishDrawing()

        svg_drawer = draw2d_mod.MolDraw2DSVG(width_px, height_px)
        _draw_rxn(svg_drawer)
        svg_bytes = _normalize_svg_xml_declaration(str(svg_drawer.GetDrawingText()))

        png_drawer = draw2d_mod.MolDraw2DCairo(width_px, height_px)
        _draw_rxn(png_drawer)
        png_raw = png_drawer.GetDrawingText()
        png_bytes = (
            png_raw if isinstance(png_raw, bytes) else str(png_raw).encode("latin-1")
        )

    return {
        "svg_b64": base64.b64encode(svg_bytes).decode("ascii"),
        "png_b64": base64.b64encode(png_bytes).decode("ascii"),
    }


def _missing_rdkit_error() -> ValueError:
    return ValueError(
        'RDKit が利用できません。`pip install "pptx-forge[chem]"` または `pip install rdkit` '
        f"で導入するか、環境変数 {RDKIT_PYTHON_ENV}（または rdkit_python）に "
        "RDKit 導入済み Python を指定してください"
    )


def _render_via_subprocess(
    python_exe: str, payload: dict[str, Any]
) -> tuple[bytes, bytes]:
    script = str(Path(__file__).resolve())
    try:
        completed = subprocess.run(
            [python_exe, script, "--worker"],
            input=json.dumps(payload, ensure_ascii=False),
            capture_output=True,
            text=True,
            timeout=SUBPROCESS_TIMEOUT_SEC,
            shell=False,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError(
            f"RDKit サブプロセスが {SUBPROCESS_TIMEOUT_SEC} 秒以内に終了しませんでした"
        ) from exc
    except OSError as exc:
        raise ValueError(
            f"RDKit 用 Python を起動できません ({python_exe}): {exc}"
        ) from exc

    stdout = completed.stdout.strip()
    if stdout:
        try:
            response = json.loads(stdout)
        except json.JSONDecodeError as exc:
            stderr = completed.stderr.strip()
            detail = stderr or stdout[:200]
            raise ValueError(
                f"RDKit サブプロセスの出力を解析できません: {detail}"
            ) from exc
        if isinstance(response, dict):
            if response.get("ok") is True:
                try:
                    svg_bytes = base64.b64decode(response["svg_b64"], validate=True)
                    png_bytes = base64.b64decode(response["png_b64"], validate=True)
                except (KeyError, ValueError) as exc:
                    raise ValueError(
                        f"RDKit サブプロセスの描画データが不正です: {exc}"
                    ) from exc
                return svg_bytes, png_bytes
            error = response.get("error")
            if isinstance(error, str) and error:
                raise ValueError(error)

    stderr = completed.stderr.strip()
    raise ValueError(
        f"RDKit サブプロセスが失敗しました (exit={completed.returncode})"
        + (f": {stderr}" if stderr else "")
    )


def render_molecule(
    obj: dict[str, Any], width_mm: float, height_mm: float
) -> tuple[bytes, bytes]:
    """Render an organic molecule or reaction to `(svg_bytes_utf8, png_bytes)`."""
    payload, explicit_python = prepare_molecule_payload(obj, width_mm, height_mm)
    if explicit_python is not None:
        return _render_via_subprocess(explicit_python, payload)

    try:
        result = _render_payload_with_rdkit(payload)
    except ImportError:
        env_python = os.environ.get(RDKIT_PYTHON_ENV, "").strip()
        if env_python:
            return _render_via_subprocess(env_python, payload)
        raise _missing_rdkit_error() from None

    return (
        base64.b64decode(result["svg_b64"], validate=True),
        base64.b64decode(result["png_b64"], validate=True),
    )


def render_mol_files(
    obj: dict[str, Any],
    svg_out: str | Path,
    *,
    png_out: str | Path | None = None,
    width_mm: float = 120.0,
    height_mm: float = 80.0,
) -> dict[str, Any]:
    """Render SVG (and optional PNG) files without overwriting existing files."""
    svg_path = Path(svg_out)
    _require(svg_path.suffix.lower() == ".svg", "出力は .svg を指定してください")
    png_path = Path(png_out) if png_out is not None else None
    if png_path is not None:
        _require(
            png_path.suffix.lower() == ".png", "--png 出力は .png を指定してください"
        )
        _require(
            svg_path.resolve() != png_path.resolve(),
            "SVG と PNG の出力先には別のパスを指定してください",
        )
    if svg_path.exists() or (png_path is not None and png_path.exists()):
        raise ValueError("出力ファイルが既に存在します")

    svg_bytes, png_bytes = render_molecule(obj, width_mm, height_mm)
    svg_path.parent.mkdir(parents=True, exist_ok=True)
    with svg_path.open("xb") as svg_fp:
        svg_fp.write(svg_bytes)
    if png_path is not None:
        try:
            png_path.parent.mkdir(parents=True, exist_ok=True)
            with png_path.open("xb") as png_fp:
                png_fp.write(png_bytes)
        except OSError:
            with suppress(OSError):
                svg_path.unlink()
            raise

    report: dict[str, Any] = {
        "svg": str(svg_path),
        "width_mm": width_mm,
        "height_mm": height_mm,
    }
    if png_path is not None:
        report["png"] = str(png_path)
    return report


def _worker_main() -> int:
    try:
        raw = sys.stdin.read()
        payload = json.loads(raw)
        _require(isinstance(payload, dict), "入力 JSON はオブジェクトが必要です")
        rendered = _render_payload_with_rdkit(payload)
    except ImportError:
        print(
            json.dumps(
                {
                    "ok": False,
                    "error": (
                        "指定された Python 環境に RDKit が導入されていません。"
                        '`pip install "pptx-forge[chem]"` または `pip install rdkit` を実行してください'
                    ),
                },
                ensure_ascii=False,
            )
        )
        return 1
    except (ValueError, RuntimeError, OSError, KeyError, TypeError) as exc:
        print(json.dumps({"ok": False, "error": str(exc)}, ensure_ascii=False))
        return 1

    print(json.dumps({"ok": True, **rendered}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    if "--worker" in sys.argv[1:]:
        raise SystemExit(_worker_main())
