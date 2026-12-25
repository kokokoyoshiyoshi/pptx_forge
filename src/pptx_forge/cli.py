import argparse
import json
import platform
import sqlite3
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

from . import Presentation, build, load_template, validate
from . import preferences as prefs
from .data import select
from .drawing import UNITS, normalize_svg
from .gantt import SYMBOLS
from .hygiene import hygiene_commands, run_hygiene_command
from .layout import layout_html
from .learning import infer
from .mermaid import convert_gantt
from .molecule import render_mol_files, render_molecule
from .office import preview
from .outline import profile_data, validate_outline
from .patch import patch
from .preflight import inspect_deck, viewer
from .reverse import is_reverse, reverse, snapshot_parts
from .svg import convert_svg
from .sync import save_json, sync


def _molecule_size_mm(spec, slide, obj, template=None, layout=None):
    if "box" in obj:
        scale = UNITS[spec.get("unit", "mm")]
        return (
            float(obj["box"][2]) * scale / UNITS["mm"],
            float(obj["box"][3]) * scale / UNITS["mm"],
        )
    if "slot" in obj and template is not None:
        selected = template.choose(slide.get("layout", layout))
        _, _, w_emu, h_emu = selected.bounds(obj["slot"])
        return w_emu / UNITS["mm"], h_emu / UNITS["mm"]
    return 120.0, 80.0


def snapshot(spec, base, revision, *, template=None, layout=None):
    """Freeze the selected rows, embedded images, and molecules for independent rebuilds."""
    if is_reverse(spec):
        return snapshot_parts(spec, base, revision)
    assets = 0

    def visit(slide, obj):
        nonlocal assets
        if obj["type"] == "group":
            for child in obj["children"]:
                visit(slide, child)
        elif (
            obj["type"] == "chart"
            and obj.get("kind") == "scatter"
            and isinstance(obj.get("series"), list)
        ):
            for item in obj["series"]:
                item["rows"] = select(item, base, skip_empty_rows=True)
                for field in ("source", "sheet", "columns"):
                    item.pop(field, None)
        elif obj["type"] in ("chart", "table"):
            obj["rows"] = select(obj, base)
            for field in ("source", "sheet", "columns"):
                obj.pop(field, None)
        elif obj["type"] == "image":
            assets += 1
            source = base / obj["source"]
            name = f"image_{assets:03}.bin"
            (revision / name).write_bytes(source.read_bytes())
            obj["source"] = name
            if "svg_source" in obj:
                svg_source = base / obj["svg_source"]
                svg_name = f"image_{assets:03}.svg"
                (revision / svg_name).write_bytes(
                    normalize_svg(svg_source.read_bytes())
                )
                obj["svg_source"] = svg_name
        elif obj["type"] == "molecule":
            assets += 1
            width_mm, height_mm = _molecule_size_mm(
                spec, slide, obj, template=template, layout=layout
            )
            svg_raw, png_raw = render_molecule(obj, width_mm, height_mm)
            svg_bytes = normalize_svg(svg_raw)
            png_name = f"image_{assets:03}.png"
            svg_name = f"image_{assets:03}.svg"
            (revision / png_name).write_bytes(png_raw)
            (revision / svg_name).write_bytes(svg_bytes)
            if "alt_text" in obj:
                alt_text = obj["alt_text"]
            elif isinstance(obj.get("name"), str) and obj["name"].strip():
                alt_text = obj["name"]
            else:
                alt_text = obj.get("smiles") or obj.get("reaction") or ""
            frozen = {
                key: obj[key]
                for key in ("id", "name", "box", "slot", "crop")
                if key in obj
            }
            frozen["type"] = "image"
            frozen["source"] = png_name
            frozen["svg_source"] = svg_name
            if alt_text:
                frozen["alt_text"] = alt_text
            obj.clear()
            obj.update(frozen)

    for slide in spec["slides"]:
        for obj in slide["objects"]:
            visit(slide, obj)


def review(
    spec_path,
    project,
    renderer,
    profile=None,
    template=None,
    layout=None,
    master_only: bool = False,
):
    """Preserve each attempt, including a partially failed render."""
    raw = spec_path.read_bytes()
    spec = json.loads(raw.decode("utf-8-sig"))
    if is_reverse(spec):
        profile = None
    settings = prefs.read_profile(profile) if profile else {}
    if settings:
        spec = prefs.apply_settings(spec, settings)
    base = load_template(template)
    validate(
        spec,
        base_dir=spec_path.parent,
        template=base,
        layout=layout,
        master_only=master_only,
    )
    history = project / "history"
    history.mkdir(parents=True, exist_ok=True)
    versions = [int(p.name[1:]) for p in history.glob("v*") if p.name[1:].isdecimal()]
    revision = history / f"v{max(versions, default=0) + 1:03}"
    revision.mkdir()
    snapshot(spec, spec_path.parent, revision, template=base, layout=layout)
    if spec != json.loads(raw.decode("utf-8-sig")):
        raw = json.dumps(spec, ensure_ascii=False, indent=2).encode("utf-8")
    (revision / "spec.json").write_bytes(raw)
    deck = build(
        spec,
        revision / "output.pptx",
        base_dir=revision,
        template=base,
        layout=layout,
        master_only=master_only,
    )
    report = {
        "deck": str(deck),
        "platform": platform.system(),
        "python": platform.python_version(),
        "visual_review": "pending",
        "profile": profile,
        "settings": settings,
    }
    if base:
        report["template"] = {
            "file": base.path.name,
            "sha256": base.digest,
            "existing_slides": 0 if master_only else len(base.ids),
            "master_only": master_only,
            "layout_indices": [
                base.choose(page.get("layout", layout)).index for page in spec["slides"]
            ],
        }
    try:
        report.update(preview(deck, revision / "preview", renderer))
    except (ValueError, OSError) as exc:
        report["error"] = str(exc)
        raise
    finally:
        (revision / "metadata.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    return report


def preference_commands(commands):
    sub = commands.add_parser("prefs").add_subparsers(dest="action", required=True)
    sub.add_parser("list")
    for action in (
        "show",
        "propose",
        "pending",
        "history",
        "approve",
        "reject",
        "infer",
    ):
        parser = sub.add_parser(action)
        parser.add_argument("profile")
        if action == "propose":
            parser.add_argument("file", type=Path)
            parser.add_argument("--reason", required=True)
        elif action in ("approve", "reject"):
            parser.add_argument("id")
        elif action == "infer":
            parser.add_argument("before", type=Path)
            parser.add_argument("after", type=Path)


def preferences_command(args):
    action = args.action
    if action == "list":
        return {"profiles": prefs.profiles(), "database": str(prefs.location())}
    if action == "show":
        return prefs.read_profile(args.profile)
    if action == "propose":
        changes = json.loads(args.file.read_text(encoding="utf-8-sig"))
        return prefs.propose(args.profile, changes, args.reason)
    if action == "infer":
        return infer(args.profile, args.before, args.after)
    if action in ("approve", "reject"):
        return prefs.decide(args.profile, args.id, action == "approve")
    return prefs.decisions(args.profile, action == "history")


def main():
    parser = argparse.ArgumentParser(prog="pptx-forge")
    commands = parser.add_subparsers(dest="command", required=True)
    preference_commands(commands)
    for name in ("sync", "patch"):
        cmd = commands.add_parser(name)
        cmd.add_argument("source", type=Path)
        cmd.add_argument("-o", "--out", type=Path, required=True)
        if name == "sync":
            cmd.add_argument("--previous", type=Path)
        else:
            cmd.add_argument("--snapshot", type=Path, required=True)
            cmd.add_argument("--changes", type=Path, required=True)
    check = commands.add_parser(
        "preflight", help="Officeを起動せずにスライドを簡易表示・検査"
    )
    check.add_argument("source", type=Path)
    check.add_argument("-o", "--out", type=Path, required=True)
    check.add_argument("--report", type=Path)
    check.add_argument(
        "--min-gap",
        type=float,
        default=0,
        help="内容間の最小余白（mm、既定は無効）",
    )
    check.add_argument("--min-font", type=float, default=12)
    hygiene_commands(commands)
    arrange = commands.add_parser("layout")
    arrange.add_argument("source", type=Path)
    arrange.add_argument("--request", type=Path, required=True)
    arrange.add_argument("--html", type=Path)
    arrange.add_argument("-o", "--out", type=Path)
    extract = commands.add_parser("reverse")
    extract.add_argument("source", type=Path)
    extract.add_argument("-o", "--out", type=Path, required=True)
    extract.add_argument(
        "--renderer",
        choices=("auto", "powerpoint", "libreoffice", "none"),
        default="auto",
    )
    gantt = commands.add_parser(
        "import-gantt", help="Mermaid gantt を PPTX または JSON に変換"
    )
    gantt.add_argument("source", type=Path)
    gantt.add_argument("-o", "--out", type=Path, required=True)
    gantt.add_argument(
        "--start-month",
        metavar="YYYY-MM",
        help="指定月から12か月の年間・四半期・月間を一括出力",
    )
    gantt.add_argument("--start", metavar="YYYY-MM-DD", help="表示開始日（含む）")
    gantt.add_argument("--end", metavar="YYYY-MM-DD", help="表示終了日（含む）")
    gantt.add_argument("--unit", choices=("day", "week", "month"))
    gantt.add_argument(
        "--delays", action="store_true", help="工程全体の遅延・後続影響を末尾に追加"
    )
    gantt.add_argument("--status", type=Path, help="工程ID別の進捗・実績JSON")
    gantt.add_argument(
        "--today",
        nargs="?",
        const=date.today().isoformat(),
        metavar="YYYY-MM-DD",
        help="本日線を表示。日付指定で基準日を変更",
    )
    gantt.add_argument("--milestone", choices=SYMBOLS)
    gantt.add_argument("--deadline", choices=SYMBOLS)
    svg = commands.add_parser("import-svg")
    svg.add_argument("source", type=Path)
    svg.add_argument("-o", "--out", type=Path, required=True)
    svg.add_argument("--box", type=float, nargs=4, metavar=("X", "Y", "W", "H"))
    mol = commands.add_parser(
        "render-mol", help="SMILES / 反応式から分子構造の SVG（任意で PNG）を出力"
    )
    mol_input = mol.add_mutually_exclusive_group(required=True)
    mol_input.add_argument("--smiles", help="分子の SMILES 文字列")
    mol_input.add_argument("--reaction", help="反応式の SMILES / SMARTS 文字列")
    mol.add_argument("-o", "--out", type=Path, required=True, help="出力 SVG パス")
    mol.add_argument("--png", type=Path, help="フォールバック PNG 出力パス（任意）")
    mol.add_argument("--width-mm", type=float, default=120.0)
    mol.add_argument("--height-mm", type=float, default=80.0)
    mol.add_argument("--style", choices=("acs1996", "standard"), default="acs1996")
    mol.add_argument("--highlight-smarts", help="強調する部分構造の SMARTS")
    mol.add_argument("--legend", default="", help="分子下部のラベル")
    mol.add_argument("--transparent", action="store_true", help="透過背景で描画")
    mol.add_argument("--dpi", type=float, default=300.0)
    mol.add_argument("--rdkit-python", help="RDKit 導入済み Python の実行パス")
    layouts = commands.add_parser("layouts")
    layouts.add_argument("source", type=Path)
    layouts.add_argument(
        "--extract-images",
        type=Path,
        metavar="DIR",
        help="マスターの埋め込み画像を新規ディレクトリに展開",
    )
    outline_cmd = commands.add_parser("outline", help="構成案JSON（outline.json）を検証")
    outline_cmd.add_argument("source", type=Path)
    profile_cmd = commands.add_parser(
        "profile-data", help="外部データの事前プロファイルを出力"
    )
    profile_cmd.add_argument("source", type=Path)
    profile_cmd.add_argument("--sheet", help="XLSX の対象シート名")
    for name in ("build", "validate", "preview", "review"):
        cmd = commands.add_parser(name)
        cmd.add_argument("source", type=Path)
        if name in ("build", "review", "validate"):
            cmd.add_argument("--template", type=Path)
            cmd.add_argument("--layout", type=lambda s: int(s) if s.isdecimal() else s)
            cmd.add_argument(
                "--master-only",
                action="store_true",
                help="テンプレートのマスター・レイアウトのみ継承し、既存スライドを含めない",
            )
            group = cmd.add_mutually_exclusive_group()
            group.add_argument("--profile", default="default")
            group.add_argument(
                "--no-profile", action="store_const", const=None, dest="profile"
            )
        if name in ("build", "preview", "review"):
            cmd.add_argument("-o", "--out", type=Path, required=True)
        if name in ("preview", "review"):
            cmd.add_argument(
                "--renderer",
                choices=("auto", "powerpoint", "libreoffice"),
                default="auto",
            )
    args = parser.parse_args()
    try:
        if args.command == "preflight":
            if args.out.suffix.lower() != ".html" or (
                args.report and args.report.suffix.lower() != ".json"
            ):
                raise ValueError("出力は .html、--report は .json を指定してください")
            if args.out.exists() or (args.report and args.report.exists()):
                raise ValueError("出力ファイルが既に存在します")
            source = args.source
            if source.suffix.lower() == ".json":
                spec = json.loads(source.read_text(encoding="utf-8-sig"))
                if not is_reverse(spec):
                    spec = prefs.apply_settings(spec, prefs.read_profile("default"))
                with TemporaryDirectory() as folder:
                    path = build(
                        spec, Path(folder) / "preview.pptx", base_dir=source.parent
                    )
                    report = inspect_deck(path, args.min_font, args.min_gap)
            else:
                report = inspect_deck(source, args.min_font, args.min_gap)
            args.out.parent.mkdir(parents=True, exist_ok=True)
            with args.out.open("x", encoding="utf8") as stream:
                stream.write(viewer(report, source.name))
            pages = [
                {
                    "slide": i,
                    "issues": p["issues"],
                    "visual_review": p["visual_review"],
                    "text_checks": p["text_checks"],
                }
                for i, p in enumerate(report["pages"], 1)
            ]
            if args.report:
                save_json(args.report, {"pages": pages})
            print(
                json.dumps(
                    {
                        "html": str(args.out),
                        "pages": len(pages),
                        "issues": sum(len(p["issues"]) for p in pages),
                        "visual_review": sum(len(p["visual_review"]) for p in pages),
                    },
                    ensure_ascii=False,
                )
            )
        elif args.command == "hygiene":
            print(json.dumps(run_hygiene_command(args), ensure_ascii=False, indent=2))
        elif args.command == "import-gantt":
            symbols = {
                k: getattr(args, k)
                for k in ("milestone", "deadline")
                if getattr(args, k)
            }
            status = None
            if args.status:
                status = json.loads(args.status.read_text(encoding="utf-8-sig"))
                if not isinstance(status, dict):
                    raise ValueError("実績は工程ID別のオブジェクトで指定してください")
            spec = convert_gantt(
                args.source.read_text(encoding="utf-8-sig"),
                start=args.start,
                end=args.end,
                unit=args.unit,
                symbols=symbols,
                start_month=args.start_month,
                status=status,
                today=args.today,
                delays=args.delays,
            )
            if args.out.suffix.lower() == ".json":
                validate(spec)
                save_json(args.out, spec)
            elif args.out.suffix.lower() == ".pptx":
                build(
                    prefs.apply_settings(spec, prefs.read_profile("default")), args.out
                )
            else:
                raise ValueError("出力は .json または .pptx を指定してください")
            print(args.out)
        elif args.command == "import-svg":
            spec = convert_svg(args.source, args.box)
            validate(spec)
            save_json(args.out, spec)
            print(args.out)
        elif args.command == "render-mol":
            mol_obj: dict[str, object] = {
                "style": args.style,
                "transparent": args.transparent,
                "dpi": args.dpi,
            }
            if args.smiles is not None:
                mol_obj["smiles"] = args.smiles
            else:
                mol_obj["reaction"] = args.reaction
            if args.highlight_smarts is not None:
                mol_obj["highlight_smarts"] = args.highlight_smarts
            if args.legend:
                mol_obj["legend"] = args.legend
            if args.rdkit_python is not None:
                mol_obj["rdkit_python"] = args.rdkit_python
            report = render_mol_files(
                mol_obj,
                args.out,
                png_out=args.png,
                width_mm=args.width_mm,
                height_mm=args.height_mm,
            )
            print(json.dumps(report, ensure_ascii=False))
        elif args.command == "layout":
            deck = Presentation(args.source)
            request = json.loads(args.request.read_text(encoding="utf-8-sig"))
            report = deck.layout(request)
            if args.html:
                if args.html.suffix.lower() != ".html":
                    raise ValueError("比較レポートは .html を指定してください")
                args.html.parent.mkdir(parents=True, exist_ok=True)
                with args.html.open("x", encoding="utf-8") as stream:
                    stream.write(layout_html(report))
            if args.out:
                if not report["edits"]:
                    raise ValueError("移動する図形がありません")
                deck.plan(report["edits"]).save_as(args.out)
            print(json.dumps(report, ensure_ascii=False))
        elif args.command == "reverse":
            report = reverse(args.source, args.out, args.renderer)
            print(
                json.dumps(
                    {
                        "report": str(args.out / "report.json"),
                        "pages": report["pages"],
                        "changed_parts": report["changed_parts"],
                        "renderer": report["preview"]["renderer"],
                    },
                    ensure_ascii=False,
                )
            )
        elif args.command == "sync":
            print(
                json.dumps(
                    sync(args.source, args.out, args.previous), ensure_ascii=False
                )
            )
        elif args.command == "patch":
            print(
                json.dumps(
                    patch(args.source, args.snapshot, args.changes, args.out),
                    ensure_ascii=False,
                )
            )
        elif args.command == "layouts":
            template = load_template(args.source)
            assert template is not None
            report = template.describe(extract_images=args.extract_images)
            print(json.dumps(report, ensure_ascii=False, indent=2))
        elif args.command == "prefs":
            print(json.dumps(preferences_command(args), ensure_ascii=False, indent=2))
        elif args.command == "outline":
            report = validate_outline(
                json.loads(args.source.read_text(encoding="utf-8-sig"))
            )
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0 if report["ok"] else 1
        elif args.command == "profile-data":
            print(
                json.dumps(
                    profile_data(args.source, args.sheet),
                    ensure_ascii=False,
                    indent=2,
                )
            )
        elif args.command in ("preview", "review"):
            if args.command == "review":
                report = review(
                    args.source,
                    args.out,
                    args.renderer,
                    args.profile,
                    args.template,
                    args.layout,
                    master_only=args.master_only,
                )
            else:
                report = preview(args.source, args.out, args.renderer)
            print(json.dumps(report, ensure_ascii=False))
            if report["renderer"] == "none":
                return 3
        else:
            spec = json.loads(args.source.read_text(encoding="utf-8-sig"))
            if args.profile is not None and not is_reverse(spec):
                spec = prefs.apply_settings(spec, prefs.read_profile(args.profile))
            if args.command == "validate":
                validate(
                    spec,
                    base_dir=args.source.parent,
                    template=args.template,
                    layout=args.layout,
                    master_only=args.master_only,
                )
                print("OK")
            else:
                print(
                    build(
                        spec,
                        args.out,
                        base_dir=args.source.parent,
                        template=args.template,
                        layout=args.layout,
                        master_only=args.master_only,
                    )
                )
    except (ValueError, OSError, RecursionError, sqlite3.Error) as exc:
        parser.error(f"{getattr(args, 'source', args.command)}: {exc}")
    return 0
