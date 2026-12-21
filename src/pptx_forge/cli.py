import argparse
import json
import platform
import sqlite3
from pathlib import Path

from . import build, load_template, validate
from . import preferences as prefs
from .data import select
from .learning import infer
from .office import copy_shape, preview
from .patch import patch
from .svg import convert_svg
from .sync import save_json, sync


def snapshot(spec, base, revision):
    """Freeze the selected rows and embedded images for independent rebuilds."""
    assets = 0

    def visit(obj):
        nonlocal assets
        if obj["type"] == "group":
            for child in obj["children"]:
                visit(child)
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

    for slide in spec["slides"]:
        for obj in slide["objects"]:
            visit(obj)


def review(spec_path, project, renderer, profile=None, template=None, layout=None):
    """Preserve each attempt, including a partially failed render."""
    raw = spec_path.read_bytes()
    settings = prefs.read_profile(profile) if profile else {}
    spec = prefs.apply_settings(json.loads(raw.decode("utf-8-sig")), settings)
    base = load_template(template)
    validate(spec, base_dir=spec_path.parent, template=base, layout=layout)
    history = project / "history"
    history.mkdir(parents=True, exist_ok=True)
    versions = [int(p.name[1:]) for p in history.glob("v*") if p.name[1:].isdecimal()]
    revision = history / f"v{max(versions, default=0) + 1:03}"
    revision.mkdir()
    snapshot(spec, spec_path.parent, revision)
    if spec != json.loads(raw.decode("utf-8-sig")):
        raw = json.dumps(spec, ensure_ascii=False, indent=2).encode("utf-8")
    (revision / "spec.json").write_bytes(raw)
    deck = build(
        spec, revision / "output.pptx", base_dir=revision, template=base, layout=layout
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
            "existing_slides": len(base.ids),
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
    svg = commands.add_parser("import-svg")
    svg.add_argument("source", type=Path)
    svg.add_argument("-o", "--out", type=Path, required=True)
    svg.add_argument("--box", type=float, nargs=4, metavar=("X", "Y", "W", "H"))
    commands.add_parser("layouts").add_argument("source", type=Path)
    for name in ("build", "validate", "preview", "review", "copy"):
        cmd = commands.add_parser(name)
        cmd.add_argument("source", type=Path)
        if name in ("build", "review", "validate"):
            cmd.add_argument("--template", type=Path)
            cmd.add_argument("--layout", type=lambda s: int(s) if s.isdecimal() else s)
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
        if name == "copy":
            cmd.add_argument("--slide", type=int, default=1)
            cmd.add_argument("--id", required=True)
    args = parser.parse_args()
    try:
        if args.command == "import-svg":
            spec = convert_svg(args.source, args.box)
            validate(spec)
            save_json(args.out, spec)
            print(args.out)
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
            print(json.dumps(template.describe(), ensure_ascii=False, indent=2))
        elif args.command == "prefs":
            print(json.dumps(preferences_command(args), ensure_ascii=False, indent=2))
        elif args.command == "copy":
            print(copy_shape(args.source, args.slide, args.id))
            print("貼り付け後にコピー元の作業用ウィンドウを閉じてください。")
        elif args.command in ("preview", "review"):
            if args.command == "review":
                report = review(
                    args.source,
                    args.out,
                    args.renderer,
                    args.profile,
                    args.template,
                    args.layout,
                )
            else:
                report = preview(args.source, args.out, args.renderer)
            print(json.dumps(report, ensure_ascii=False))
            if report["renderer"] == "none":
                return 3
        else:
            spec = json.loads(args.source.read_text(encoding="utf-8-sig"))
            if args.profile is not None:
                spec = prefs.apply_settings(spec, prefs.read_profile(args.profile))
            if args.command == "validate":
                validate(
                    spec,
                    base_dir=args.source.parent,
                    template=args.template,
                    layout=args.layout,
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
                    )
                )
    except (ValueError, OSError, RecursionError, sqlite3.Error) as exc:
        parser.error(f"{getattr(args, 'source', args.command)}: {exc}")
    return 0
