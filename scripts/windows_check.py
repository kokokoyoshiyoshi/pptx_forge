"""Run from a source checkout. No pip installation or private deck required."""

import argparse
import hashlib
import json
import os
import platform
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def inspect_saved(path):
    sys.path.insert(0, str(ROOT / "src"))
    from pptx_forge.drawing import TRACKING
    from pptx_forge.office import slide_parts
    from pptx_forge.package import NS

    slides = slide_parts(path)
    for i, slide in enumerate(slides, 1):
        identities = slide.findall(f".//{{{TRACKING}}}identity")
        print(
            json.dumps(
                {
                    "slide": i,
                    "charts": len(slide.findall(".//c:chart", NS)),
                    "tables": len(slide.findall(".//a:tbl", NS)),
                    "groups": len(slide.findall(".//p:grpSp", NS)),
                    "shapes": len(slide.findall(".//p:sp", NS)),
                    "lines": len(slide.findall(".//p:cxnSp", NS)),
                    "pictures": len(slide.findall(".//p:pic", NS)),
                    "identities": len(identities),
                    "flow_ids": sum(item.get("id") == "flow" for item in identities),
                }
            )
        )


def main():
    parser = argparse.ArgumentParser()
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--suite", action="store_true", help="Run all desktop PowerPoint diagnostics"
    )
    mode.add_argument(
        "--portable",
        action="store_true",
        help="Run LibreOffice checks without desktop PowerPoint",
    )
    mode.add_argument(
        "--copy", action="store_true", help="Replace clipboard with sample group"
    )
    mode.add_argument(
        "--inspect",
        type=Path,
        help="Count objects in saved sample without using Office",
    )
    args = parser.parse_args()
    if args.inspect:
        inspect_saved(args.inspect)
        return 0
    if sys.platform != "win32" and not args.portable:
        parser.error("Run on Windows with desktop PowerPoint.")
    if args.suite or args.portable:
        from integration import suite

        return suite("libreoffice" if args.portable else "powerpoint")
    base = ROOT / "outputs"
    base.mkdir(exist_ok=True)
    run = Path(tempfile.mkdtemp(prefix="windows-", dir=base))
    print("診断先", run)
    source = ROOT / "examples" / "flow.json"
    deck = run / "sample.pptx"
    steps = [
        ["validate", source, "--no-profile"],
        ["build", source, "-o", deck, "--no-profile"],
        ["preview", deck, "--renderer", "powerpoint", "-o", run / "preview"],
    ]
    if args.copy:
        steps.append(["copy", deck, "--slide", "1", "--id", "flow"])
    log = run / "check.log"
    with log.open("w", encoding="utf-8") as out:

        def record(message):
            print(message, flush=True)
            print(message, file=out, flush=True)

        record(f"Windows {platform.version()} Python {platform.python_version()}")
        bridge = ROOT / "src/pptx_forge/powerpoint.ps1"
        record("bridge sha256 " + hashlib.sha256(bridge.read_bytes()).hexdigest())
        for step in steps:
            result = subprocess.run(
                [sys.executable, "-m", "pptx_forge", *step],
                cwd=ROOT / "src",
                env={**os.environ, "PYTHONUTF8": "1"},
                check=False,
                capture_output=True,
                encoding="utf-8",
                errors="replace",
            )
            record(f"{step[0]} exit={result.returncode}")
            record((result.stdout + result.stderr).strip())
            if result.returncode:
                return result.returncode
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
