"""Desktop PowerPoint bridge and optional LibreOffice preview."""

import os
import posixpath
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from .drawing import TRACKING, require
from .package import NS, R


def slide_parts(source):
    """Use the presentation order, not ZIP member names."""
    require(source.suffix.lower() == ".pptx", "入力は .pptx に限定します")
    try:
        with ZipFile(source) as archive:
            deck = ET.fromstring(archive.read("ppt/presentation.xml"))
            rels = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
            paths = {
                r.attrib["Id"]: r.attrib["Target"]
                for r in rels
                if r.get("Type") == R + "/slide" and r.get("TargetMode") != "External"
            }
            slides = []
            for ref in deck.findall("p:sldIdLst/p:sldId", NS):
                target = paths[ref.attrib[f"{{{R}}}id"]]
                path = posixpath.normpath(posixpath.join("ppt", target)).lstrip("/")
                slides.append(ET.fromstring(archive.read(path)))
    except (BadZipFile, KeyError, ET.ParseError, RuntimeError) as exc:
        raise ValueError(f"PPTXを解析できません: {exc}") from exc
    require(slides, "スライドがありません")
    return slides


def resolve_shape(source, page, key):
    slides = slide_parts(source)
    require(1 <= page <= len(slides), f"スライド番号は1〜{len(slides)}")
    slide = slides[page - 1]
    matches = []
    for nv in slide.findall("p:cSld/p:spTree/*/*/p:cNvPr", NS):
        identity = nv.find(f"a:extLst/a:ext/{{{TRACKING}}}identity", NS)
        if identity is not None and identity.get("id") == key:
            matches.append(nv.get("id", ""))
    require(
        len(matches) == 1, f"slide {page}: 最上位のID {key!r} を一意に特定できません"
    )
    value = matches[0]
    require(value.isdecimal() and 0 < int(value) <= 2147483647, "図形IDが不正です")
    require(
        sum(n.get("id") == value for n in slide.findall(".//p:cNvPr", NS)) == 1,
        "図形の数値IDが重複しています",
    )
    return int(value)


def run_command(args):
    try:
        result = subprocess.run(
            args,
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
        )
    except (subprocess.TimeoutExpired, OSError) as exc:
        raise ValueError(f"{args[0]}: {exc}") from exc
    if result.returncode:
        raise ValueError(
            (result.stderr or result.stdout).strip() or f"exit {result.returncode}"
        )
    return result.stdout.strip()


def powerpoint(action, source, *options):
    require(sys.platform == "win32", "Windows版PowerPointが必要です")
    exe = (
        Path(os.environ.get("SystemRoot", "C:/Windows"))
        / "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    script = Path(__file__).with_name("powerpoint.ps1")
    status = run_command(
        [
            str(exe),
            "-NoProfile",
            "-NonInteractive",
            "-STA",
            "-File",
            str(script),
            "-Action",
            action,
            "-Source",
            str(source.resolve()),
            *options,
        ]
    )
    require(status.endswith(f" {action} OK"), "PowerPointの成功応答がありません")
    return status


def copy_shape(source, page, key):
    shape_id = resolve_shape(source, page, key)
    return powerpoint("copy", source, "-Page", str(page), "-ShapeId", str(shape_id))


def libreoffice(source, folder):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    converter = shutil.which("pdftoppm")
    if not soffice or not converter:
        raise ValueError("LibreOffice と pdftoppm が必要です")
    profile = (folder / "profile").resolve().as_uri()
    run_command(
        [
            soffice,
            f"-env:UserInstallation={profile}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(folder),
            str(source.resolve()),
        ]
    )
    pdf = folder / (source.stem + ".pdf")
    require(pdf.is_file(), "PDFが生成されませんでした")
    run_command(
        [
            converter,
            "-scale-to-x",
            "1600",
            "-scale-to-y",
            "-1",
            "-png",
            str(pdf),
            str(folder / "page"),
        ]
    )
    for image in folder.glob("page-*.png"):
        index = int(image.stem.split("-")[-1])
        image.rename(folder / f"slide_{index:02}.png")


def png_dimensions(path):
    """Reject truncated exports and corrupt chunks before publishing a preview."""
    message = f"PNG不正: {path.name}"
    with path.open("rb") as stream:
        require(stream.read(8) == b"\x89PNG\r\n\x1a\n", message)
        dimensions = None
        data_size = 0
        while True:
            header = stream.read(8)
            require(len(header) == 8, message)
            length, kind = struct.unpack(">I4s", header)
            require(length <= path.stat().st_size - stream.tell() - 4, message)
            payload = stream.read(length)
            checksum = stream.read(4)
            require(
                checksum == struct.pack(">I", zlib.crc32(payload, zlib.crc32(kind))),
                message,
            )
            if dimensions is None:
                require(kind == b"IHDR" and length == 13, message)
                dimensions = struct.unpack(">II", payload[:8])
                require(min(dimensions) > 0, message)
            elif kind == b"IDAT":
                data_size += length
            elif kind == b"IEND":
                require(length == 0 and data_size > 0 and not stream.read(1), message)
                return dimensions


def preview(source, output, renderer="auto"):
    require(not output.exists(), f"出力先は新規フォルダを指定してください: {output}")
    total = len(slide_parts(source))
    warnings = []
    engines = ["powerpoint", "libreoffice"] if renderer == "auto" else [renderer]
    for engine in engines:
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            try:
                if engine == "powerpoint":
                    status = powerpoint("preview", source, "-Destination", str(folder))
                elif engine == "libreoffice":
                    libreoffice(source, folder)
                    status = "LibreOffice + pdftoppm"
                else:
                    raise ValueError(f"未対応の描画方法: {engine}")
                images = [folder / f"slide_{i:02}.png" for i in range(1, total + 1)]
                require(
                    len(list(folder.glob("slide_*.png"))) == total,
                    "画像数が一致しません",
                )
                for image in images:
                    png_dimensions(image)
            except (ValueError, OSError) as exc:
                warnings.append(f"{engine}: {exc}")
                continue
            output.mkdir(parents=True)
            for image in images:
                shutil.copyfile(image, output / image.name)
            return {
                "status": status,
                "renderer": engine,
                "pages": total,
                "warnings": warnings,
            }
    if renderer != "auto":
        raise ValueError("\n".join(warnings))
    return {"renderer": "none", "pages": total, "warnings": warnings}
