"""Generate and edit local PowerPoint presentations."""

from io import BytesIO
from pathlib import Path

from .drawing import compile_deck
from .package import write_package
from .patch import AmbiguousShapeError as AmbiguousShapeError
from .patch import EditPlan as EditPlan
from .patch import Presentation as Presentation
from .patch import ShapeNotFoundError as ShapeNotFoundError
from .patch import SourceChangedError as SourceChangedError
from .reverse import is_reverse, rebuild
from .reverse import reverse as reverse
from .template import Template


def load_template(source):
    if source is None or isinstance(source, Template):
        return source
    return Template(source)


def _resolve_template(template, master_only: bool):
    if type(master_only) is not bool:
        raise ValueError("master_only は真偽値で指定してください")
    base = load_template(template)
    if master_only and base is None:
        raise ValueError("master_only の指定にはテンプレートが必要です")
    return base, (base.without_slides() if base is not None and master_only else base)


def validate(
    spec,
    *,
    base_dir: str | Path = ".",
    template=None,
    layout=None,
    master_only: bool = False,
):
    if type(master_only) is not bool:
        raise ValueError("master_only は真偽値で指定してください")
    if is_reverse(spec):
        if master_only:
            raise ValueError("逆変換 JSON では master_only を指定できません")
        return rebuild(spec, base_dir, template=template, layout=layout)
    _, effective = _resolve_template(template, master_only)
    compile_deck(spec, base_dir, effective, layout)


def build(
    spec,
    output,
    *,
    base_dir: str | Path = ".",
    template=None,
    layout=None,
    master_only: bool = False,
):
    if type(master_only) is not bool:
        raise ValueError("master_only は真偽値で指定してください")
    path = Path(output)
    if path.suffix.lower() != ".pptx":
        raise ValueError("出力には .pptx を指定してください")
    if is_reverse(spec):
        if master_only:
            raise ValueError("逆変換 JSON では master_only を指定できません")
        rebuild(spec, base_dir, path, template=template, layout=layout)
        return path
    data = BytesIO()
    base, effective = _resolve_template(template, master_only)
    if base is not None and path.resolve() == base.path.resolve():
        raise ValueError("テンプレート原本は上書きできません")
    write_package(data, *compile_deck(spec, base_dir, effective, layout), template=effective)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as dest:
        dest.write(data.getbuffer())
    return path
