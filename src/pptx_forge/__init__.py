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


def validate(spec, *, base_dir: str | Path = ".", template=None, layout=None):
    if is_reverse(spec):
        return rebuild(spec, base_dir, template=template, layout=layout)
    compile_deck(spec, base_dir, load_template(template), layout)


def build(spec, output, *, base_dir: str | Path = ".", template=None, layout=None):
    path = Path(output)
    if path.suffix.lower() != ".pptx":
        raise ValueError("出力には .pptx を指定してください")
    if is_reverse(spec):
        rebuild(spec, base_dir, path, template=template, layout=layout)
        return path
    data = BytesIO()
    base = load_template(template)
    if base is not None and path.resolve() == base.path.resolve():
        raise ValueError("テンプレート原本は上書きできません")
    write_package(data, *compile_deck(spec, base_dir, base, layout), template=base)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as dest:
        dest.write(data.getbuffer())
    return path
