"""Generate editable slide decks from diagram specifications."""

from io import BytesIO
from pathlib import Path

from .drawing import compile_deck
from .package import write_package
from .template import Template


def load_template(source):
    if source is None or isinstance(source, Template):
        return source
    return Template(source)


def validate(spec, *, base_dir: str | Path = ".", template=None, layout=None):
    compile_deck(spec, base_dir, load_template(template), layout)


def build(spec, output, *, base_dir: str | Path = ".", template=None, layout=None):
    path = Path(output)
    if path.suffix.lower() != ".pptx":
        raise ValueError("出力には .pptx を指定してください")
    data = BytesIO()
    base = load_template(template)
    if base is not None and path.resolve() == base.path.resolve():
        raise ValueError("テンプレート原本は上書きできません")
    write_package(data, *compile_deck(spec, base_dir, base, layout), template=base)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("xb") as dest:
        dest.write(data.getbuffer())
    return path
