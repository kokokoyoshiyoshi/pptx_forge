"""LaTeX-like math expression compiler to PowerPoint native OMML (stdlib only).

Produces an ``<mc:AlternateContent>`` element embedding Office Math Markup
Language (``a14:m`` / ``m:oMathPara`` / ``m:oMath``) for PowerPoint 2016/365
and LibreOffice Impress, paired with a plain-text ``<mc:Fallback>`` run.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from xml.etree import ElementTree as ET

from .chem import parse_chem_runs
from .package import A14, MC, A, M, add, solid

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MINUS = "\u2212"

_COLOR_RE = re.compile(
    r"#[0-9a-fA-F]{6}|[0-9a-fA-F]{6}|theme:(?:accent[1-6]|tx[12]|bg[12]|dk[12]|lt[12])"
)
_CTRL_XML_RE = re.compile(
    r"[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]"
)

GREEK: dict[str, str] = {
    # Lowercase
    "alpha": "\u03b1",
    "beta": "\u03b2",
    "gamma": "\u03b3",
    "delta": "\u03b4",
    "epsilon": "\u03b5",
    "varepsilon": "\u03b5",
    "zeta": "\u03b6",
    "eta": "\u03b7",
    "theta": "\u03b8",
    "vartheta": "\u03d1",
    "iota": "\u03b9",
    "kappa": "\u03ba",
    "lambda": "\u03bb",
    "mu": "\u03bc",
    "nu": "\u03bd",
    "xi": "\u03be",
    "omicron": "\u03bf",
    "pi": "\u03c0",
    "varpi": "\u03d6",
    "rho": "\u03c1",
    "varrho": "\u03f1",
    "sigma": "\u03c3",
    "varsigma": "\u03c2",
    "tau": "\u03c4",
    "upsilon": "\u03c5",
    "phi": "\u03c6",
    "varphi": "\u03d5",
    "chi": "\u03c7",
    "psi": "\u03c8",
    "omega": "\u03c9",
    # Uppercase
    "Alpha": "\u0391",
    "Beta": "\u0392",
    "Gamma": "\u0393",
    "Delta": "\u0394",
    "Epsilon": "\u0395",
    "Zeta": "\u0396",
    "Eta": "\u0397",
    "Theta": "\u0398",
    "Iota": "\u0399",
    "Kappa": "\u039a",
    "Lambda": "\u039b",
    "Mu": "\u039c",
    "Nu": "\u039d",
    "Xi": "\u039e",
    "Omicron": "\u039f",
    "Pi": "\u03a0",
    "Rho": "\u03a1",
    "Sigma": "\u03a3",
    "Tau": "\u03a4",
    "Upsilon": "\u03a5",
    "Phi": "\u03a6",
    "Chi": "\u03a7",
    "Psi": "\u03a8",
    "Omega": "\u03a9",
}

SYMBOLS: dict[str, str] = {
    "cdot": "\u22c5",
    "times": "\u00d7",
    "div": "\u00f7",
    "pm": "\u00b1",
    "mp": "\u2213",
    "approx": "\u2248",
    "le": "\u2264",
    "leq": "\u2264",
    "ge": "\u2265",
    "geq": "\u2265",
    "neq": "\u2260",
    "ne": "\u2260",
    "equiv": "\u2261",
    "propto": "\u221d",
    "infty": "\u221e",
    "partial": "\u2202",
    "nabla": "\u2207",
    "to": "\u2192",
    "rightarrow": "\u2192",
    "leftarrow": "\u2190",
    "rightleftharpoons": "\u21cc",
    "circ": "\u2218",
    "ddagger": "\u2021",
    "degree": "\u00b0",
}

UPRIGHT_FUNCS: set[str] = {
    "sin",
    "cos",
    "tan",
    "cot",
    "sec",
    "csc",
    "arcsin",
    "arccos",
    "arctan",
    "sinh",
    "cosh",
    "tanh",
    "log",
    "ln",
    "exp",
    "lim",
    "max",
    "min",
    "sup",
    "inf",
    "det",
    "arg",
}

SPACES: dict[str, str] = {
    ",": "\u2009",
    ";": "\u2005",
    ":": "\u2005",
    "!": "",
    " ": " ",
    "quad": "\u2001",
    "qquad": "\u2001\u2001",
}

NARY_CHARS: dict[str, str] = {
    "sum": "\u2211",
    "int": "\u222b",
    "prod": "\u220f",
}

RELATION_STOP_SYMBOLS: set[str] = {
    "=",
    "<",
    ">",
    ",",
    ";",
    "\u2248",
    "\u2264",
    "\u2265",
    "\u2260",
    "\u2261",
    "\u221d",
    "\u2192",
    "\u2190",
    "\u21cc",
}

VALID_DELIMS: dict[str, str] = {
    "(": "(",
    ")": ")",
    "[": "[",
    "]": "]",
    "|": "|",
    "{": "{",
    "}": "}",
    ".": "",
}


# ---------------------------------------------------------------------------
# AST nodes
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class RunNode:
    text: str
    normal: bool = False
    italic: bool = False


@dataclass(frozen=True)
class SeqNode:
    items: tuple[Node, ...]


@dataclass(frozen=True)
class FracNode:
    num: Node
    den: Node


@dataclass(frozen=True)
class RadNode:
    body: Node
    deg: Node | None = None


@dataclass(frozen=True)
class ScriptNode:
    base: Node
    sub: Node | None = None
    sup: Node | None = None


@dataclass(frozen=True)
class DelimNode:
    beg: str
    end: str
    body: Node


@dataclass(frozen=True)
class NaryNode:
    op: str  # "sum" | "int" | "prod"
    sub: Node | None
    sup: Node | None
    body: Node


@dataclass(frozen=True)
class ChemNode:
    expr: str


Node = RunNode | SeqNode | FracNode | RadNode | ScriptNode | DelimNode | NaryNode | ChemNode


# ---------------------------------------------------------------------------
# Recursive-Descent Parser
# ---------------------------------------------------------------------------


class _Parser:
    def __init__(self, expr: str) -> None:
        self.expr = expr
        self.n = len(expr)
        self.pos = 0

    def _skip_ws(self) -> None:
        while self.pos < self.n and self.expr[self.pos].isspace():
            self.pos += 1

    def _read_braced_raw(self, cmd_name: str) -> str:
        self._skip_ws()
        if self.pos >= self.n or self.expr[self.pos] != "{":
            raise ValueError(f"\\{cmd_name} には波括弧引数が必要です")
        depth = 0
        start = self.pos + 1
        i = self.pos
        while i < self.n:
            ch = self.expr[i]
            if ch == "\\" and i + 1 < self.n and self.expr[i + 1] in "{}":
                i += 2
                continue
            if ch == "{":
                depth += 1
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    self.pos = i + 1
                    return self.expr[start:i]
            i += 1
        raise ValueError(f"\\{cmd_name} の波括弧が閉じていません")

    def _read_cmd_name(self) -> str:
        """Read command name after leading backslash at ``self.pos``."""
        self.pos += 1  # consume '\'
        if self.pos >= self.n:
            raise ValueError("末尾に単独のバックスラッシュがあります")
        ch = self.expr[self.pos]
        if ch.isalpha():
            start = self.pos
            while self.pos < self.n and self.expr[self.pos].isalpha():
                self.pos += 1
            return self.expr[start : self.pos]
        self.pos += 1
        return ch

    def _peek_cmd(self) -> str | None:
        save = self.pos
        self._skip_ws()
        if self.pos < self.n and self.expr[self.pos] == "\\":
            name = self._read_cmd_name()
            self.pos = save
            return name
        self.pos = save
        return None

    def _read_delim(self, which: str) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            raise ValueError(f"\\{which} の区切り記号がありません")
        ch = self.expr[self.pos]
        if ch == "\\":
            name = self._read_cmd_name()
            if name in ("{", "}"):
                return name
            raise ValueError(f"\\{which} の区切り記号が不正です: \\{name}")
        if ch in VALID_DELIMS:
            self.pos += 1
            return VALID_DELIMS[ch]
        raise ValueError(f"\\{which} の区切り記号が不正です: {ch!r}")

    def parse(self) -> Node:
        node = self._parse_seq(stop_chars=set(), stop_right=False, upright=False)
        self._skip_ws()
        if self.pos < self.n:
            raise ValueError(f"対応しない記号があります: {self.expr[self.pos :]!r}")
        if isinstance(node, SeqNode) and not node.items:
            raise ValueError("数式が空です")
        return node

    def _parse_seq(
        self,
        *,
        stop_chars: set[str],
        stop_right: bool,
        upright: bool,
        stop_at_relation: bool = False,
    ) -> Node:
        items: list[Node] = []
        while True:
            self._skip_ws()
            if self.pos >= self.n:
                break
            ch = self.expr[self.pos]
            if ch in stop_chars:
                break
            if ch in "})]":
                # Unmatched closing bracket if not in stop_chars
                raise ValueError(f"括弧が対応していません: {ch!r}")
            if ch == "\\":
                peek = self._peek_cmd()
                if peek == "right":
                    if stop_right:
                        break
                    raise ValueError("対応する \\left がない \\right があります")
                if (
                    stop_at_relation
                    and peek is not None
                    and peek in SYMBOLS
                    and SYMBOLS[peek] in RELATION_STOP_SYMBOLS
                ):
                    break
            if stop_at_relation and ch in RELATION_STOP_SYMBOLS:
                break
            items.append(self._parse_term(upright=upright))
        if len(items) == 1:
            return items[0]
        return SeqNode(tuple(items))

    def _parse_term(self, *, upright: bool) -> Node:
        self._skip_ws()
        if self.pos >= self.n:
            raise ValueError("式の途中で終了しました")
        ch = self.expr[self.pos]
        if ch in ("^", "_"):
            raise ValueError(f"基底のないスクリプト記号 '{ch}' があります")

        # Handle \sum, \int, \prod as n-ary operator terms
        if ch == "\\" and self._peek_cmd() in NARY_CHARS:
            return self._parse_nary(upright=upright)

        base = self._parse_atom(upright=upright)
        sub: Node | None = None
        sup: Node | None = None
        while True:
            save = self.pos
            self._skip_ws()
            if self.pos < self.n and self.expr[self.pos] in ("^", "_"):
                op = self.expr[self.pos]
                self.pos += 1
                arg = self._parse_script_arg(upright=upright)
                if op == "_":
                    if sub is not None:
                        raise ValueError("下付き '_' が重複しています")
                    sub = arg
                else:
                    if sup is not None:
                        raise ValueError("上付き '^' が重複しています")
                    sup = arg
            else:
                self.pos = save
                break
        if sub is not None or sup is not None:
            return ScriptNode(base=base, sub=sub, sup=sup)
        return base

    def _parse_nary(self, *, upright: bool) -> Node:
        op = self._read_cmd_name()
        sub: Node | None = None
        sup: Node | None = None
        while True:
            save = self.pos
            self._skip_ws()
            if self.pos < self.n and self.expr[self.pos] in ("^", "_"):
                kind = self.expr[self.pos]
                self.pos += 1
                arg = self._parse_script_arg(upright=upright)
                if kind == "_":
                    if sub is not None:
                        raise ValueError(f"\\{op} の下限が重複しています")
                    sub = arg
                else:
                    if sup is not None:
                        raise ValueError(f"\\{op} の上限が重複しています")
                    sup = arg
            else:
                self.pos = save
                break
        body = self._parse_seq(
            stop_chars={"}", ")", "]"},
            stop_right=True,
            upright=upright,
            stop_at_relation=True,
        )
        return NaryNode(op=op, sub=sub, sup=sup, body=body)

    def _parse_script_arg(self, *, upright: bool) -> Node:
        self._skip_ws()
        if self.pos >= self.n:
            raise ValueError("上付き・下付きの引数がありません")
        ch = self.expr[self.pos]
        if ch in "})]^_":
            raise ValueError(f"上付き・下付きの引数が不正です: {ch!r}")
        return self._parse_atom(upright=upright)

    def _parse_group_arg(self, cmd_name: str, *, upright: bool) -> Node:
        self._skip_ws()
        if self.pos >= self.n:
            raise ValueError(f"\\{cmd_name} の引数が不足しています")
        if self.expr[self.pos] == "{":
            node = self._parse_braced_group(upright=upright)
            if isinstance(node, SeqNode) and not node.items:
                raise ValueError(f"\\{cmd_name} の引数が空です")
            return node
        ch = self.expr[self.pos]
        if ch in "})]^_":
            raise ValueError(f"\\{cmd_name} の引数が不足しています")
        return self._parse_atom(upright=upright)

    def _parse_braced_group(self, *, upright: bool) -> Node:
        assert self.expr[self.pos] == "{"
        self.pos += 1
        node = self._parse_seq(stop_chars={"}"}, stop_right=False, upright=upright)
        self._skip_ws()
        if self.pos >= self.n or self.expr[self.pos] != "}":
            raise ValueError("波括弧 '{' が閉じていません")
        self.pos += 1
        return node

    def _parse_atom(self, *, upright: bool) -> Node:
        self._skip_ws()
        if self.pos >= self.n:
            raise ValueError("数式要素がありません")
        ch = self.expr[self.pos]

        # Braced group {...}
        if ch == "{":
            return self._parse_braced_group(upright=upright)

        # Plain balanced parentheses (...) and brackets [...]
        if ch == "(":
            self.pos += 1
            inner = self._parse_seq(stop_chars={")"}, stop_right=False, upright=upright)
            self._skip_ws()
            if self.pos >= self.n or self.expr[self.pos] != ")":
                raise ValueError("丸括弧 '(' が閉じていません")
            self.pos += 1
            return SeqNode((RunNode("("), inner, RunNode(")")))

        if ch == "[":
            self.pos += 1
            inner = self._parse_seq(stop_chars={"]"}, stop_right=False, upright=upright)
            self._skip_ws()
            if self.pos >= self.n or self.expr[self.pos] != "]":
                raise ValueError("角括弧 '[' が閉じていません")
            self.pos += 1
            return SeqNode((RunNode("["), inner, RunNode("]")))

        # Backslash commands
        if ch == "\\":
            name = self._read_cmd_name()
            if name == "frac":
                num = self._parse_group_arg("frac", upright=upright)
                den = self._parse_group_arg("frac", upright=upright)
                return FracNode(num=num, den=den)
            if name == "sqrt":
                self._skip_ws()
                deg: Node | None = None
                if self.pos < self.n and self.expr[self.pos] == "[":
                    self.pos += 1
                    deg = self._parse_seq(
                        stop_chars={"]"}, stop_right=False, upright=upright
                    )
                    self._skip_ws()
                    if self.pos >= self.n or self.expr[self.pos] != "]":
                        raise ValueError("\\sqrt の次数括弧 '[' が閉じていません")
                    self.pos += 1
                    if isinstance(deg, SeqNode) and not deg.items:
                        raise ValueError("\\sqrt の次数が空です")
                body = self._parse_group_arg("sqrt", upright=upright)
                return RadNode(body=body, deg=deg)
            if name == "left":
                beg = self._read_delim("left")
                inner = self._parse_seq(
                    stop_chars=set(), stop_right=True, upright=upright
                )
                self._skip_ws()
                if self._peek_cmd() != "right":
                    raise ValueError("\\left に対応する \\right がありません")
                self._read_cmd_name()  # consume \right
                end = self._read_delim("right")
                return DelimNode(beg=beg, end=end, body=inner)
            if name == "right":
                raise ValueError("対応する \\left がない \\right があります")
            if name == "text":
                raw = self._read_braced_raw("text")
                if not raw:
                    raise ValueError("\\text の内容が空です")
                return RunNode(raw, normal=True)
            if name == "mathrm":
                self._skip_ws()
                if self.pos >= self.n or self.expr[self.pos] != "{":
                    raise ValueError("\\mathrm には波括弧引数が必要です")
                inner = self._parse_braced_group(upright=True)
                if isinstance(inner, SeqNode) and not inner.items:
                    raise ValueError("\\mathrm の内容が空です")
                return inner
            if name == "ce":
                raw = self._read_braced_raw("ce")
                # Validate immediately via chem.parse_chem_runs
                parse_chem_runs(raw)
                return ChemNode(raw)
            if name in GREEK:
                return RunNode(GREEK[name], normal=upright)
            if name in SYMBOLS:
                return RunNode(SYMBOLS[name], normal=upright)
            if name in UPRIGHT_FUNCS:
                return RunNode(name, normal=True)
            if name in SPACES:
                return RunNode(SPACES[name], normal=upright)
            if name in ("{", "}", "%"):
                return RunNode(name, normal=upright)
            raise ValueError(f"未対応の数式コマンドです: \\{name}")

        # Number literal (keep consecutive digits + decimal point together)
        if ch.isdigit():
            start = self.pos
            while self.pos < self.n and self.expr[self.pos].isdigit():
                self.pos += 1
            if (
                self.pos + 1 < self.n
                and self.expr[self.pos] == "."
                and self.expr[self.pos + 1].isdigit()
            ):
                self.pos += 1
                while self.pos < self.n and self.expr[self.pos].isdigit():
                    self.pos += 1
            return RunNode(self.expr[start : self.pos], normal=upright)

        # Single letter (math variable, or upright inside \mathrm)
        if ch.isalpha():
            self.pos += 1
            return RunNode(ch, normal=upright)

        # Minus sign -> Unicode mathematical minus
        if ch == "-":
            self.pos += 1
            return RunNode(MINUS, normal=upright)

        # Other punctuation / operators (+, =, /, *, !, <, >, |, ,, ;, :, ', °, etc.)
        self.pos += 1
        return RunNode(ch, normal=upright)


# ---------------------------------------------------------------------------
# OMML Emitter & Fallback Renderer
# ---------------------------------------------------------------------------


def _m_attr(el: ET.Element, name: str, val: str) -> None:
    el.set(f"{{{M}}}{name}", val)


def _emit_a_rpr(
    parent: ET.Element,
    *,
    sz: int | None,
    color: str | None,
    font: str,
    italic: bool = False,
) -> ET.Element:
    attrs: dict[str, object] = {"lang": "en-US"}
    if sz is not None:
        attrs["sz"] = sz
    if italic:
        attrs["i"] = 1
    rpr = add(parent, "a:rPr", **attrs)
    if color is not None:
        solid(rpr, color)
    add(rpr, "a:latin", typeface=font)
    add(rpr, "a:ea", typeface=font)
    return rpr


def _emit_ctrl_pr(
    parent_pr: ET.Element, *, sz: int | None, color: str | None, font: str
) -> None:
    ctrl = add(parent_pr, "m:ctrlPr")
    _emit_a_rpr(ctrl, sz=sz, color=color, font=font)


def _emit_math_run(
    parent: ET.Element,
    text: str,
    *,
    normal: bool,
    italic: bool,
    sz: int | None,
    color: str | None,
    font: str,
) -> None:
    if not text:
        return
    run = add(parent, "m:r")
    if italic:
        rpr = add(run, "m:rPr")
        sty = add(rpr, "m:sty")
        _m_attr(sty, "val", "i")
    elif normal:
        rpr = add(run, "m:rPr")
        add(rpr, "m:nor")
    _emit_a_rpr(run, sz=sz, color=color, font=font, italic=italic)
    t = add(run, "m:t")
    if text[0].isspace() or text[-1].isspace():
        t.set(XML_SPACE, "preserve")
    t.text = text


def _emit_chem_runs_omml(
    parent: ET.Element,
    expr: str,
    *,
    sz: int | None,
    color: str | None,
    font: str,
) -> None:
    runs = parse_chem_runs(expr)
    idx = 0
    total = len(runs)

    def emit_plain(text: str, italic: bool) -> None:
        _emit_math_run(
            parent, text, normal=not italic, italic=italic, sz=sz, color=color, font=font
        )

    while idx < total:
        cur = runs[idx]
        cur_text = str(cur["text"])
        cur_script = cur.get("script")
        cur_italic = bool(cur.get("italic", False))

        # Leading script without base (e.g. ^{13}C or ^{235}_{92}U)
        if cur_script in ("sub", "super"):
            sub_text: str | None = cur_text if cur_script == "sub" else None
            sup_text: str | None = cur_text if cur_script == "super" else None
            idx += 1
            if idx < total:
                nxt = runs[idx]
                nxt_script = nxt.get("script")
                if nxt_script == "sub" and sub_text is None:
                    sub_text = str(nxt["text"])
                    idx += 1
                elif nxt_script == "super" and sup_text is None:
                    sup_text = str(nxt["text"])
                    idx += 1
            _emit_chem_script_node(
                parent,
                base_text="",
                base_italic=False,
                sub_text=sub_text,
                sup_text=sup_text,
                sz=sz,
                color=color,
                font=font,
            )
            continue

        # Normal run possibly followed by sub and/or super
        sub_text = None
        sup_text = None
        look = idx + 1
        while look < total and runs[look].get("script") in ("sub", "super"):
            sc = runs[look].get("script")
            if sc == "sub" and sub_text is None:
                sub_text = str(runs[look]["text"])
                look += 1
            elif sc == "super" and sup_text is None:
                sup_text = str(runs[look]["text"])
                look += 1
            else:
                break

        if sub_text is None and sup_text is None:
            emit_plain(cur_text, cur_italic)
            idx += 1
            continue

        # Attach script to the final character of cur_text (keep prefix plain)
        if len(cur_text) > 1:
            emit_plain(cur_text[:-1], cur_italic)
            base_char = cur_text[-1]
        else:
            base_char = cur_text
        _emit_chem_script_node(
            parent,
            base_text=base_char,
            base_italic=cur_italic,
            sub_text=sub_text,
            sup_text=sup_text,
            sz=sz,
            color=color,
            font=font,
        )
        idx = look


def _emit_chem_script_node(
    parent: ET.Element,
    *,
    base_text: str,
    base_italic: bool,
    sub_text: str | None,
    sup_text: str | None,
    sz: int | None,
    color: str | None,
    font: str,
) -> None:
    if sub_text is not None and sup_text is not None:
        wrapper = add(parent, "m:sSubSup")
        pr = add(wrapper, "m:sSubSupPr")
        _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
        base_el = add(wrapper, "m:e")
        if base_text:
            _emit_math_run(
                base_el,
                base_text,
                normal=not base_italic,
                italic=base_italic,
                sz=sz,
                color=color,
                font=font,
            )
        sub_el = add(wrapper, "m:sub")
        _emit_math_run(
            sub_el, sub_text, normal=True, italic=False, sz=sz, color=color, font=font
        )
        sup_el = add(wrapper, "m:sup")
        _emit_math_run(
            sup_el, sup_text, normal=True, italic=False, sz=sz, color=color, font=font
        )
    elif sub_text is not None:
        wrapper = add(parent, "m:sSub")
        pr = add(wrapper, "m:sSubPr")
        _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
        base_el = add(wrapper, "m:e")
        if base_text:
            _emit_math_run(
                base_el,
                base_text,
                normal=not base_italic,
                italic=base_italic,
                sz=sz,
                color=color,
                font=font,
            )
        sub_el = add(wrapper, "m:sub")
        _emit_math_run(
            sub_el, sub_text, normal=True, italic=False, sz=sz, color=color, font=font
        )
    elif sup_text is not None:
        wrapper = add(parent, "m:sSup")
        pr = add(wrapper, "m:sSupPr")
        _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
        base_el = add(wrapper, "m:e")
        if base_text:
            _emit_math_run(
                base_el,
                base_text,
                normal=not base_italic,
                italic=base_italic,
                sz=sz,
                color=color,
                font=font,
            )
        sup_el = add(wrapper, "m:sup")
        _emit_math_run(
            sup_el, sup_text, normal=True, italic=False, sz=sz, color=color, font=font
        )


def _emit_node(
    parent: ET.Element,
    node: Node,
    *,
    sz: int | None,
    color: str | None,
    font: str,
    display: bool,
) -> None:
    if isinstance(node, RunNode):
        _emit_math_run(
            parent,
            node.text,
            normal=node.normal,
            italic=node.italic,
            sz=sz,
            color=color,
            font=font,
        )
        return
    if isinstance(node, SeqNode):
        # Coalesce adjacent RunNodes with identical styling for cleaner OMML.
        pending: RunNode | None = None
        for item in node.items:
            if isinstance(item, RunNode):
                if (
                    pending is not None
                    and pending.normal == item.normal
                    and pending.italic == item.italic
                ):
                    pending = RunNode(
                        pending.text + item.text,
                        normal=pending.normal,
                        italic=pending.italic,
                    )
                else:
                    if pending is not None:
                        _emit_node(
                            parent,
                            pending,
                            sz=sz,
                            color=color,
                            font=font,
                            display=display,
                        )
                    pending = item
            else:
                if pending is not None:
                    _emit_node(
                        parent,
                        pending,
                        sz=sz,
                        color=color,
                        font=font,
                        display=display,
                    )
                    pending = None
                _emit_node(parent, item, sz=sz, color=color, font=font, display=display)
        if pending is not None:
            _emit_node(parent, pending, sz=sz, color=color, font=font, display=display)
        return
    if isinstance(node, FracNode):
        f = add(parent, "m:f")
        fpr = add(f, "m:fPr")
        _emit_ctrl_pr(fpr, sz=sz, color=color, font=font)
        num = add(f, "m:num")
        _emit_node(num, node.num, sz=sz, color=color, font=font, display=display)
        den = add(f, "m:den")
        _emit_node(den, node.den, sz=sz, color=color, font=font, display=display)
        return
    if isinstance(node, RadNode):
        rad = add(parent, "m:rad")
        rpr = add(rad, "m:radPr")
        if node.deg is None:
            hide = add(rpr, "m:degHide")
            _m_attr(hide, "val", "1")
        _emit_ctrl_pr(rpr, sz=sz, color=color, font=font)
        deg = add(rad, "m:deg")
        if node.deg is not None:
            _emit_node(deg, node.deg, sz=sz, color=color, font=font, display=display)
        body = add(rad, "m:e")
        _emit_node(body, node.body, sz=sz, color=color, font=font, display=display)
        return
    if isinstance(node, ScriptNode):
        if node.sub is not None and node.sup is not None:
            el = add(parent, "m:sSubSup")
            pr = add(el, "m:sSubSupPr")
            _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
            _emit_node(
                add(el, "m:e"), node.base, sz=sz, color=color, font=font, display=display
            )
            _emit_node(
                add(el, "m:sub"), node.sub, sz=sz, color=color, font=font, display=display
            )
            _emit_node(
                add(el, "m:sup"), node.sup, sz=sz, color=color, font=font, display=display
            )
        elif node.sub is not None:
            el = add(parent, "m:sSub")
            pr = add(el, "m:sSubPr")
            _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
            _emit_node(
                add(el, "m:e"), node.base, sz=sz, color=color, font=font, display=display
            )
            _emit_node(
                add(el, "m:sub"), node.sub, sz=sz, color=color, font=font, display=display
            )
        else:
            assert node.sup is not None
            el = add(parent, "m:sSup")
            pr = add(el, "m:sSupPr")
            _emit_ctrl_pr(pr, sz=sz, color=color, font=font)
            _emit_node(
                add(el, "m:e"), node.base, sz=sz, color=color, font=font, display=display
            )
            _emit_node(
                add(el, "m:sup"), node.sup, sz=sz, color=color, font=font, display=display
            )
        return
    if isinstance(node, DelimNode):
        d = add(parent, "m:d")
        dpr = add(d, "m:dPr")
        beg = add(dpr, "m:begChr")
        _m_attr(beg, "val", node.beg)
        end = add(dpr, "m:endChr")
        _m_attr(end, "val", node.end)
        _emit_ctrl_pr(dpr, sz=sz, color=color, font=font)
        e = add(d, "m:e")
        _emit_node(e, node.body, sz=sz, color=color, font=font, display=display)
        return
    if isinstance(node, NaryNode):
        nary = add(parent, "m:nary")
        npr = add(nary, "m:naryPr")
        chr_el = add(npr, "m:chr")
        _m_attr(chr_el, "val", NARY_CHARS[node.op])
        lim = add(npr, "m:limLoc")
        _m_attr(
            lim,
            "val",
            "subSup" if (node.op == "int" or not display) else "undOvr",
        )
        if node.sub is None:
            _m_attr(add(npr, "m:subHide"), "val", "1")
        if node.sup is None:
            _m_attr(add(npr, "m:supHide"), "val", "1")
        _emit_ctrl_pr(npr, sz=sz, color=color, font=font)
        sub_el = add(nary, "m:sub")
        if node.sub is not None:
            _emit_node(
                sub_el, node.sub, sz=sz, color=color, font=font, display=display
            )
        sup_el = add(nary, "m:sup")
        if node.sup is not None:
            _emit_node(
                sup_el, node.sup, sz=sz, color=color, font=font, display=display
            )
        body_el = add(nary, "m:e")
        _emit_node(
            body_el, node.body, sz=sz, color=color, font=font, display=display
        )
        return
    if isinstance(node, ChemNode):
        _emit_chem_runs_omml(parent, node.expr, sz=sz, color=color, font=font)
        return


def _fallback_text(node: Node) -> str:
    if isinstance(node, RunNode):
        return node.text
    if isinstance(node, SeqNode):
        return "".join(_fallback_text(item) for item in node.items)
    if isinstance(node, FracNode):
        return f"({_fallback_text(node.num)})/({_fallback_text(node.den)})"
    if isinstance(node, RadNode):
        inner = _fallback_text(node.body)
        if node.deg is None:
            return f"\u221a({inner})"
        return f"{_fallback_text(node.deg)}\u221a({inner})"
    if isinstance(node, ScriptNode):
        out = _fallback_text(node.base)
        if node.sub is not None:
            out += f"_({_fallback_text(node.sub)})"
        if node.sup is not None:
            out += f"^({_fallback_text(node.sup)})"
        return out
    if isinstance(node, DelimNode):
        return f"{node.beg}{_fallback_text(node.body)}{node.end}"
    if isinstance(node, NaryNode):
        out = NARY_CHARS[node.op]
        if node.sub is not None:
            out += f"_({_fallback_text(node.sub)})"
        if node.sup is not None:
            out += f"^({_fallback_text(node.sup)})"
        body_txt = _fallback_text(node.body)
        if body_txt:
            out += " " + body_txt
        return out
    if isinstance(node, ChemNode):
        return "".join(str(r["text"]) for r in parse_chem_runs(node.expr))
    return ""


def _validate_font_pt(font_pt: float | None) -> int | None:
    if font_pt is None:
        return None
    if (
        type(font_pt) not in (int, float)
        or not math.isfinite(font_pt)
        or not (1 <= font_pt <= 4000)
    ):
        raise ValueError(f"font_pt は1〜4000の数値で指定してください: {font_pt!r}")
    return round(font_pt * 100)


def _validate_color(color: str | None) -> str | None:
    if color is None:
        return None
    if not isinstance(color, str) or not _COLOR_RE.fullmatch(color):
        raise ValueError(f"不正な色 {color!r}")
    return color


def _require(cond: bool, message: str) -> None:
    if not cond:
        raise ValueError(message)


def math_to_omml(
    expr: str,
    *,
    font_pt: float | None = None,
    color: str | None = None,
    font: str = "Cambria Math",
    display: bool = True,
) -> ET.Element:
    """Convert a LaTeX-like math expression into an ``<mc:AlternateContent>`` element.

    - ``<mc:Choice Requires="a14"><a14:m>...`` contains ``<m:oMathPara><m:oMath>``
      when ``display=True`` and inline ``<m:oMath>`` when ``display=False``.
    - ``<mc:Fallback><a:r>...</a:r></mc:Fallback>`` provides a readable plain-text
      representation for readers that do not support Office Math.
    """
    _require(
        isinstance(expr, str) and bool(expr.strip()) and not _CTRL_XML_RE.search(expr),
        "数式が空または不正な文字列です",
    )
    _require(
        isinstance(font, str) and bool(font.strip()) and not _CTRL_XML_RE.search(font),
        "有効なフォント名を指定してください",
    )
    _require(isinstance(display, bool), "display は true または false")
    sz = _validate_font_pt(font_pt)
    checked_color = _validate_color(color)

    ast = _Parser(expr).parse()

    alt = ET.Element(f"{{{MC}}}AlternateContent")
    choice = ET.SubElement(alt, f"{{{MC}}}Choice", Requires="a14")
    a14_m = ET.SubElement(choice, f"{{{A14}}}m")
    if display:
        para = ET.SubElement(a14_m, f"{{{M}}}oMathPara")
        omath = ET.SubElement(para, f"{{{M}}}oMath")
    else:
        omath = ET.SubElement(a14_m, f"{{{M}}}oMath")

    _emit_node(omath, ast, sz=sz, color=checked_color, font=font, display=display)

    fallback = ET.SubElement(alt, f"{{{MC}}}Fallback")
    fb_run = ET.SubElement(fallback, f"{{{A}}}r")
    _emit_a_rpr(fb_run, sz=sz, color=checked_color, font=font)
    fb_t = ET.SubElement(fb_run, f"{{{A}}}t")
    fb_t.text = _fallback_text(ast)
    return alt
