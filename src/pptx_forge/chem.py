"""Lightweight chemical formula and reaction parser (standard library only).

Converts shorthand chemical notation (formulas, ions, hydrates, isotopes,
reaction equations, stereochemical prefixes, and scientific units) into
DrawingML-compatible run dictionaries consumable by ``drawing.py`` and
future ``chart.py`` axis title formatting.
"""

from __future__ import annotations

import re

MINUS = "\u2212"
DEGREE = "\u00b0"
MIDDOT = "\u00b7"
DAGGER = "\u2021"

_ARROWS: tuple[tuple[str, str], ...] = (
    ("<=>", "\u21cc"),
    ("<->", "\u21cc"),
    ("->", "\u2192"),
    ("<-", "\u2190"),
)

_CMD_SYMBOLS: dict[str, str] = {
    "cdot": MIDDOT,
    "ddagger": DAGGER,
    "circ": DEGREE,
    "degree": DEGREE,
    "Delta": "\u0394",
    "pm": "\u00b1",
    "times": "\u00d7",
}

_CMD_ARROWS: dict[str, str] = {
    "rightleftharpoons": "\u21cc",
    "rightarrow": "\u2192",
    "to": "\u2192",
    "leftarrow": "\u2190",
}

_ITALIC_PREFIX_RE = re.compile(
    r"(cis|trans|sec|tert|[ompn])-(?=\S)"
)
_STATE_RE = re.compile(r"\((?:aq|s|l|g)\)")
_ELEMENT_RE = re.compile(r"[A-Z][a-z]?")
_DIGITS_RE = re.compile(r"\d+")
_CHARGE_SUPER_RE = re.compile(r"(?:[+-]\d+|\d+[+-]|\d+|[+-])")
_CMD_RE = re.compile(r"\\([A-Za-z]+)")


def _check_balanced_braces(expr: str) -> None:
    depth = 0
    for ch in expr:
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth < 0:
                raise ValueError(f"化学式の波括弧が対応していません: {expr!r}")
    if depth != 0:
        raise ValueError(f"化学式の波括弧が閉じていません: {expr!r}")


def _read_braced(expr: str, pos: int) -> tuple[str, int]:
    """Read balanced ``{...}`` starting at ``pos`` (where ``expr[pos] == '{'``)."""
    depth = 0
    start = pos + 1
    i = pos
    while i < len(expr):
        ch = expr[i]
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                content = expr[start:i]
                if not content:
                    raise ValueError(f"空の波括弧は指定できません: {expr!r}")
                return content, i + 1
        i += 1
    raise ValueError(f"化学式の波括弧が閉じていません: {expr!r}")


def _expand_script_text(text: str, *, is_super: bool) -> str:
    def _sub_cmd(match: re.Match[str]) -> str:
        name = match.group(1)
        if name in _CMD_SYMBOLS:
            return _CMD_SYMBOLS[name]
        return match.group(0)

    expanded = _CMD_RE.sub(_sub_cmd, text)
    if is_super:
        expanded = expanded.replace("-", MINUS)
    return expanded


def _is_charge_boundary(expr: str, pos: int) -> bool:
    """Return True if ``pos`` ends a chemical species (so preceding +/- is a charge)."""
    if pos >= len(expr):
        return True
    ch = expr[pos]
    if ch.isspace() or ch in ",;)]}":
        return True
    for arrow, _ in _ARROWS:
        if expr.startswith(arrow, pos):
            return True
    if ch == "\\" and _CMD_RE.match(expr, pos):
        cmd = _CMD_RE.match(expr, pos)
        if cmd and cmd.group(1) in _CMD_ARROWS:
            return True
    return bool(ch == "(" and _STATE_RE.match(expr, pos))


def _merge_runs(raw_runs: list[tuple[str, str | None, bool]]) -> list[dict[str, object]]:
    merged: list[dict[str, object]] = []
    for text, script, italic in raw_runs:
        if not text:
            continue
        if (
            merged
            and merged[-1].get("script") == script
            and bool(merged[-1].get("italic", False)) == italic
        ):
            merged[-1]["text"] = str(merged[-1]["text"]) + text
        else:
            item: dict[str, object] = {"text": text}
            if script is not None:
                item["script"] = script
            if italic:
                item["italic"] = True
            merged.append(item)
    return merged


def parse_chem_runs(expr: str) -> list[dict[str, object]]:
    """Parse chemical shorthand into DrawingML-compatible run dictionaries.

    Each returned dictionary has ``"text"`` and optional ``"script"``
    (``"sub"`` or ``"super"``) and ``"italic"`` (``True``).
    """
    if not isinstance(expr, str) or not expr.strip():
        raise ValueError("化学式が空です")
    _check_balanced_braces(expr)

    raw: list[tuple[str, str | None, bool]] = []
    n = len(expr)
    i = 0

    # Species-level context for distinguishing stoichiometric coefficients,
    # subscripts, and monatomic vs polyatomic ion charges.
    at_species_start = True
    can_subscript = False
    after_bracket = False
    elements_in_species = 0
    last_was_electron = False

    def emit(text: str, script: str | None = None, italic: bool = False) -> None:
        raw.append((text, script, italic))

    def reset_species() -> None:
        nonlocal at_species_start, can_subscript, after_bracket
        nonlocal elements_in_species, last_was_electron
        at_species_start = True
        can_subscript = False
        after_bracket = False
        elements_in_species = 0
        last_was_electron = False

    def emit_arrow(symbol: str, next_pos: int) -> None:
        # Ensure single space before (if non-empty and no trailing space)
        # and single space after (if non-empty and next char is not space).
        has_prev = bool(raw)
        ends_space = has_prev and raw[-1][0].endswith(" ")
        has_next = next_pos < n
        starts_space = has_next and expr[next_pos] == " "
        prefix = "" if (not has_prev or ends_space) else " "
        suffix = "" if (not has_next or starts_space) else " "
        emit(prefix + symbol + suffix)
        reset_species()

    while i < n:
        ch = expr[i]

        # 1. Whitespace / newline
        if ch.isspace():
            emit(ch)
            reset_species()
            i += 1
            continue

        # 2. ASCII reaction arrows: <=>, <->, ->, <-
        matched_arrow = False
        for token, sym in _ARROWS:
            if expr.startswith(token, i):
                i += len(token)
                emit_arrow(sym, i)
                matched_arrow = True
                break
        if matched_arrow:
            continue

        # 3. Explicit superscript: ^
        if ch == "^":
            i += 1
            if i >= n:
                raise ValueError(f"上付き指定 '^' の後が空です: {expr!r}")
            if expr[i] == "{":
                content, i = _read_braced(expr, i)
                if content.strip() in (r"\circ", r"\degree"):
                    emit(DEGREE)
                else:
                    emit(_expand_script_text(content, is_super=True), script="super")
            elif expr[i] == "\\":
                cmd = _CMD_RE.match(expr, i)
                if not cmd:
                    raise ValueError(f"不正な上付きコマンドです: {expr!r}")
                name = cmd.group(1)
                i = cmd.end()
                if name in ("circ", "degree"):
                    emit(DEGREE)
                elif name in _CMD_SYMBOLS:
                    emit(_CMD_SYMBOLS[name], script="super")
                else:
                    emit("\\" + name, script="super")
            else:
                m_sup = _CHARGE_SUPER_RE.match(expr, i)
                if m_sup:
                    token = m_sup.group(0).replace("-", MINUS)
                    emit(token, script="super")
                    i = m_sup.end()
                elif not expr[i].isspace() and expr[i] != "}":
                    emit(expr[i].replace("-", MINUS), script="super")
                    i += 1
                else:
                    raise ValueError(f"上付き指定 '^' の対象が不正です: {expr!r}")
            can_subscript = False
            after_bracket = False
            last_was_electron = False
            continue

        # 4. Explicit subscript: _
        if ch == "_":
            i += 1
            if i >= n:
                raise ValueError(f"下付き指定 '_' の後が空です: {expr!r}")
            if expr[i] == "{":
                content, i = _read_braced(expr, i)
                emit(_expand_script_text(content, is_super=False), script="sub")
            elif expr[i] == "\\":
                cmd = _CMD_RE.match(expr, i)
                if not cmd:
                    raise ValueError(f"不正な下付きコマンドです: {expr!r}")
                name = cmd.group(1)
                i = cmd.end()
                emit(_CMD_SYMBOLS.get(name, "\\" + name), script="sub")
            else:
                m_dig = _DIGITS_RE.match(expr, i)
                if m_dig:
                    emit(m_dig.group(0), script="sub")
                    i = m_dig.end()
                elif not expr[i].isspace() and expr[i] != "}":
                    emit(expr[i], script="sub")
                    i += 1
                else:
                    raise ValueError(f"下付き指定 '_' の対象が不正です: {expr!r}")
            can_subscript = False
            after_bracket = False
            last_was_electron = False
            continue

        # 5. Stray braces outside ^ / _
        if ch in "{}":
            raise ValueError(f"単独の波括弧は使用できません: {expr!r}")

        # 6. Backslash commands (\cdot, \ddagger, \to, etc.)
        if ch == "\\":
            cmd = _CMD_RE.match(expr, i)
            if cmd:
                name = cmd.group(1)
                i = cmd.end()
                if name in _CMD_ARROWS:
                    emit_arrow(_CMD_ARROWS[name], i)
                    continue
                if name in _CMD_SYMBOLS:
                    sym = _CMD_SYMBOLS[name]
                    emit(sym)
                    if sym == MIDDOT:
                        reset_species()
                    else:
                        at_species_start = False
                        can_subscript = False
                        after_bracket = False
                        last_was_electron = False
                    continue
                emit("\\" + name)
                at_species_start = False
                can_subscript = False
                after_bracket = False
                last_was_electron = False
                continue
            emit(ch)
            i += 1
            continue

        # 7. Stereochemical / positional isomer prefixes at species start
        if at_species_start:
            m_iso = _ITALIC_PREFIX_RE.match(expr, i)
            if m_iso:
                prefix_word = m_iso.group(1)
                emit(prefix_word, italic=True)
                emit("-")
                i = m_iso.end()
                reset_species()
                continue

        # 8. Hydration / multiplication dots, separators, and standalone '+'
        if ch in (MIDDOT, ".", ",", ";", "/", "="):
            emit(ch)
            reset_species()
            i += 1
            continue

        # 9. Opening brackets
        if ch in "([":
            emit(ch)
            reset_species()
            i += 1
            continue

        # 10. Closing brackets
        if ch in ")]":
            emit(ch)
            at_species_start = False
            can_subscript = True
            after_bracket = True
            last_was_electron = False
            i += 1
            continue

        # 11. Trailing charge sign (+/-) without preceding digits (e.g. OH-, H+, e-, [Co(en)2Cl2]+)
        if ch in "+-":
            if (
                not at_species_start
                and (can_subscript or last_was_electron or elements_in_species > 0)
                and _is_charge_boundary(expr, i + 1)
            ):
                emit(MINUS if ch == "-" else "+", script="super")
                reset_species()
                i += 1
                continue
            # Otherwise reaction '+' or bond/locant hyphen '-'
            emit(ch)
            reset_species()
            i += 1
            continue

        # 12. Digits: stoichiometric coefficient vs subscript vs charge
        if ch.isdigit():
            m_dig = _DIGITS_RE.match(expr, i)
            assert m_dig is not None
            digits = m_dig.group(0)
            end = m_dig.end()
            if at_species_start:
                # Leading stoichiometric coefficient (e.g. 2H2, 5H2O, 10^{-3}, 6e-)
                emit(digits)
                i = end
                # Still at species start for the following formula/electron
                continue
            if can_subscript:
                # Check if digits are followed immediately by a trailing charge sign
                if (
                    end < n
                    and expr[end] in "+-"
                    and _is_charge_boundary(expr, end + 1)
                ):
                    sign = MINUS if expr[end] == "-" else "+"
                    if after_bracket or elements_in_species == 1:
                        # Monatomic ion (Fe3+, Ca2+) or bracketed complex ([Fe(CN)6]4-)
                        emit(digits + sign, script="super")
                    else:
                        # Polyatomic ion (NH4+, MnO4-, NO3-)
                        emit(digits, script="sub")
                        emit(sign, script="super")
                    reset_species()
                    i = end + 1
                    continue
                emit(digits, script="sub")
                can_subscript = False
                after_bracket = False
                last_was_electron = False
                i = end
                continue
            # Ordinary number not after an element/closing bracket
            emit(digits)
            i = end
            continue

        # 13. Electron shorthand: 'e-' (standalone or after stoichiometric coeff like '6e-')
        if (
            ch == "e"
            and at_species_start
            and i + 1 < n
            and expr[i + 1] == "-"
            and _is_charge_boundary(expr, i + 2)
        ):
            emit("e")
            emit(MINUS, script="super")
            reset_species()
            i += 2
            continue

        # 14. Chemical element symbol: [A-Z][a-z]?
        if "A" <= ch <= "Z":
            m_el = _ELEMENT_RE.match(expr, i)
            assert m_el is not None
            elem = m_el.group(0)
            emit(elem)
            at_species_start = False
            can_subscript = True
            after_bracket = False
            elements_in_species += 1
            last_was_electron = False
            i = m_el.end()
            continue

        # 15. Lowercase letters or other Unicode characters (e.g. Δ, mol, butene, °)
        emit(ch)
        at_species_start = False
        can_subscript = False
        after_bracket = False
        last_was_electron = False
        i += 1

    merged = _merge_runs(raw)
    if not merged:
        raise ValueError("化学式が空です")
    return merged
