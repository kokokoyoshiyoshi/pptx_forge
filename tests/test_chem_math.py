"""Tests for chemical formula shorthand (chem.py), native OMML (omml.py),
and drawing.py integration (shapes, paragraphs, inline runs, tables, reverse, LibreOffice).
"""

import shutil
import subprocess
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build, reverse, validate
from pptx_forge.chem import parse_chem_runs
from pptx_forge.omml import GREEK, SYMBOLS, math_to_omml
from pptx_forge.package import A14, MC, NS, A, M


def _build_slide(spec: dict, tmp_path: Path, name: str = "deck.pptx") -> ET.Element:
    out = tmp_path / name
    build(spec, out)
    with ZipFile(out) as zf:
        return ET.fromstring(zf.read("ppt/slides/slide1.xml"))


# ---------------------------------------------------------------------------
# 1. chem.py unit tests
# ---------------------------------------------------------------------------


def test_chem_formulas_and_brackets():
    assert parse_chem_runs("H2SO4") == [
        {"text": "H"},
        {"text": "2", "script": "sub"},
        {"text": "SO"},
        {"text": "4", "script": "sub"},
    ]
    assert parse_chem_runs("Ca(OH)2") == [
        {"text": "Ca(OH)"},
        {"text": "2", "script": "sub"},
    ]
    assert parse_chem_runs("[Fe(CN)6]4-") == [
        {"text": "[Fe(CN)"},
        {"text": "6", "script": "sub"},
        {"text": "]"},
        {"text": "4\u2212", "script": "super"},
    ]
    assert parse_chem_runs("C6H12O6") == [
        {"text": "C"},
        {"text": "6", "script": "sub"},
        {"text": "H"},
        {"text": "12", "script": "sub"},
        {"text": "O"},
        {"text": "6", "script": "sub"},
    ]


def test_chem_stoichiometry_and_hydrates():
    assert parse_chem_runs("2H2 + O2 -> 2H2O") == [
        {"text": "2H"},
        {"text": "2", "script": "sub"},
        {"text": " + O"},
        {"text": "2", "script": "sub"},
        {"text": " \u2192 2H"},
        {"text": "2", "script": "sub"},
        {"text": "O"},
    ]
    assert parse_chem_runs("CuSO4\u00b75H2O") == [
        {"text": "CuSO"},
        {"text": "4", "script": "sub"},
        {"text": "\u00b75H"},
        {"text": "2", "script": "sub"},
        {"text": "O"},
    ]
    assert parse_chem_runs("CuSO4.5H2O") == [
        {"text": "CuSO"},
        {"text": "4", "script": "sub"},
        {"text": ".5H"},
        {"text": "2", "script": "sub"},
        {"text": "O"},
    ]
    assert parse_chem_runs(r"CuSO4\cdot5H2O") == [
        {"text": "CuSO"},
        {"text": "4", "script": "sub"},
        {"text": "\u00b75H"},
        {"text": "2", "script": "sub"},
        {"text": "O"},
    ]


def test_chem_ions_charges_isotopes_and_units():
    assert parse_chem_runs("Fe3+") == [
        {"text": "Fe"},
        {"text": "3+", "script": "super"},
    ]
    assert parse_chem_runs("Ca2+") == [
        {"text": "Ca"},
        {"text": "2+", "script": "super"},
    ]
    assert parse_chem_runs("SO4^2-") == [
        {"text": "SO"},
        {"text": "4", "script": "sub"},
        {"text": "2\u2212", "script": "super"},
    ]
    assert parse_chem_runs("Ca^{2+}") == [
        {"text": "Ca"},
        {"text": "2+", "script": "super"},
    ]
    assert parse_chem_runs("OH-") == [
        {"text": "OH"},
        {"text": "\u2212", "script": "super"},
    ]
    assert parse_chem_runs("NH4+") == [
        {"text": "NH"},
        {"text": "4", "script": "sub"},
        {"text": "+", "script": "super"},
    ]
    assert parse_chem_runs("e-") == [
        {"text": "e"},
        {"text": "\u2212", "script": "super"},
    ]
    assert parse_chem_runs("6e-") == [
        {"text": "6e"},
        {"text": "\u2212", "script": "super"},
    ]
    assert parse_chem_runs("Fe3+(aq)") == [
        {"text": "Fe"},
        {"text": "3+", "script": "super"},
        {"text": "(aq)"},
    ]
    assert parse_chem_runs("^{13}C") == [
        {"text": "13", "script": "super"},
        {"text": "C"},
    ]
    assert parse_chem_runs("10^{-3} mol\u00b7L^{-1}") == [
        {"text": "10"},
        {"text": "\u22123", "script": "super"},
        {"text": " mol\u00b7L"},
        {"text": "\u22121", "script": "super"},
    ]
    assert parse_chem_runs("k_B T") == [
        {"text": "k"},
        {"text": "B", "script": "sub"},
        {"text": " T"},
    ]
    assert parse_chem_runs("\u0394H\u00b0") == [{"text": "\u0394H\u00b0"}]
    assert parse_chem_runs(r"\Delta H^\circ") == [{"text": "\u0394 H\u00b0"}]
    assert parse_chem_runs(r"ΔG^\ddagger") == [
        {"text": "\u0394G"},
        {"text": "\u2021", "script": "super"},
    ]


def test_chem_arrows_and_no_double_spaces():
    for expr, expected in [
        ("A -> B", "A \u2192 B"),
        ("A->B", "A \u2192 B"),
        ("A ->B", "A \u2192 B"),
        ("A-> B", "A \u2192 B"),
        ("A <=> B", "A \u21cc B"),
        ("A<->B", "A \u21cc B"),
        ("A <- B", "A \u2190 B"),
    ]:
        runs = parse_chem_runs(expr)
        joined = "".join(str(r["text"]) for r in runs)
        assert joined == expected
        assert "  " not in joined


@pytest.mark.parametrize(
    "prefix",
    ["cis", "trans", "o", "m", "p", "n", "sec", "tert"],
)
def test_chem_italic_isomer_prefixes(prefix: str):
    runs = parse_chem_runs(f"{prefix}-2-butene")
    assert runs[0] == {"text": prefix, "italic": True}
    assert runs[1] == {"text": "-2-butene"}


def test_chem_italic_prefix_with_formula():
    runs = parse_chem_runs("trans-Pt(NH3)2Cl2")
    assert runs == [
        {"text": "trans", "italic": True},
        {"text": "-Pt(NH"},
        {"text": "3", "script": "sub"},
        {"text": ")"},
        {"text": "2", "script": "sub"},
        {"text": "Cl"},
        {"text": "2", "script": "sub"},
    ]


@pytest.mark.parametrize(
    "bad",
    [
        "",
        "   ",
        "Ca^{2+",
        "Ca^2+}",
        "H_{2",
        "H2}",
        "H^",
        "k_",
        "Ca^{}",
        "H_{}",
    ],
)
def test_chem_invalid_raises(bad: str):
    with pytest.raises(ValueError):
        parse_chem_runs(bad)


# ---------------------------------------------------------------------------
# 2. omml.py unit tests
# ---------------------------------------------------------------------------


def test_omml_display_vs_inline_structure():
    disp = math_to_omml("E = mc^2", font_pt=20, color="15599C", display=True)
    assert disp.tag == f"{{{MC}}}AlternateContent"
    choice = disp.find("mc:Choice", NS)
    assert choice is not None and choice.get("Requires") == "a14"
    a14_m = choice.find("a14:m", NS)
    assert a14_m is not None and a14_m.tag == f"{{{A14}}}m"
    assert a14_m.find("m:oMathPara/m:oMath", NS) is not None
    assert choice.find(".//m:sSup", NS) is not None
    # Font and style properties
    rpr = choice.find(".//m:r/a:rPr", NS)
    assert rpr is not None and rpr.get("sz") == "2000"
    assert rpr.find("a:solidFill/a:srgbClr[@val='15599C']", NS) is not None
    assert rpr.find("a:latin[@typeface='Cambria Math']", NS) is not None
    assert rpr.find("a:ea[@typeface='Cambria Math']", NS) is not None
    # Fallback
    fb = disp.find("mc:Fallback/a:r/a:t", NS)
    assert fb is not None and fb.text and "E" in fb.text and "c" in fb.text

    inl = math_to_omml("x^2", font_pt=14, color="theme:accent1", display=False)
    assert inl.find("mc:Choice/a14:m/m:oMathPara", NS) is None
    assert inl.find("mc:Choice/a14:m/m:oMath/m:sSup", NS) is not None
    assert inl.find(".//a:schemeClr[@val='accent1']", NS) is not None


def test_omml_fraction_and_radicals():
    el = math_to_omml(r"\frac{-b \pm \sqrt{b^2 - 4ac}}{2a}")
    frac = el.find(".//m:f", NS)
    assert frac is not None
    assert frac.find("m:num", NS) is not None
    assert frac.find("m:den", NS) is not None
    rad = frac.find("m:num//m:rad", NS)
    assert rad is not None
    deg_hide = rad.find("m:radPr/m:degHide", NS)
    assert deg_hide is not None and deg_hide.get(f"{{{M}}}val") == "1"
    assert rad.find("m:deg", NS) is not None

    # n-th root
    nth = math_to_omml(r"\sqrt[3]{x + y}")
    rad_n = nth.find(".//m:rad", NS)
    assert rad_n is not None
    assert rad_n.find("m:radPr/m:degHide", NS) is None
    assert rad_n.findtext("m:deg//m:t", "", NS) == "3"
    assert "".join(t.text or "" for t in rad_n.findall("m:e//m:t", NS)) == "x+y"


def test_omml_scripts_sub_sup_subsup():
    sub = math_to_omml("a_{i}")
    assert sub.find(".//m:sSub", NS) is not None

    sup = math_to_omml("a^{n}")
    assert sup.find(".//m:sSup", NS) is not None

    both1 = math_to_omml("a_{b}^{c}")
    ss1 = both1.find(".//m:sSubSup", NS)
    assert ss1 is not None
    assert ss1.findtext("m:e//m:t", "", NS) == "a"
    assert ss1.findtext("m:sub//m:t", "", NS) == "b"
    assert ss1.findtext("m:sup//m:t", "", NS) == "c"

    both2 = math_to_omml("a^{c}_{b}")
    ss2 = both2.find(".//m:sSubSup", NS)
    assert ss2 is not None
    assert ss2.findtext("m:sub//m:t", "", NS) == "b"
    assert ss2.findtext("m:sup//m:t", "", NS) == "c"


@pytest.mark.parametrize(
    ("expr", "beg", "end"),
    [
        (r"\left(\frac{a}{b}\right)", "(", ")"),
        (r"\left[x + 1\right]", "[", "]"),
        (r"\left\{a, b\right\}", "{", "}"),
        (r"\left|x\right|", "|", "|"),
    ],
)
def test_omml_delimiters(expr: str, beg: str, end: str):
    el = math_to_omml(expr)
    d = el.find(".//m:d", NS)
    assert d is not None
    beg_el = d.find("m:dPr/m:begChr", NS)
    end_el = d.find("m:dPr/m:endChr", NS)
    assert beg_el is not None and beg_el.get(f"{{{M}}}val") == beg
    assert end_el is not None and end_el.get(f"{{{M}}}val") == end


def test_omml_nary_operators():
    for cmd, expected_chr, expr in [
        ("sum", "\u2211", r"\sum_{i=1}^{n} x_i"),
        ("int", "\u222b", r"\int_0^\infty e^{-x} dx"),
        ("prod", "\u220f", r"\prod_{k=1}^{n} k"),
    ]:
        el = math_to_omml(expr)
        nary = el.find(".//m:nary", NS)
        assert nary is not None, cmd
        chr_el = nary.find("m:naryPr/m:chr", NS)
        assert chr_el is not None and chr_el.get(f"{{{M}}}val") == expected_chr
        assert nary.find("m:naryPr/m:subHide", NS) is None
        assert nary.find("m:naryPr/m:supHide", NS) is None
        assert nary.find("m:sub", NS) is not None
        assert nary.find("m:sup", NS) is not None
        assert len(nary.findall("m:e//*", NS)) > 0

    # Without limits -> subHide and supHide set
    nolim = math_to_omml(r"\sum x_i")
    nary = nolim.find(".//m:nary", NS)
    assert nary is not None
    sub_h = nary.find("m:naryPr/m:subHide", NS)
    sup_h = nary.find("m:naryPr/m:supHide", NS)
    assert sub_h is not None and sub_h.get(f"{{{M}}}val") == "1"
    assert sup_h is not None and sup_h.get(f"{{{M}}}val") == "1"


def test_omml_greek_and_symbols():
    for name, expected in list(GREEK.items()) + list(SYMBOLS.items()):
        el = math_to_omml("\\" + name)
        texts = [t.text for t in el.findall(".//m:t", NS)]
        assert expected in texts, name


def test_omml_text_mathrm_and_ce():
    el = math_to_omml(r"\text{Yield} = \mathrm{mol} \cdot \ce{2H2 + O2 -> 2H2O}")
    # Upright runs carry <m:rPr><m:nor/></m:rPr>
    upright_texts = [
        run.findtext("m:t", "", NS)
        for run in el.findall(".//m:r", NS)
        if run.find("m:rPr/m:nor", NS) is not None
    ]
    assert "Yield" in upright_texts
    assert "mol" in upright_texts
    # \ce expanded subscripts into m:sSub
    assert len(el.findall(".//m:sSub", NS)) == 3
    all_text = "".join(t.text or "" for t in el.findall(".//m:t", NS))
    assert "\u2192" in all_text

    # \ce with ion sub+sup (NH4+) and isotope (^{13}C) and italic prefix
    ion = math_to_omml(r"\ce{NH4+} + \ce{^{13}C} + \ce{cis-2-butene}")
    assert ion.find(".//m:sSubSup", NS) is not None
    assert ion.find(".//m:sSup", NS) is not None
    italic_runs = [
        run.findtext("m:t", "", NS)
        for run in ion.findall(".//m:r", NS)
        if run.find("m:rPr/m:sty", NS) is not None
    ]
    assert "cis" in italic_runs


@pytest.mark.parametrize(
    "bad",
    [
        "",
        "   ",
        "{a + b",
        "a + b}",
        "(a + b",
        "[a + b",
        r"\left(a + b",
        r"a + b\right)",
        r"\frac{a}",
        r"\frac{}{b}",
        r"\sqrt",
        r"\sqrt[]{x}",
        r"\sqrt[3]",
        r"\unknowncmd{x}",
        "a^",
        "a_",
        "^2",
        "a^2^3",
        "a_1_2",
        r"\ce{}",
        r"\text{}",
        r"\mathrm{}",
    ],
)
def test_omml_invalid_raises(bad: str):
    with pytest.raises(ValueError):
        math_to_omml(bad)


def test_omml_invalid_options_raise():
    with pytest.raises(ValueError):
        math_to_omml("x", font_pt=0)
    with pytest.raises(ValueError):
        math_to_omml("x", color="notacolor")


# ---------------------------------------------------------------------------
# 3. drawing.py integration tests
# ---------------------------------------------------------------------------


def test_shape_chem_math_italic_and_noautofit(tmp_path: Path):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {
                        "id": "chem_box",
                        "type": "textbox",
                        "box": [20, 20, 140, 30],
                        "chem": "2H2 + O2 -> 2H2O\ntrans-Pt(NH3)2Cl2",
                        "font_pt": 18,
                    },
                    {
                        "id": "math_box",
                        "type": "rect",
                        "box": [20, 60, 140, 40],
                        "math": r"\Delta G^\circ = \Delta H^\circ - T\Delta S^\circ",
                        "font_pt": 20,
                        "color": "15599C",
                    },
                    {
                        "id": "italic_box",
                        "type": "textbox",
                        "box": [170, 20, 120, 25],
                        "text": "italic sample",
                        "italic": True,
                    },
                ]
            }
        ],
    }
    slide = _build_slide(spec, tmp_path)
    shapes = slide.findall("p:cSld/p:spTree/p:sp", NS)
    assert len(shapes) == 3

    # Every shape keeps a:noAutofit
    for sp in shapes:
        assert sp.find(".//a:bodyPr/a:noAutofit", NS) is not None

    # chem_box: 2 paragraphs, subscripts, italic prefix on second paragraph
    chem_paras = shapes[0].findall("p:txBody/a:p", NS)
    assert len(chem_paras) == 2
    sub_runs = [
        r.findtext("a:t", "", NS)
        for r in chem_paras[0].findall("a:r", NS)
        if r.find("a:rPr[@baseline='-25000']", NS) is not None
    ]
    assert sub_runs == ["2", "2", "2"]
    italic_runs = [
        r.findtext("a:t", "", NS)
        for r in chem_paras[1].findall("a:r", NS)
        if r.find("a:rPr[@i='1']", NS) is not None
    ]
    assert italic_runs == ["trans"]

    # math_box: display OMML with Cambria Math and color
    math_alt = shapes[1].find("p:txBody/a:p/mc:AlternateContent", NS)
    assert math_alt is not None
    assert math_alt.find("mc:Choice/a14:m/m:oMathPara/m:oMath", NS) is not None
    assert (
        math_alt.find(".//m:r/a:rPr/a:latin[@typeface='Cambria Math']", NS) is not None
    )
    assert math_alt.find(".//m:r/a:rPr[@sz='2000']", NS) is not None

    # italic_box: a:rPr i="1"
    it_rpr = shapes[2].find(".//a:rPr", NS)
    assert it_rpr is not None and it_rpr.get("i") == "1"


def test_paragraphs_and_inline_mixed_runs(tmp_path: Path):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {
                        "id": "mixed",
                        "type": "textbox",
                        "box": [20, 20, 280, 120],
                        "align": "left",
                        "valign": "top",
                        "paragraphs": [
                            {"chem": "Fe3+ + 3OH- -> Fe(OH)3", "bullet": True},
                            {"math": r"k = A \exp\left(-\frac{E_a}{RT}\right)"},
                            {
                                "runs": [
                                    {"text": "反応 ", "bold": True},
                                    {"chem": "H2SO4"},
                                    {"text": " の平衡定数は "},
                                    {"math": r"K_a = \frac{[\ce{H+}][\ce{A-}]}{[\ce{HA}]}"},
                                    {"text": " で表される。", "italic": True},
                                ]
                            },
                        ],
                    }
                ]
            }
        ],
    }
    slide = _build_slide(spec, tmp_path)
    paras = slide.findall(".//p:txBody/a:p", NS)
    assert len(paras) == 3

    # Paragraph 1: chem with bullet
    assert paras[0].find("a:pPr/a:buChar", NS) is not None
    sup_texts = [
        r.findtext("a:t", "", NS)
        for r in paras[0].findall("a:r", NS)
        if r.find("a:rPr[@baseline='30000']", NS) is not None
    ]
    assert sup_texts == ["3+", "\u2212"]

    # Paragraph 2: display math
    assert paras[1].find("mc:AlternateContent/mc:Choice/a14:m/m:oMathPara/m:oMath", NS) is not None

    # Paragraph 3: inline mixing of a:r (text + chem) and mc:AlternateContent (inline m:oMath)
    children = list(paras[2])
    tags = [c.tag for c in children]
    assert f"{{{A}}}r" in tags
    assert f"{{{MC}}}AlternateContent" in tags
    inl_alt = paras[2].find("mc:AlternateContent", NS)
    assert inl_alt is not None
    assert inl_alt.find("mc:Choice/a14:m/m:oMathPara", NS) is None
    assert inl_alt.find("mc:Choice/a14:m/m:oMath/m:f", NS) is not None


def test_table_chem_math_columns_and_cell_format(tmp_path: Path):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {
                        "id": "tbl1",
                        "type": "table",
                        "box": [15, 25, 300, 110],
                        "rows": [
                            ["名称", "化学式", "関係式", "備考"],
                            ["硫酸", "H2SO4", r"K_a = 10^{3}", "強酸"],
                            ["水和物", "CuSO4·5H2O", r"\Delta H^\circ < 0", ""],
                            ["錯イオン", "[Fe(CN)6]4-", r"E = E^\circ - \frac{RT}{nF}\ln Q", "Fe3+"],
                        ],
                        "chem_columns": ["化学式"],
                        "math_columns": [2],
                        "highlights": [
                            {"row": 3, "col": 3, "format": "chem", "bold": True},
                        ],
                        "cell_styles": [
                            {"row": 2, "col": 3, "fill": "FFF4E5"},
                        ],
                    }
                ]
            }
        ],
    }
    slide = _build_slide(spec, tmp_path)
    trs = slide.findall(".//a:tbl/a:tr", NS)
    assert len(trs) == 4
    cells = [tr.findall("a:tc", NS) for tr in trs]

    # Header row excluded from chem_columns / math_columns by default
    assert cells[0][1].find(".//a:rPr[@baseline='-25000']", NS) is None
    assert cells[0][2].find(".//mc:AlternateContent", NS) is None
    assert cells[0][1].findtext(".//a:t", "", NS) == "化学式"

    # Data rows in chem_columns ("化学式", col 1) have chem subscripts/superscripts
    assert cells[1][1].find(".//a:rPr[@baseline='-25000']", NS) is not None
    assert cells[3][1].find(".//a:rPr[@baseline='30000']", NS) is not None

    # Data rows in math_columns (col 2) have OMML with Cambria Math
    for r in (1, 2, 3):
        alt = cells[r][2].find(".//mc:AlternateContent", NS)
        assert alt is not None
        assert alt.find("mc:Choice/a14:m/m:oMathPara/m:oMath", NS) is not None
        assert (
            alt.find(".//m:r/a:rPr/a:latin[@typeface='Cambria Math']", NS) is not None
        )

    # Highlight cell (3, 3) formatted as chem (Fe3+ -> superscript 3+)
    sup_cell = cells[3][3].find(".//a:rPr[@baseline='30000']", NS)
    assert sup_cell is not None
    assert sup_cell.get("b") == "1"

    # Empty cell (2, 3) does not fail
    assert cells[2][3].findtext(".//a:t", "", NS) == ""


@pytest.mark.parametrize(
    "obj",
    [
        {
            "id": "e1",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "text": "a",
            "chem": "H2O",
        },
        {
            "id": "e2",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "chem": "H2O",
            "math": "x^2",
        },
        {
            "id": "e3",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "paragraphs": [{"text": "a", "chem": "H2O"}],
        },
        {
            "id": "e4",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "paragraphs": [{"runs": [{"text": "a", "math": "x"}]}],
        },
        {
            "id": "e5",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "paragraphs": [{"runs": [{"math": "x", "link": "https://example.com"}]}],
        },
        {
            "id": "e6",
            "type": "textbox",
            "box": [10, 10, 80, 20],
            "paragraphs": [{"runs": [{"chem": "H2O", "script": "sub"}]}],
        },
        {
            "id": "t1",
            "type": "table",
            "box": [10, 10, 120, 60],
            "rows": [["A", "B"], ["H2O", "x^2"]],
            "chem_columns": [0],
            "math_columns": ["A"],
        },
        {
            "id": "t2",
            "type": "table",
            "box": [10, 10, 120, 60],
            "rows": [["A", "B"], ["H2O", "x^2"]],
            "chem_columns": ["Missing"],
        },
        {
            "id": "t3",
            "type": "table",
            "box": [10, 10, 120, 60],
            "rows": [["A", "B"], ["H2O", "x^2"]],
            "highlights": [{"row": 1, "col": 0, "format": "html"}],
        },
    ],
)
def test_drawing_validation_errors(obj: dict):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [{"objects": [obj]}],
    }
    with pytest.raises(ValueError):
        validate(spec)


# ---------------------------------------------------------------------------
# 4. reverse() round-trip and LibreOffice smoke test
# ---------------------------------------------------------------------------


def _full_sample_spec() -> dict:
    return {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {
                        "id": "title",
                        "type": "textbox",
                        "role": "title",
                        "box": [15, 10, 300, 18],
                        "align": "left",
                        "chem": "2H2 + O2 -> 2H2O (cis-2-butene)",
                    },
                    {
                        "id": "eq",
                        "type": "textbox",
                        "box": [15, 32, 300, 28],
                        "math": r"\Delta G^\circ = -RT \ln K = \frac{\sum_{i=1}^{n} \nu_i \mu_i^\circ}{\sqrt{1}}",
                        "font_pt": 18,
                    },
                    {
                        "id": "inline",
                        "type": "textbox",
                        "box": [15, 64, 300, 26],
                        "align": "left",
                        "paragraphs": [
                            {
                                "runs": [
                                    {"text": "反応式 "},
                                    {"chem": "NH4+ + OH- <=> NH3 + H2O"},
                                    {"text": " の速度定数 "},
                                    {"math": r"k = \frac{k_B T}{h} e^{-\Delta G^\ddagger / RT}"},
                                ]
                            }
                        ],
                    },
                    {
                        "id": "data_tbl",
                        "type": "table",
                        "box": [15, 96, 300, 75],
                        "rows": [
                            ["種別", "化学式", "数式"],
                            ["錯体", "[Fe(CN)6]4-", r"\sqrt[3]{a^2 + b^2}"],
                            ["水和物", "CuSO4·5H2O", r"\int_0^\infty e^{-x} dx = 1"],
                        ],
                        "chem_columns": ["化学式"],
                        "math_columns": ["数式"],
                    },
                ]
            }
        ],
    }


def test_reverse_roundtrip_preserves_chem_and_omml(tmp_path: Path):
    deck = tmp_path / "chem_math.pptx"
    build(_full_sample_spec(), deck)
    report = reverse(deck, tmp_path / "extracted", renderer="none")
    assert report["changed_parts"] == []
    assert report["pages"] == 1
    assert (tmp_path / "extracted" / "spec.json").is_file()


@pytest.mark.skipif(
    shutil.which("soffice") is None, reason="LibreOffice (soffice) が未導入"
)
def test_libreoffice_convert_smoke(tmp_path: Path):
    deck = tmp_path / "chem_math_lo.pptx"
    build(_full_sample_spec(), deck)
    profile = tmp_path / "lo_profile"
    res = subprocess.run(
        [
            "soffice",
            f"-env:UserInstallation=file://{profile}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_path),
            str(deck),
        ],
        check=False,
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert res.returncode == 0, res.stderr
    pdf = tmp_path / "chem_math_lo.pdf"
    assert pdf.is_file() and pdf.stat().st_size > 0
    if shutil.which("pdftotext"):
        txt = subprocess.run(
            ["pdftotext", str(pdf), "-"],
            check=True,
            capture_output=True,
            text=True,
        ).stdout
        assert "H" in txt and "CuSO" in txt


def test_chart_axis_chem_titles(tmp_path: Path):
    spec = {
        "version": 1,
        "unit": "mm",
        "aspect": "16:9",
        "slides": [
            {
                "objects": [
                    {
                        "id": "sc",
                        "type": "chart",
                        "kind": "scatter",
                        "box": [20, 20, 160, 100],
                        "rows": [["x", "y"], [1, 2], [3, 4]],
                        "x_title": {"chem": "温度 (T)"},
                        "y_title": {"chem": "H2SO4 濃度 (10^{-3} mol·L^{-1})"},
                    }
                ]
            }
        ],
    }
    out = tmp_path / "chem_axis.pptx"
    build(spec, out)
    with ZipFile(out) as zf:
        chart_path = next(
            n
            for n in zf.namelist()
            if n.startswith("ppt/charts/chart") and n.endswith(".xml")
        )
        chart_xml = ET.fromstring(zf.read(chart_path))
    rprs = chart_xml.findall(".//c:title/c:tx/c:rich/a:p/a:r/a:rPr", NS)
    baselines = [r.attrib.get("baseline") for r in rprs]
    assert "-25000" in baselines
    assert "30000" in baselines

    with pytest.raises(ValueError):
        validate(
            {
                "version": 1,
                "unit": "mm",
                "aspect": "16:9",
                "slides": [
                    {
                        "objects": [
                            {
                                "id": "bad_empty",
                                "type": "chart",
                                "kind": "scatter",
                                "box": [20, 20, 160, 100],
                                "rows": [["x", "y"], [1, 2], [3, 4]],
                                "x_title": {"chem": ""},
                            }
                        ]
                    }
                ],
            }
        )

    with pytest.raises(ValueError, match="chem"):
        validate(
            {
                "version": 1,
                "unit": "mm",
                "aspect": "16:9",
                "slides": [
                    {
                        "objects": [
                            {
                                "id": "bad_chartex",
                                "type": "chart",
                                "kind": "histogram",
                                "box": [20, 20, 160, 100],
                                "rows": [["id", "val"], ["a", 1], ["b", 2]],
                                "y_title": {"chem": "H2O"},
                            }
                        ]
                    }
                ],
            }
        )
