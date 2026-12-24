import json
import os
import subprocess
import sys
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge.data import S, workbook
from pptx_forge.outline import profile_data, validate_outline
from pptx_forge.package import R

SRC = Path(__file__).resolve().parents[1] / "src"


def _sample_outline(**overrides):
    data = {
        "purpose": "新プロセスの導入承認を得る",
        "audience": "開発部門長および事業責任者",
        "duration_min": 5,
        "delivery": "oral",
        "mode": "standard",
        "slides": [
            {
                "section": "main",
                "role": "title",
                "statement": "新プロセス導入提案",
                "archetype": "title",
                "est_seconds": 30,
            },
            {
                "section": "main",
                "role": "claim",
                "statement": "新プロセス導入により処理時間を35%短縮できる",
                "evidence": "2026年Q2 パイロット測定データ（N=24）",
                "archetype": "chart_with_takeaway",
                "est_seconds": 120,
                "notes_draft": "前後比較グラフを先に示し、再現条件を補足する。",
            },
            {
                "section": "main",
                "role": "recommendation",
                "statement": "段階導入（フェーズ1）を来月から開始する",
                "evidence": ["投資回収試算 v2", "既存ライン停止時間見積り"],
                "archetype": "comparison",
                "est_seconds": 120,
            },
            {
                "section": "appendix",
                "role": "evidence",
                "statement": "測定条件ごとの詳細分散と外れ値確認結果",
                "evidence": "raw_measurements.csv",
                "archetype": "flow_and_table",
                "est_seconds": 180,
            },
        ],
    }
    data.update(overrides)
    return data


def _write_xlsx_with_xml_patch(path: Path, rows, patch_sheet=None):
    raw_book = workbook(rows)
    with ZipFile(BytesIO(raw_book), "r") as src, ZipFile(path, "w") as dst:
        for name in src.namelist():
            content = src.read(name)
            if name == "xl/worksheets/sheet1.xml" and patch_sheet is not None:
                root = ET.fromstring(content)
                patch_sheet(root)
                content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            dst.writestr(name, content)


def test_validate_outline_valid_standard():
    report = validate_outline(_sample_outline())
    assert report["ok"] is True
    assert report["mode"] == "standard"
    assert report["duration_seconds"] == 300
    assert report["main_seconds"] == 270
    assert report["appendix_seconds"] == 180
    assert report["slide_counts"] == {"total": 4, "main": 3, "appendix": 1}
    assert report["errors"] == []
    assert report["warnings"] == []


def test_validate_outline_duration_exceeded_ignores_appendix():
    outline = _sample_outline(duration_min=4)  # 240s < 270s main
    report = validate_outline(outline)
    assert report["ok"] is True
    assert report["duration_seconds"] == 240
    assert report["main_seconds"] == 270
    assert report["appendix_seconds"] == 180
    codes = [w["code"] for w in report["warnings"]]
    assert "duration_exceeded" in codes
    warning = next(w for w in report["warnings"] if w["code"] == "duration_exceeded")
    assert warning["over_seconds"] == 30


def test_validate_outline_missing_evidence_on_claim_slide():
    outline = _sample_outline()
    outline["slides"][1]["evidence"] = ""
    outline["slides"][2].pop("evidence")
    report = validate_outline(outline)
    assert report["ok"] is False
    missing = [e for e in report["errors"] if e["code"] == "missing_evidence"]
    assert [e["slide"] for e in missing] == [2, 3]


def test_validate_outline_standard_rejects_question_and_blank_on_claim():
    outline = _sample_outline()
    outline["slides"][1]["statement"] = "新プロセスは本当に時間を短縮できるか？"
    outline["slides"][2]["statement"] = "（空欄）"
    report = validate_outline(outline)
    assert report["ok"] is False
    codes = [(e["slide"], e["code"]) for e in report["errors"]]
    assert (2, "non_declarative_statement") in codes
    assert (3, "non_declarative_statement") in codes


def test_validate_outline_brainstorm_allows_questions_hypotheses_and_blanks():
    outline = {
        "purpose": "次期テーマの論点と仮説を発散する",
        "audience": "企画・開発チーム",
        "duration_min": 15,
        "delivery": "hybrid",
        "mode": "brainstorm",
        "slides": [
            {
                "section": "main",
                "role": "question",
                "statement": "どの顧客課題から検証を始めるべきか？",
                "archetype": "matrix_2x2",
                "est_seconds": 300,
            },
            {
                "section": "main",
                "role": "hypothesis",
                "statement": "仮説：導入初期の教育コストが最大の障壁になっている",
                "archetype": "two_column",
                "est_seconds": 300,
            },
            {
                "section": "main",
                "role": "workspace",
                "statement": "",
                "archetype": "sticky_grid",
                "est_seconds": 300,
                "notes_draft": "会議中に付箋へ追記する。",
            },
            {
                "section": "main",
                "role": "claim",
                "statement": "（空欄）",
                "archetype": "sticky_grid",
                "est_seconds": 0,
            },
        ],
    }
    report = validate_outline(outline)
    assert report["ok"] is True
    assert report["mode"] == "brainstorm"
    assert report["errors"] == []
    # Brainstorm claim slide without evidence produces warning, not error.
    assert [w["code"] for w in report["warnings"]] == ["missing_evidence"]


def test_validate_outline_type_and_schema_errors():
    assert validate_outline(["not-a-dict"])["ok"] is False

    bad = {
        "purpose": "",
        "audience": 123,
        "duration_min": True,
        "delivery": None,
        "mode": "unknown",
        "slides": [
            {
                "section": "body",
                "role": "",
                "statement": 42,
                "evidence": [123],
                "archetype": "",
                "est_seconds": -5,
                "notes_draft": ["not-str"],
            }
        ],
    }
    report = validate_outline(bad)
    assert report["ok"] is False
    codes = {e["code"] for e in report["errors"]}
    assert {
        "invalid_mode",
        "invalid_field",
        "missing_field",
        "invalid_duration",
        "invalid_section",
        "invalid_role",
        "invalid_statement",
        "invalid_evidence",
        "invalid_archetype",
        "invalid_est_seconds",
        "invalid_notes_draft",
    }.issubset(codes)


def test_profile_data_csv_with_missing_values(tmp_path):
    csv_path = tmp_path / "metrics.csv"
    csv_path.write_text(
        "試料,温度,収率,備考\n"
        "A,60,82.5,正常\n"
        "B,,89.0,\n"
        "C,80,,再測定予定\n",
        encoding="utf-8",
    )
    report = profile_data(csv_path)
    assert report["format"] == "csv"
    assert report["row_count"] == 3
    assert report["column_count"] == 4
    assert report["missing_total"] == 3

    cols = {c["name"]: c for c in report["columns"]}
    assert cols["試料"]["inferred_type"] == "string"
    assert cols["試料"]["missing_count"] == 0
    assert cols["試料"]["min"] is None

    assert cols["温度"]["inferred_type"] == "integer"
    assert cols["温度"]["non_missing_count"] == 2
    assert cols["温度"]["missing_count"] == 1
    assert cols["温度"]["min"] == 60
    assert cols["温度"]["max"] == 80

    assert cols["収率"]["inferred_type"] == "number"
    assert cols["収率"]["missing_count"] == 1
    assert cols["収率"]["min"] == 82.5
    assert cols["収率"]["max"] == 89.0

    missing_warnings = [w for w in report["warnings"] if w["code"] == "missing_values"]
    assert {w["column"] for w in missing_warnings} == {"温度", "収率", "備考"}


def test_profile_data_tsv_and_markdown(tmp_path):
    tsv_path = tmp_path / "data.tsv"
    tsv_path.write_text("群\t件数\t率\nX\t10\t0.25\nY\t\t0.50\n", encoding="utf-8")
    tsv_report = profile_data(tsv_path)
    assert tsv_report["format"] == "tsv"
    assert tsv_report["row_count"] == 2
    assert tsv_report["columns"][1]["inferred_type"] == "integer"
    assert tsv_report["columns"][1]["missing_count"] == 1
    assert tsv_report["columns"][1]["min"] == 10
    assert tsv_report["columns"][1]["max"] == 10

    md_path = tmp_path / "table.md"
    md_path.write_text(
        "| 項目 | 値 | 有効 |\n"
        "| --- | ---: | --- |\n"
        "| 案1 | 12.5 | true |\n"
        "| 案2 |  | false |\n",
        encoding="utf-8",
    )
    md_report = profile_data(md_path)
    assert md_report["format"] == "md"
    assert md_report["row_count"] == 2
    assert md_report["columns"][1]["inferred_type"] == "number"
    assert md_report["columns"][1]["missing_count"] == 1
    assert md_report["columns"][2]["inferred_type"] == "boolean"


def test_profile_data_json_with_missing_bool_and_mixed(tmp_path):
    json_path = tmp_path / "data.json"
    json_path.write_text(
        json.dumps(
            [
                ["id", "score", "passed", "mixed_col"],
                ["s1", 10, True, 100],
                ["s2", None, False, "NA"],
                ["s3", 25.5, None, 200],
            ],
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    report = profile_data(json_path)
    assert report["format"] == "json"
    assert report["row_count"] == 3
    assert report["missing_total"] == 2
    cols = {c["name"]: c for c in report["columns"]}
    assert cols["score"]["inferred_type"] == "number"
    assert cols["score"]["min"] == 10
    assert cols["score"]["max"] == 25.5
    assert cols["passed"]["inferred_type"] == "boolean"
    assert cols["passed"]["min"] is None
    assert cols["mixed_col"]["inferred_type"] == "mixed"
    assert cols["mixed_col"]["min"] is None
    assert cols["mixed_col"]["max"] is None
    assert any(w["code"] == "mixed_types" for w in report["warnings"])


def test_profile_data_xlsx_with_missing_and_uncalculated_formula(tmp_path):
    xlsx_path = tmp_path / "formulas.xlsx"

    def patch_sheet(root):
        for cell in root.findall(f".//{{{S}}}c"):
            ref = cell.get("r")
            if ref == "C2":
                # Uncalculated formula: <f> without <v>
                for child in list(cell):
                    cell.remove(child)
                cell.attrib.pop("t", None)
                ET.SubElement(cell, f"{{{S}}}f").text = "B2*2"
            elif ref == "C3":
                # Calculated formula: <f> with cached <v>
                for child in list(cell):
                    cell.remove(child)
                cell.attrib.pop("t", None)
                ET.SubElement(cell, f"{{{S}}}f").text = "B3*2"
                ET.SubElement(cell, f"{{{S}}}v").text = "40"

    _write_xlsx_with_xml_patch(
        xlsx_path,
        [["項目", "入力", "計算値"], ["A", 10, 20], ["B", 20, 40]],
        patch_sheet=patch_sheet,
    )
    before_bytes = xlsx_path.read_bytes()

    report = profile_data(xlsx_path)
    assert xlsx_path.read_bytes() == before_bytes
    assert report["format"] == "xlsx"
    assert report["row_count"] == 2
    assert report["column_count"] == 3

    cols = {c["name"]: c for c in report["columns"]}
    assert cols["計算値"]["missing_count"] == 1
    assert cols["計算値"]["min"] == 40
    assert cols["計算値"]["max"] == 40

    uncalc = [w for w in report["warnings"] if w["code"] == "uncalculated_formula"]
    assert len(uncalc) == 1
    assert uncalc[0]["cells"] == ["C2"]
    assert uncalc[0]["count"] == 1


def test_profile_data_uneven_columns_warning(tmp_path):
    csv_path = tmp_path / "uneven.csv"
    csv_path.write_text(
        "A,B,C\n"
        "1,2\n"
        "3,4,5,6\n",
        encoding="utf-8",
    )
    report = profile_data(csv_path)
    assert report["row_count"] == 2
    assert report["column_count"] == 3
    uneven = [w for w in report["warnings"] if w["code"] == "uneven_columns"]
    assert len(uneven) == 1
    assert uneven[0]["count"] == 2
    assert uneven[0]["rows"] == [
        {"row": 2, "actual_columns": 2, "expected_columns": 3},
        {"row": 3, "actual_columns": 4, "expected_columns": 3},
    ]
    # Missing trailing cell on row 2 is counted as missing without imputation
    assert report["columns"][2]["missing_count"] == 1
    assert report["columns"][2]["min"] == 5
    assert report["columns"][2]["max"] == 5


def test_validate_outline_japanese_claim_roles_and_optional_appendix_seconds():
    outline = {
        "purpose": "学会発表で新手法の有効性を示す",
        "audience": "材料工学の研究者",
        "duration_min": 10,
        "delivery": "口頭発表",
        "slides": [
            {
                "section": "main",
                "role": "COI",
                "statement": "開示すべき利益相反はありません",
                "est_seconds": 15,
            },
            {
                "section": "main",
                "role": "主張",
                "statement": "新触媒は従来比で反応速度を2.1倍に向上させる",
                "evidence": "実験シリーズA（N=18、誤差棒はSD）",
                "est_seconds": 120,
            },
            {
                "section": "main",
                "role": "主要結論",
                "statement": "温度依存性の要因は表面欠陥密度の低下である",
                "est_seconds": 90,
            },
            {
                "section": "appendix",
                "role": "参考文献",
                "statement": "参考文献一覧",
            },
        ],
    }
    report = validate_outline(outline)
    assert report["ok"] is False
    assert report["main_seconds"] == 225
    assert report["appendix_seconds"] == 0
    assert [(e["slide"], e["code"]) for e in report["errors"]] == [
        (3, "missing_evidence")
    ]


def test_profile_data_xlsx_shared_formula_error_and_multisheet(tmp_path):
    xlsx_path = tmp_path / "multisheet.xlsx"
    raw_book = workbook([["項目", "値", "式"], ["A", 1, 2], ["B", 2, 4]])
    with ZipFile(BytesIO(raw_book), "r") as src, ZipFile(xlsx_path, "w") as dst:
        for name in src.namelist():
            content = src.read(name)
            if name == "xl/workbook.xml":
                wb = ET.fromstring(content)
                sheets = wb.find(f"{{{S}}}sheets")
                assert sheets is not None
                second = ET.SubElement(
                    sheets, f"{{{S}}}sheet", name="Results", sheetId="2"
                )
                second.set(f"{{{R}}}id", "rId2")
                content = ET.tostring(wb, encoding="utf-8", xml_declaration=True)
            elif name == "xl/_rels/workbook.xml.rels":
                rels = ET.fromstring(content)
                ET.SubElement(
                    rels,
                    "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
                    Id="rId2",
                    Type=R + "/worksheet",
                    Target="worksheets/sheet2.xml",
                )
                content = ET.tostring(rels, encoding="utf-8", xml_declaration=True)
            dst.writestr(name, content)
        sheet2 = ET.fromstring(src.read("xl/worksheets/sheet1.xml"))
        for cell in sheet2.findall(f".//{{{S}}}c"):
            ref = cell.get("r")
            if ref == "C2":
                for child in list(cell):
                    cell.remove(child)
                cell.attrib.pop("t", None)
                ET.SubElement(cell, f"{{{S}}}f", t="shared", si="0")
            elif ref == "C3":
                for child in list(cell):
                    cell.remove(child)
                cell.set("t", "e")
                ET.SubElement(cell, f"{{{S}}}v").text = "#DIV/0!"
        dst.writestr(
            "xl/worksheets/sheet2.xml",
            ET.tostring(sheet2, encoding="utf-8", xml_declaration=True),
        )

    with pytest.raises(ValueError):
        profile_data(xlsx_path)

    report = profile_data(xlsx_path, sheet="Results")
    assert report["sheet"] == "Results"
    codes = {w["code"] for w in report["warnings"]}
    assert {"uncalculated_formula", "formula_error"}.issubset(codes)
    uncalc = next(w for w in report["warnings"] if w["code"] == "uncalculated_formula")
    assert uncalc["cells"] == ["C2"]
    err = next(w for w in report["warnings"] if w["code"] == "formula_error")
    assert err["cells"] == ["C3"]


def test_profile_data_empty_header_only_and_invalid_sheet(tmp_path):
    empty_csv = tmp_path / "empty.csv"
    empty_csv.write_text("", encoding="utf-8")
    empty_report = profile_data(empty_csv)
    assert empty_report["row_count"] == 0
    assert empty_report["column_count"] == 0
    assert [w["code"] for w in empty_report["warnings"]] == ["empty_data"]

    header_only = tmp_path / "header.csv"
    header_only.write_text("col1,col2\n", encoding="utf-8")
    header_report = profile_data(header_only)
    assert header_report["row_count"] == 0
    assert header_report["column_count"] == 2
    assert header_report["columns"][0]["inferred_type"] == "empty"
    assert [w["code"] for w in header_report["warnings"]] == ["no_data_rows"]

    with pytest.raises(ValueError):
        profile_data(header_only, sheet="Sheet1")


def test_cli_outline_and_profile_data(tmp_path):
    env = {**os.environ, "PYTHONPATH": str(SRC)}
    valid_path = tmp_path / "outline_ok.json"
    valid_path.write_text(
        json.dumps(_sample_outline(), ensure_ascii=False), encoding="utf-8"
    )
    ok_proc = subprocess.run(
        [sys.executable, "-m", "pptx_forge", "outline", str(valid_path)],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    assert ok_proc.returncode == 0
    ok_payload = json.loads(ok_proc.stdout)
    assert ok_payload["ok"] is True
    assert ok_payload["main_seconds"] == 270

    invalid = _sample_outline()
    invalid["slides"][1]["evidence"] = ""
    invalid_path = tmp_path / "outline_ng.json"
    invalid_path.write_text(
        json.dumps(invalid, ensure_ascii=False), encoding="utf-8"
    )
    ng_proc = subprocess.run(
        [sys.executable, "-m", "pptx_forge", "outline", str(invalid_path)],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    assert ng_proc.returncode == 1
    ng_payload = json.loads(ng_proc.stdout)
    assert ng_payload["ok"] is False
    assert any(e["code"] == "missing_evidence" for e in ng_payload["errors"])

    csv_path = tmp_path / "cli_data.csv"
    csv_path.write_text("x,y\n1,10\n2,\n", encoding="utf-8")
    prof_proc = subprocess.run(
        [sys.executable, "-m", "pptx_forge", "profile-data", str(csv_path)],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    assert prof_proc.returncode == 0
    prof_payload = json.loads(prof_proc.stdout)
    assert prof_payload["row_count"] == 2
    assert prof_payload["missing_total"] == 1
    assert prof_payload["columns"][1]["min"] == 10
    assert prof_payload["columns"][1]["max"] == 10

    xlsx_path = tmp_path / "cli_book.xlsx"
    _write_xlsx_with_xml_patch(
        xlsx_path,
        [["名", "値"], ["a", 1], ["b", 3]],
    )
    xlsx_proc = subprocess.run(
        [
            sys.executable,
            "-m",
            "pptx_forge",
            "profile-data",
            str(xlsx_path),
            "--sheet",
            "Data",
        ],
        capture_output=True,
        text=True,
        env=env,
        check=False,
    )
    assert xlsx_proc.returncode == 0
    xlsx_payload = json.loads(xlsx_proc.stdout)
    assert xlsx_payload["sheet"] == "Data"
    assert xlsx_payload["columns"][1]["min"] == 1
    assert xlsx_payload["columns"][1]["max"] == 3
