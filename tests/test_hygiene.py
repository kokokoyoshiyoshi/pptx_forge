import base64
import hashlib
import json
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pytest

from pptx_forge import build
from pptx_forge.cli import main
from pptx_forge.hygiene import check_consistency, inspect_hygiene, sanitize_deck
from pptx_forge.package import OPC, R, opc_xml
from pptx_forge.template import PRESENTATION, RELATIONS, TYPES, Template

TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
)


def _make_dirty_deck(tmp_path):
    """Build a valid 2-slide PPTX and inject all 6 hygiene hazards."""
    img_path = tmp_path / "sample.png"
    img_path.write_bytes(TINY_PNG)
    hidden_img_path = tmp_path / "hidden_only.png"
    hidden_img_path.write_bytes(TINY_PNG)
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "title1",
                        "type": "textbox",
                        "text": "公開スライド",
                        "box": [10, 10, 150, 20],
                    },
                    {
                        "id": "cropped",
                        "type": "image",
                        "source": "sample.png",
                        "box": [20, 40, 60, 40],
                        "crop": [20, 0, 10, 5],
                    },
                    {
                        "id": "uncropped",
                        "type": "image",
                        "source": "sample.png",
                        "box": [100, 40, 60, 40],
                    },
                ]
            },
            {
                "objects": [
                    {
                        "id": "title2",
                        "type": "textbox",
                        "text": "非表示の社内検討スライド",
                        "box": [10, 10, 150, 20],
                    },
                    {
                        "id": "secret_pic",
                        "type": "image",
                        "source": "hidden_only.png",
                        "box": [20, 40, 60, 40],
                    },
                ]
            },
        ],
    }
    base = build(spec, tmp_path / "base.pptx", base_dir=tmp_path)
    dirty = tmp_path / "dirty.pptx"

    with ZipFile(base) as src:
        parts = {name: src.read(name) for name in src.namelist()}

    # 1. Mark slide 2 as hidden (<p:sld show="0">)
    parts["ppt/slides/slide2.xml"] = parts["ppt/slides/slide2.xml"].replace(
        b"<p:sld ", b'<p:sld show="0" ', 1
    )

    # 2. Add presenter notes to slide 1 (with real note body + sldNum placeholder)
    notes_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/>'
        '<p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        "<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>"
        "<a:p><a:r><a:t>SECRET_SPEAKER_NOTE: 価格交渉の前提条件</a:t></a:r></a:p>"
        "</p:txBody></p:sp>"
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Slide Number"/>'
        '<p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="5"/></p:nvPr></p:nvSpPr>'
        "<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>"
        '<a:p><a:fld id="{0000}" type="slidenum"><a:t>1</a:t></a:fld></a:p>'
        "</p:txBody></p:sp>"
        "</p:spTree></p:cSld></p:notes>"
    ).encode()
    parts["ppt/notesSlides/notesSlide1.xml"] = notes_xml
    parts["ppt/notesSlides/_rels/notesSlide1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/>'
        b"</Relationships>"
    )
    # Empty notesSlide2 on slide 2 (only slide number, no body text)
    parts["ppt/notesSlides/notesSlide2.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        b"<p:cSld><p:spTree>"
        b'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        b"<p:grpSpPr/>"
        b'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/>'
        b'<p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        b"<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"
        b"</p:spTree></p:cSld></p:notes>"
    )

    # 3. Add comment + commentAuthors to slide 1
    parts["ppt/comments/comment1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cm authorId="0" dt="2026-12-24T09:30:00.000" idx="1">'
        '<p:pos x="100" y="100"/>'
        "<p:text>SECRET_REVIEW_COMMENT: 社外配布前に削除</p:text>"
        "</p:cm></p:cmLst>"
    ).encode()
    parts["ppt/commentAuthors.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cmAuthor id="0" name="山田太郎" initials="TY" lastIdx="1" clrIdx="0"/>'
        "</p:cmAuthorLst>"
    ).encode()

    # Link notesSlide1 and comment1 from slide1.xml.rels
    s1_rels = ET.fromstring(parts["ppt/slides/_rels/slide1.xml.rels"])
    ET.SubElement(
        s1_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId90",
        Type=R + "/notesSlide",
        Target="../notesSlides/notesSlide1.xml",
    )
    ET.SubElement(
        s1_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId91",
        Type=R + "/comments",
        Target="../comments/comment1.xml",
    )
    parts["ppt/slides/_rels/slide1.xml.rels"] = opc_xml(s1_rels)

    s2_rels = ET.fromstring(parts["ppt/slides/_rels/slide2.xml.rels"])
    ET.SubElement(
        s2_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId90",
        Type=R + "/notesSlide",
        Target="../notesSlides/notesSlide2.xml",
    )
    parts["ppt/slides/_rels/slide2.xml.rels"] = opc_xml(s2_rels)

    pres_rels = ET.fromstring(parts[RELATIONS])
    ET.SubElement(
        pres_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId92",
        Type=R + "/commentAuthors",
        Target="commentAuthors.xml",
    )
    parts[RELATIONS] = opc_xml(pres_rels)

    # 4. Add docProps/core.xml, docProps/app.xml, docProps/custom.xml
    parts["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        "<cp:coreProperties "
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/">'
        "<dc:title>機密提案書ドラフト</dc:title>"
        "<dc:creator>佐藤花子</dc:creator>"
        "<cp:lastModifiedBy>鈴木一郎</cp:lastModifiedBy>"
        "<dcterms:created>2026-12-24T00:00:00Z</dcterms:created>"
        "</cp:coreProperties>"
    ).encode()
    parts["docProps/app.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft Office PowerPoint</Application>"
        "<Company>Example Confidential Corp</Company>"
        "<Manager>部長A</Manager>"
        "<Slides>2</Slides>"
        "</Properties>"
    ).encode()
    parts["docProps/custom.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
        b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        b'<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ProjectCode">'
        b"<vt:lpwstr>PRJ-SECRET-99</vt:lpwstr></property>"
        b"</Properties>"
    )
    root_rels = ET.fromstring(parts["_rels/.rels"])
    ET.SubElement(
        root_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId2",
        Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        Target="docProps/core.xml",
    )
    ET.SubElement(
        root_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId3",
        Type=R + "/extended-properties",
        Target="docProps/app.xml",
    )
    ET.SubElement(
        root_rels,
        f"{{{OPC}relationships}}Relationship",
        Id="rId4",
        Type=R + "/custom-properties",
        Target="docProps/custom.xml",
    )
    parts["_rels/.rels"] = opc_xml(root_rels)

    # 5. Add an unreferenced media file
    parts["ppt/media/orphan_unused.png"] = TINY_PNG

    # Update [Content_Types].xml
    types = ET.fromstring(parts[TYPES])
    for part_name, mime in (
        (
            "/ppt/notesSlides/notesSlide1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
        ),
        (
            "/ppt/notesSlides/notesSlide2.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
        ),
        (
            "/ppt/comments/comment1.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
        ),
        (
            "/ppt/commentAuthors.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
        ),
        (
            "/docProps/core.xml",
            "application/vnd.openxmlformats-package.core-properties+xml",
        ),
        (
            "/docProps/app.xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        ),
        (
            "/docProps/custom.xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        ),
        ("/ppt/media/orphan_unused.png", "image/png"),
    ):
        ET.SubElement(
            types,
            f"{{{OPC}content-types}}Override",
            PartName=part_name,
            ContentType=mime,
        )
    parts[TYPES] = opc_xml(types)

    with ZipFile(dirty, "w") as out:
        for name, raw in parts.items():
            out.writestr(name, raw)
    return dirty


def test_inspect_hygiene_clean_deck(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "a",
                        "type": "rect",
                        "text": "正常スライド",
                        "box": [10, 10, 100, 20],
                    }
                ]
            }
        ],
    }
    path = build(spec, tmp_path / "clean.pptx")
    report = inspect_hygiene(path)
    assert report["slides"] == 1
    assert report["summary"]["total"] == 0
    assert report["hidden_slides"] == []
    assert report["notes"] == []
    assert report["comments"] == []
    assert report["cropped_images"] == []
    assert report["document_properties"] == []
    assert report["unreferenced_media"] == []


def test_inspect_hygiene_detects_all_six_categories(tmp_path):
    dirty = _make_dirty_deck(tmp_path)
    report = inspect_hygiene(dirty)

    assert len(report["hidden_slides"]) == 1
    assert report["hidden_slides"][0]["slide"] == 2
    assert report["hidden_slides"][0]["show"] == "0"

    assert len(report["notes"]) == 1
    assert report["notes"][0]["slide"] == 1
    assert "SECRET_SPEAKER_NOTE" in report["notes"][0]["text"]
    assert report["notes"][0]["text"].strip() != "1"

    assert len(report["comments"]) == 1
    assert report["comments"][0]["slide"] == 1
    assert report["comments"][0]["author"] == "山田太郎"
    assert "SECRET_REVIEW_COMMENT" in report["comments"][0]["text"]

    assert len(report["cropped_images"]) == 1
    crop_entry = report["cropped_images"][0]
    assert crop_entry["slide"] == 1
    assert crop_entry["id"] == "cropped"
    assert crop_entry["crop_pct"] == {
        "left": 20.0,
        "top": 0.0,
        "right": 10.0,
        "bottom": 5.0,
    }

    fields = {(p["part"], p["field"]) for p in report["document_properties"]}
    assert ("docProps/core.xml", "creator") in fields
    assert ("docProps/core.xml", "lastModifiedBy") in fields
    assert ("docProps/core.xml", "title") in fields
    assert ("docProps/app.xml", "Company") in fields
    assert ("docProps/app.xml", "Manager") in fields
    assert ("docProps/custom.xml", "ProjectCode") in fields

    assert [m["path"] for m in report["unreferenced_media"]] == [
        "ppt/media/orphan_unused.png"
    ]
    assert report["summary"]["total"] == (
        1 + 1 + 1 + 1 + len(report["document_properties"]) + 1
    )


def test_sanitize_deck_preserves_original_and_cleans_copy(tmp_path):
    dirty = _make_dirty_deck(tmp_path)
    original_bytes = dirty.read_bytes()
    original_sha = hashlib.sha256(original_bytes).hexdigest()

    cleaned = tmp_path / "sanitized.pptx"
    result = sanitize_deck(dirty, cleaned)

    # Original file must be completely untouched.
    assert dirty.read_bytes() == original_bytes
    assert hashlib.sha256(dirty.read_bytes()).hexdigest() == original_sha

    # Sanitized deck must be a valid PPTX readable by Template.
    deck = Template(cleaned)
    assert len(deck.slide_paths) == 1

    # Re-inspecting sanitized copy must show all removable hazards gone.
    after = inspect_hygiene(cleaned)
    assert after["hidden_slides"] == []
    assert after["notes"] == []
    assert after["comments"] == []
    assert after["document_properties"] == []
    assert after["unreferenced_media"] == []
    # Cropped image is preserved (no silent re-encoding) and still flagged.
    assert len(after["cropped_images"]) == 1

    # Sensitive strings must not remain anywhere in the sanitized archive.
    with ZipFile(cleaned) as archive:
        all_bytes = b"".join(archive.read(n) for n in archive.namelist())
        names = set(archive.namelist())
    assert b"SECRET_SPEAKER_NOTE" not in all_bytes
    assert b"SECRET_REVIEW_COMMENT" not in all_bytes
    assert "佐藤花子".encode() not in all_bytes
    assert b"Example Confidential Corp" not in all_bytes
    assert b"PRJ-SECRET-99" not in all_bytes
    assert "ppt/media/orphan_unused.png" not in names
    # Media used only by the removed hidden slide is also removed as unreferenced.
    assert "ppt/media/image2_1.png" not in names
    assert "ppt/comments/comment1.xml" not in names
    assert "ppt/commentAuthors.xml" not in names
    assert "docProps/custom.xml" not in names
    assert len(result["removed"]["hidden_slides"]) == 1
    assert len(result["removed"]["notes"]) == 1
    assert len(result["removed"]["unreferenced_media"]) == 2


def test_sanitize_deck_refuses_overwrite_and_same_path(tmp_path):
    dirty = _make_dirty_deck(tmp_path)
    existing = tmp_path / "existing.pptx"
    existing.write_bytes(b"DO_NOT_OVERWRITE")

    with pytest.raises(ValueError, match="別のパス"):
        sanitize_deck(dirty, dirty)

    with pytest.raises(ValueError, match="既に存在"):
        sanitize_deck(dirty, existing)
    assert existing.read_bytes() == b"DO_NOT_OVERWRITE"

    with pytest.raises(ValueError, match=r"\.pptx"):
        sanitize_deck(dirty, tmp_path / "bad.txt")


def test_sanitize_deck_selective_options_and_all_hidden_guard(tmp_path):
    dirty = _make_dirty_deck(tmp_path)
    partial = tmp_path / "partial.pptx"
    sanitize_deck(
        dirty,
        partial,
        remove_hidden_slides=False,
        remove_notes=False,
        remove_comments=True,
        remove_properties=True,
        remove_unreferenced_media=True,
    )
    after = inspect_hygiene(partial)
    assert len(after["hidden_slides"]) == 1
    assert len(after["notes"]) == 1
    assert after["comments"] == []
    assert after["document_properties"] == []
    assert after["unreferenced_media"] == []

    # Reject removing all slides when every slide is hidden.
    all_hidden = tmp_path / "all_hidden.pptx"
    with ZipFile(dirty) as src, ZipFile(all_hidden, "w") as out:
        for name in src.namelist():
            raw = src.read(name)
            if name == "ppt/slides/slide1.xml":
                raw = raw.replace(b"<p:sld ", b'<p:sld show="0" ', 1)
            out.writestr(name, raw)
    with pytest.raises(ValueError, match="すべてのスライドが非表示"):
        sanitize_deck(all_hidden, tmp_path / "empty.pptx")


def test_check_consistency_numeric_mismatches_and_notation_variants(tmp_path):
    spec = {
        "version": 1,
        "slides": [
            {
                "objects": [
                    {
                        "id": "summary",
                        "type": "textbox",
                        "role": "statement",
                        "text": "触媒Aの収率は80%で、触媒Bの収率は92％だった。\n東京の売上は115億円、大阪は80億円、合計は200億円。\nコストは120億円。試料幅は15 mmと20mm、温度は25℃と30°C、件数は１２件。",
                        "box": [10, 10, 300, 70],
                    },
                    {
                        "id": "tbl",
                        "type": "table",
                        "box": [10, 90, 150, 60],
                        "rows": [
                            ["項目", "収率 (%)", "コスト"],
                            ["触媒A", "85", "120万円"],
                            ["触媒B", "92", "90万円"],
                        ],
                    },
                ]
            },
            {
                "objects": [
                    {
                        "id": "note2",
                        "type": "textbox",
                        "text": "達成率は70%にとどまった。参考値として65%を記録。",
                        "box": [10, 10, 200, 20],
                    },
                    {
                        "id": "tbl2",
                        "type": "table",
                        "box": [10, 40, 120, 40],
                        "rows": [
                            ["地域", "達成率"],
                            ["北部", "88%"],
                            ["南部", "94%"],
                        ],
                    },
                    {
                        "id": "sales_chart",
                        "type": "chart",
                        "kind": "column",
                        "box": [150, 40, 160, 110],
                        "y_title": "売上 (億円)",
                        "rows": [
                            ["地域", "売上 (億円)"],
                            ["東京", 120],
                            ["大阪", 80],
                        ],
                    },
                ]
            },
        ],
    }
    path = build(spec, tmp_path / "consistency.pptx")
    before_bytes = path.read_bytes()

    report = check_consistency(path)

    # Read-only: never modifies the source PPTX.
    assert path.read_bytes() == before_bytes

    mismatches = report["numeric_mismatches"]
    by_label = {(m["reason"], m["label"]): m for m in mismatches}

    # Cross-slide and same-slide numeric mismatches detected:
    assert ("label_value_mismatch", "触媒A") in by_label
    assert by_label[("label_value_mismatch", "触媒A")]["text_value"] == 80.0
    assert ("label_value_mismatch", "東京") in by_label
    assert by_label[("label_value_mismatch", "東京")]["text_value"] == 115.0
    assert ("unit_mismatch", "コスト") in by_label
    assert ("label_value_mismatch", "達成率") in by_label
    assert by_label[("label_value_mismatch", "達成率")]["text_value"] == 70.0
    assert any(
        m["reason"] == "unit_value_not_in_data" and m["text_value"] == 65.0
        for m in mismatches
    )

    # Matching values & valid totals must NOT be falsely flagged:
    assert ("label_value_mismatch", "触媒B") not in by_label
    assert ("label_value_mismatch", "大阪") not in by_label
    assert not any(m["text_value"] == 200.0 for m in mismatches)

    # Notation variants detected:
    variant_kinds = {(v["kind"], v.get("unit")) for v in report["notation_variants"]}
    assert ("digit_width", None) in variant_kinds
    assert ("unit_notation", "%") in variant_kinds
    assert ("unit_notation", "℃") in variant_kinds
    assert ("number_unit_spacing", "mm") in variant_kinds


def test_cli_hygiene_inspect_and_sanitize(tmp_path, monkeypatch, capsys):
    dirty = _make_dirty_deck(tmp_path)
    original_bytes = dirty.read_bytes()
    report_path = tmp_path / "hygiene.json"

    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "hygiene",
            str(dirty),
            "--check-consistency",
            "--report",
            str(report_path),
        ],
    )
    assert main() == 0
    stdout_data = json.loads(capsys.readouterr().out)
    file_data = json.loads(report_path.read_text(encoding="utf-8"))
    assert stdout_data == file_data
    assert file_data["hygiene"]["summary"]["hidden_slides"] == 1
    assert "consistency" in file_data

    # Refuses overwriting existing --report
    with pytest.raises(SystemExit):
        main()

    # Refuses -o without --sanitize
    monkeypatch.setattr(
        sys,
        "argv",
        ["pptx-forge", "hygiene", str(dirty), "-o", str(tmp_path / "x.pptx")],
    )
    with pytest.raises(SystemExit):
        main()

    # Sanitize via CLI with --keep-notes
    cleaned = tmp_path / "cli_clean.pptx"
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "pptx-forge",
            "hygiene",
            str(dirty),
            "--sanitize",
            "-o",
            str(cleaned),
            "--keep-notes",
        ],
    )
    assert main() == 0
    san_data = json.loads(capsys.readouterr().out)
    assert cleaned.exists()
    assert dirty.read_bytes() == original_bytes
    assert san_data["sanitized"]["remaining"]["hidden_slides"] == 0
    assert san_data["sanitized"]["remaining"]["comments"] == 0
    assert san_data["sanitized"]["remaining"]["notes"] == 1
    assert Template(cleaned).slide_paths == ["ppt/slides/slide1.xml"]
    assert PRESENTATION in Template(cleaned).parts
