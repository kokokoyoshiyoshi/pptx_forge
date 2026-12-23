"""Local defaults, audience overrides and an explicit approval queue."""

import json
import os
import sqlite3
import uuid
from contextlib import closing, contextmanager
from copy import deepcopy
from pathlib import Path

from .drawing import PRESETS, ROLES, SIZES, compile_deck, require, string

TEXT_KEYS = {"font", "font_pt", "color", "bold", "align", "fill", "stroke", "line_pt"}
KEYS = {role: TEXT_KEYS for role in ROLES} | {
    "gantt": {"symbols"},
    "chart": {"colors", "legend", "gridlines", "font", "font_pt"},
    "table": {"header_fill", "font", "font_pt", "align"},
    "route": {"stroke", "line_pt", "start", "end"},
}
SAMPLES = {
    "gantt": {
        "type": "gantt",
        "tasks": [{"name": "工程", "markers": [{"date": "2027-01-01"}]}],
    },
    "chart": {"type": "chart", "rows": [["x", "y"], [1, 2]]},
    "table": {"type": "table", "rows": [["x", "y"], [1, 2]]},
    "route": {"type": "route", "points": [[1, 1], [2, 2]]},
}


def check_setting(key, value):
    if key == "guidance":
        require(
            value is None
            or (isinstance(value, list) and all(string(v).strip() for v in value)),
            "guidance は文章の配列です",
        )
        return
    if key == "aspect":
        require(value is None or string(value) in SIZES, "aspect は 16:9 または 4:3")
        return
    scope, _, field = key.partition(".")
    require(field in KEYS.get(scope, set()), f"未対応の設定 {key}")
    if value is None:
        return
    # Use the same validation as the renderer, without opening any external data.
    item = {"id": "sample", **SAMPLES.get(scope, {"type": "rect"})}
    if scope != "route":
        item["box"] = [0, 0, 30, 20]
    item[field] = value
    if field == "font":
        require(string(value).strip(), "フォント名は空にできません")
    compile_deck({"version": 1, "slides": [{"objects": [item]}]})


def apply_settings(spec, settings):
    """Return a copy. Explicit per-object attributes always win."""
    result = deepcopy(spec)
    if not isinstance(result, dict):
        return result
    if "aspect" in settings:
        result.setdefault("aspect", settings["aspect"])

    def visit(items):
        if not isinstance(items, list):
            return
        for obj in items:
            if not isinstance(obj, dict):
                continue
            kind = obj.get("type")
            if kind == "group":
                visit(obj.get("children"))
            elif isinstance(kind, str):
                if kind in PRESETS:
                    # Do not recolor plain decorative shapes as text blocks.
                    if "role" not in obj and "text" not in obj:
                        continue
                    scope = obj.get("role", "body")
                    require(scope in ROLES, f"不正な role {scope}")
                else:
                    scope = kind
                for field in KEYS.get(scope, ()):
                    key = f"{scope}.{field}"
                    if key in settings:
                        if key == "gantt.symbols" and isinstance(obj.get(field), dict):
                            obj[field] = settings[key] | obj[field]
                        else:
                            obj.setdefault(field, deepcopy(settings[key]))

    slides = result.get("slides")
    if isinstance(slides, list):
        for slide in slides:
            if isinstance(slide, dict):
                visit(slide.get("objects"))
    return result


def location():
    return (
        Path(os.environ.get("PPTX_FORGE_HOME") or Path.home() / ".pptx-forge")
        / "preferences.sqlite3"
    )


@contextmanager
def transaction():
    path = location()
    path.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(path)) as db, db:
        db.row_factory = sqlite3.Row
        db.executescript("""
        CREATE TABLE IF NOT EXISTS settings (
          profile TEXT, key TEXT, value TEXT NOT NULL, PRIMARY KEY(profile,key));
        CREATE TABLE IF NOT EXISTS proposals (
          id TEXT PRIMARY KEY, profile TEXT NOT NULL, key TEXT NOT NULL,
          baseline TEXT NOT NULL, proposed TEXT NOT NULL, evidence TEXT NOT NULL,
          status TEXT NOT NULL, created TEXT DEFAULT CURRENT_TIMESTAMP, decided TEXT);
        """)
        db.execute("BEGIN IMMEDIATE")
        yield db


def profile_name(name):
    require(
        string(name).strip() == name and name and len(name) <= 80, "提出先名が不正です"
    )
    return name


def _own(db, profile):
    return {
        k: json.loads(v)
        for k, v in db.execute(
            "SELECT key,value FROM settings WHERE profile=?", (profile,)
        )
    }


def effective(db, profile):
    common = _own(db, "default")
    return common | _own(db, profile)


def read_profile(profile="default"):
    profile_name(profile)
    if profile == "default" and not location().exists():
        return {}
    with transaction() as db:
        if profile != "default":
            exists = db.execute(
                "SELECT 1 FROM proposals WHERE profile=?", (profile,)
            ).fetchone()
            require(exists, f"未登録の提出先 {profile}")
        return effective(db, profile)


def baseline(db, profile, key):
    local = _own(db, profile)
    inherited = _own(db, "default") if profile != "default" else {}
    return {"local": local.get(key), "inherited": inherited.get(key)}


def present(row):
    previous = json.loads(row["baseline"])
    value = json.loads(row["proposed"])
    evidence = json.loads(row["evidence"])
    return {
        "id": row["id"],
        "profile": row["profile"],
        "key": row["key"],
        "before": previous["local"]
        if previous["local"] is not None
        else previous["inherited"],
        "after": value if value is not None else previous["inherited"],
        "remove_override": value is None,
        "observations": len(evidence),
        "evidence": evidence,
        "status": row["status"],
        "created": row["created"],
        "decided": row["decided"],
    }


def propose(profile, changes, reason):
    """Stage one independent decision per key. Repeated evidence is deduplicated."""
    profile_name(profile)
    require(
        isinstance(changes, dict) and changes,
        "設定差分は空でないJSONオブジェクトを指定してください",
    )
    require(string(reason).strip(), "根拠を指定してください")
    results = []
    with transaction() as db:
        for key, value in changes.items():
            check_setting(key, value)
            base = baseline(db, profile, key)
            if base["local"] == value:
                continue
            encoded = json.dumps(value, ensure_ascii=False)
            old = json.dumps(base, ensure_ascii=False)
            row = db.execute(
                """SELECT * FROM proposals WHERE profile=? AND key=? AND
                baseline=? AND proposed=? AND status='pending'""",
                (profile, key, old, encoded),
            ).fetchone()
            if row:
                uid = row["id"]
                evidence = json.loads(row["evidence"])
                if reason not in evidence:
                    evidence.append(reason)
                    db.execute(
                        "UPDATE proposals SET evidence=? WHERE id=?",
                        (json.dumps(evidence), uid),
                    )
            else:
                uid = uuid.uuid4().hex[:16]
                db.execute(
                    """INSERT INTO proposals(id,profile,key,baseline,proposed,evidence,status)
                    VALUES(?,?,?,?,?,?,'pending')""",
                    (uid, profile, key, old, encoded, json.dumps([reason])),
                )
            results.append(
                present(
                    db.execute("SELECT * FROM proposals WHERE id=?", (uid,)).fetchone()
                )
            )
    return results


def decisions(profile, include_closed=False):
    profile_name(profile)
    with transaction() as db:
        rows = db.execute(
            "SELECT * FROM proposals WHERE profile=? ORDER BY rowid", (profile,)
        )
        return [present(r) for r in rows if include_closed or r["status"] == "pending"]


def decide(profile, uid, approve):
    profile_name(profile)
    with transaction() as db:
        row = db.execute(
            "SELECT * FROM proposals WHERE profile=? AND id=? AND status='pending'",
            (profile, uid),
        ).fetchone()
        require(row is not None, "対象の提出先に未決の候補がありません")
        key = row["key"]
        if approve:
            require(
                json.loads(row["baseline"]) == baseline(db, profile, key),
                "提案後に設定が変わりました。変更内容を再確認してください",
            )
            value = json.loads(row["proposed"])
            check_setting(key, value)
            if value is None:
                db.execute(
                    "DELETE FROM settings WHERE profile=? AND key=?", (profile, key)
                )
            else:
                db.execute(
                    "INSERT OR REPLACE INTO settings VALUES(?,?,?)",
                    (profile, key, row["proposed"]),
                )
        status = "approved" if approve else "rejected"
        db.execute(
            "UPDATE proposals SET status=?,decided=CURRENT_TIMESTAMP WHERE id=?",
            (status, uid),
        )
        return {
            "id": uid,
            "profile": profile,
            "status": status,
            "settings": effective(db, profile),
        }


def profiles():
    with transaction() as db:
        return sorted(
            {"default"}
            | {r[0] for r in db.execute("SELECT DISTINCT profile FROM proposals")}
        )
