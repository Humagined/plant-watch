"""What the README promises, held to by tests."""
import ast
import csv
import json
import shutil
import subprocess
import sys
import zipfile
import zlib
from datetime import date
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tests"))
import northfork as nf  # noqa: E402
import definitions  # noqa: E402
import pdftext  # noqa: E402
import report  # noqa: E402
import safeio  # noqa: E402
import sources as S  # noqa: E402
import watch  # noqa: E402
import xlsx_audit as xa  # noqa: E402

DEMO = ROOT / "demo" / "northfork-precision"
NETWORK = {"socket", "ssl", "http", "urllib", "ftplib", "smtplib", "poplib", "imaplib", "telnetlib", "xmlrpc", "asyncio",
           "requests", "httpx", "aiohttp", "webbrowser", "subprocess", "ctypes", "multiprocessing", "importlib", "pty"}


def digests(folder):
    import hashlib
    return {p.relative_to(folder).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
            for p in sorted(folder.rglob("*")) if p.is_file()}


@pytest.fixture
def demo(tmp_path):
    base = tmp_path / "shop"
    shutil.copytree(DEMO, base)
    cfg = S.load_config(nf.config(base, base / "plant"))
    state = tmp_path / "work" / "plant-watch" / "state"
    state.mkdir(parents=True)
    shutil.copy(ROOT / "tests" / "fixtures" / "northfork_dictionary.json", state / "dictionary.json")
    nf.read_reports(base / "plant", state)
    return base, cfg, state


def test_the_shipped_code_imports_nothing_that_can_reach_a_network_or_start_a_program():
    for f in (ROOT / "plugin" / "scripts").glob("*.py"):
        for node in ast.walk(ast.parse(f.read_text(encoding="utf-8"))):
            names = [a.name for a in node.names] if isinstance(node, ast.Import) else \
                [node.module or ""] if isinstance(node, ast.ImportFrom) else []
            assert not {n.split(".")[0] for n in names} & NETWORK, f
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
                assert node.func.id not in ("eval", "exec", "__import__", "compile"), f


def test_a_full_run_on_the_demo_changes_no_source_and_ends_with_the_booking_line(demo, tmp_path):
    base, cfg, state = demo
    before = digests(base)
    watch.run(cfg, state, date(2026, 11, 25))
    out = state.parent
    report.render(cfg, state, out / "r.html", str(out / "r.pdf"))
    r = watch.export(state, out / "findings.csv")
    assert {k: v for k, v in digests(base).items() if k in before} == before
    assert r["count"] == 39 and r["definitions"] == 3 and r["problems"] == []
    assert "tesserex" not in json.dumps(r).lower()
    line = ("Found mismatches? Book a free 30-minute working session to walk through them: "
            "https://www.humagined.ai/book (through January 31, 2027).")
    import re
    assert line in re.sub(r"<[^>]+>", "", (out / "r.html").read_text(encoding="utf-8"))
    pages = pdftext.pages(out / "r.pdf")
    assert line in " ".join(" ".join(p) for p in pages[-2:] if p).replace("  ", " ")
    doc = json.loads((out / "plant-watch-definitions.json").read_text(encoding="utf-8"))
    assert doc["format"] == definitions.FORMAT and {d["key"] for d in doc["definitions"]} == {"downtime", "scrap", "good"}


def test_the_stale_report_is_found_whatever_the_file_time(demo):
    import os
    base, cfg, state = demo
    os.utime(base / "linked" / "daily_production_summary.xlsx")
    watch.run(cfg, state, date(2026, 11, 25))
    import ledger
    assert any(e["kind"] == "stale_link" for e in ledger.load(state).values())


def test_results_never_land_on_the_plants_files(demo, tmp_path):
    base, cfg, state = demo
    watch.run(cfg, state, date(2026, 11, 25))
    items = base / "plant" / "erp" / "items.csv"
    for target in (items, base / "plant" / "new.csv", base / "plant" / "erp" / ".." / "x.csv"):
        with pytest.raises(safeio.Refused):
            watch.export(state, target)
    with pytest.raises(safeio.Refused):
        report.render(cfg, state, items)
    with pytest.raises(safeio.Refused):
        report.render(cfg, state, base / "linked" / "daily_production_summary.xlsx")
    with pytest.raises(safeio.Refused):
        watch.run(cfg, base / "plant" / "exports" / "state")
    try:
        (tmp_path / "link.csv").symlink_to(items)
    except OSError:
        return
    with pytest.raises(safeio.Refused):
        watch.export(state, tmp_path / "link.csv")


def test_someone_elses_file_and_an_edited_export_are_not_replaced(demo):
    _, cfg, state = demo
    watch.run(cfg, state, date(2026, 11, 25))
    out = state.parent
    (out / "mine.csv").write_text("notes", encoding="utf-8")
    with pytest.raises(safeio.Refused):
        watch.export(state, out / "mine.csv")
    watch.export(state, out / "f.csv")
    watch.export(state, out / "f.csv")                        # unchanged: replaced
    (out / "f.csv").write_text("my edits", encoding="utf-8")
    with pytest.raises(safeio.Refused):
        watch.export(state, out / "f.csv")


def test_a_plant_watch_folder_inside_the_plant_folder_is_allowed(demo):
    base, cfg, _ = demo
    state = base / "plant" / "plant-watch" / "state"
    watch.run(cfg, state, date(2026, 11, 25))
    assert watch.export(state, base / "plant" / "plant-watch" / "f.csv")["ok"]
    assert not any("plant-watch" in g["pattern"] for g in watch.scan(base / "plant")["groups"])


def test_the_csv_holds_nothing_a_spreadsheet_would_run(demo):
    _, cfg, state = demo
    watch.run(cfg, state, date(2026, 11, 25))
    out = state.parent / "f.csv"
    watch.export(state, out)
    cells = [v for r in csv.DictReader(out.open(encoding="utf-8-sig", newline="")) for v in r.values() if v]
    assert any(v.startswith("'=") for v in cells)
    assert not [v for v in cells if v[0] in "=+@\t\r" or (v[0] == "-" and not v[1:].replace(".", "").isdigit())]


@pytest.mark.parametrize("pattern", ["../outside/*.csv", "/etc/hosts", "a/../../x.csv", "C:\\x.csv", "..\\x.csv"])
def test_a_source_pattern_stays_in_the_plant_folder(tmp_path, pattern):
    with pytest.raises(safeio.Refused):
        S.files_for({"folder": str(tmp_path)}, {"id": "s", "glob": pattern})


def test_hostile_files_are_refused_not_unpacked(tmp_path, monkeypatch):
    monkeypatch.setattr(safeio, "MAX_PART", 1000)
    book = tmp_path / "b.xlsx"
    with zipfile.ZipFile(book, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/_rels/workbook.xml.rels", "x" * 5000)
    with pytest.raises(safeio.Refused):
        xa.Workbook(book)
    with zipfile.ZipFile(book, "w") as z:
        z.writestr("xl/_rels/workbook.xml.rels", "<!DOCTYPE l [<!ENTITY a 'b'>]><l>&a;</l>")
    with pytest.raises(safeio.Refused):
        xa.Workbook(book)
    monkeypatch.setattr(safeio, "MAX_PDF_STREAM", 1000)
    pdf = tmp_path / "b.pdf"
    pdf.write_bytes(b"1 0 obj<</Type /Page /Contents 2 0 R>>endobj 2 0 obj<</Filter /FlateDecode>>stream\n"
                    + zlib.compress(b"0" * 50000) + b"\nendstream endobj")
    assert pdftext.pages(pdf) == [None]


def test_the_package(tmp_path):
    sys.path.insert(0, str(ROOT / "build"))
    import package
    z = package.build(tmp_path / "plant-watch.zip")
    names = zipfile.ZipFile(z).namelist()
    assert ".claude-plugin/plugin.json" in names and "LICENSE" in names and "NOTICE" in names
    assert "demo/northfork-precision/plant/erp/items.csv" in names
    assert not any(n.startswith(("tests/", "build/", ".github/")) or "__pycache__" in n for n in names)
    assert package.build(tmp_path / "again.zip").read_bytes() == z.read_bytes()


def test_user_facing_words():
    files = [p for d in ("plugin", "demo") for p in (ROOT / d).rglob("*")
             if p.suffix in (".md", ".json", ".py", ".csv")] + [ROOT / "README.md", ROOT / "SECURITY.md"]
    for p in files:
        t = p.read_text(encoding="utf-8").lower()
        assert "training" not in t and "transformation" not in t, p
        if p.name not in ("pdfmini.py", "pdftext.py"):
            assert "\u2014" not in t, p


def test_command_line_refusal_is_plain_json(tmp_path):
    (tmp_path / "s.json").write_text(json.dumps({"folder": str(tmp_path), "sources": [{"id": "x", "kind": "rows", "glob": "../*"}]}), encoding="utf-8")
    r = subprocess.run([sys.executable, str(ROOT / "plugin" / "scripts" / "watch.py"), "inventory", "--config", str(tmp_path / "s.json")],
                       capture_output=True, text=True)
    assert r.returncode == 1 and json.loads(r.stdout)["ok"] is False


BLANKET = r"\b(all|every|everything|everywhere|always|never|nothing|complete|completely|comprehensive|fully|guaranteed?)\b"


def test_copy_makes_no_blanket_claims(demo):
    """People-facing text says what was read and what wasn't. (Instructions to Claude in the skills may say 'never'.)"""
    import re
    _, cfg, state = demo
    for p in (ROOT / "README.md", ROOT / "SECURITY.md", DEMO / "README.md", ROOT / "plugin" / "README.md", ROOT / "guide" / "setup-guide.html",
              ROOT / "plugin" / ".claude-plugin" / "plugin.json", ROOT / "plugin" / "data" / "use_cases.json"):
        # The readiness question asks about "all"; it claims nothing.
        text = p.read_text(encoding="utf-8").replace("Are all of your definitions agreed upon?", "")
        assert not re.findall(BLANKET, text, re.I), p
    for p in (ROOT / "plugin" / "skills").glob("*/SKILL.md"):
        desc = re.search(r"^description:(.*)$", p.read_text(encoding="utf-8"), re.M).group(1)
        assert not re.findall(BLANKET, desc, re.I), p
    watch.run(cfg, state, date(2026, 11, 25))
    out = state.parent / "r.html"
    report.render(cfg, state, out)
    own = re.sub(r"<style.*?</style>|<[^>]+>", " ", out.read_text(encoding="utf-8"), flags=re.S)
    assert "Excel audit, by workbook" in own


def test_scan_says_what_it_can_and_cannot_read(tmp_path):
    (tmp_path / "a.csv").write_text("x\n1\n", encoding="utf-8")
    (tmp_path / "notes.docx").write_bytes(b"x")
    (tmp_path / "bad.xlsx").write_bytes(b"not a workbook")
    r = watch.scan(tmp_path)
    assert (r["files"], r["can_read"], r["can_read_by_type"]) == (3, 1, {"csv": 1})
    assert {n["pattern"] for n in r["not_read"]} == {"notes.docx", "bad.xlsx"}


def test_readiness_is_worked_out_from_the_findings(demo):
    base, cfg, state = demo
    r = watch.run(cfg, state, date(2026, 11, 25))["readiness"]
    by = {c["key"]: c for c in r["checks"]}
    assert r["measured"] == 5 and 0 <= r["score"] <= 100
    assert by["records"]["total"] - by["records"]["good"] == 67          # 66 drifted and one transposed
    assert 0 < by["meaning"]["share"] < 1 and 0 < by["reports"]["share"] < 1 and by["sources"]["share"] < 1 and len(by["sources"]["parts"]) == 2
    report.render(cfg, state, state.parent / "r.html", str(state.parent / "r.pdf"))
    html = (state.parent / "r.html").read_text(encoding="utf-8")
    assert "Are you ready for AI agents?" in html and f"<b>{r['score']}</b>" in html
    assert "knowledge graph readiness" in " ".join(" ".join(p) for p in pdftext.pages(state.parent / "r.pdf") if p)


def test_readiness_needs_enough_to_measure_and_one_weak_check_holds_it_back():
    import readiness
    r = readiness.assess({"sources": [], "folder": ""}, [], [], {}, 0)
    assert r["score"] is None and r["measured"] == 0
    facts = [{"source": s, "downtime": 1.0, "key": None} for s in ("a", "b")]
    cfg = {"folder": "/nowhere-plant-watch", "sources": [{"id": "a", "kind": "rows"}, {"id": "b", "kind": "rows"},
                                                        {"id": "l", "kind": "link", "label": "Pack"}]}
    r = readiness.assess(cfg, facts, [], {}, 100)                          # no owners: that check is zero
    assert r["measured"] == 4 and r["score"] == 64 and r["band"] == "Getting there" and r["next"] == ["owners"]
    owned = {"metrics": {"downtime": {"status": "confirmed", "owner": {"name": "Pat Lee"}}}}
    assert readiness.assess(cfg, facts, [], owned, 100)["score"] == 100


def test_an_export_that_cannot_be_read_is_reported_and_counted_not_a_crash(demo):
    base, cfg, state = demo
    before = {c["key"]: c for c in watch.run(cfg, state, date(2026, 11, 25))["readiness"]["checks"]}["sources"]
    ex = base / "plant" / "exports"
    (ex / "mes_production_output_2026-11-24.csv").write_text("production_day,shift\n", encoding="utf-8")      # no rows
    good = ex / "mes_downtime_events_2026-11-24.csv"
    good.write_bytes(good.read_text(encoding="utf-8").replace("Broken end mill", "Temp 40\u00b0").encode("cp1252"))  # Excel on Windows
    (base / "plant" / "spreadsheets" / "supervisor_shift_log_Nov.xlsx").write_bytes(b"not a workbook")
    r = watch.run(cfg, state, date(2026, 11, 25))
    import ledger
    kinds = [e["kind"] for e in ledger.load(state).values() if e["active"]]
    assert kinds.count("source_unreadable") == 1 and "workbook_unreadable" in kinds
    after = {c["key"]: c for c in r["readiness"]["checks"]}["sources"]
    assert after["parts"][-1]["good"] < before["parts"][-1]["good"]
    report.render(cfg, state, state.parent / "r.html", str(state.parent / "r.pdf"))


def test_the_plugin_folder_stands_alone_and_holds_only_what_ships():
    import subprocess as sp
    names = sp.run(["git", "ls-files", "plugin"], cwd=ROOT, capture_output=True, text=True, check=True).stdout.split()
    kinds = {Path(n).suffix for n in names}
    assert kinds <= {".md", ".json", ".py", ".png", ""}, kinds
    assert not any(p in n for n in names for p in ("/tests/", "/bin/", "/hooks/", ".github", "requirements"))
    assert not [n for n in names if (ROOT / n).read_bytes().startswith(b"#!")]
    for f in ("LICENSE", "NOTICE"):
        assert (ROOT / f).read_bytes() == (ROOT / "plugin" / f).read_bytes()
    for n in names:
        if n.endswith(".py"):
            text = (ROOT / n).read_text(encoding="utf-8")
            assert not any(x in text for x in (".ttf", ".jpg", ".png", "base64")), n
            assert "environ" not in text and "getenv" not in text, n
