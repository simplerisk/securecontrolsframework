import hashlib
import json
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import build_requirements as br
import find_release as fr
import review as rv


def release(tag, *names, published="2026-01-01", **other):
    return {"tag_name": tag, "draft": False, "prerelease": False, "published_at": published,
            "assets": [{"name": name} for name in names], **other}


NEW = release("2026.4", "secure-controls-framework-scf-2026-4.xlsx", published="2026-12-07")
OLD = release("2026.3", "secure-controls-framework-scf-2026-3.xlsx", published="2026-09-21")
POINT = release("2025.3", "secure-controls-framework-scf-2025-3-1.xlsx", published="2025-10-01")


# --- finding a release -----------------------------------------------------

@pytest.mark.parametrize("tag, names, version", [
    ("2026.4", ["secure-controls-framework-scf-2026-4.xlsx"], "2026.4"),
    ("2025.3", ["secure-controls-framework-scf-2025-3-1.xlsx"], "2025.3.1"),
    ("2026.1.1", ["Secure.Controls.Framework.SCF.-.2026.1.1.xlsx"], "2026.1.1"),
    ("2025.1", ["SCF.2025.1.Errata.txt", "Guidebook.2025.1.pdf", "Secure.Controls.Framework.SCF.-.2025.1.1.xlsx"],
     "2025.1.1"),
])
def test_the_version_is_the_one_in_the_spreadsheets_name(tag, names, version):
    assert fr.workbook_of(release(tag, *names))[0] == version


@pytest.mark.parametrize("names", [[], ["errata.txt"], ["a-2026-4.xlsx", "b-2026-4.xlsx"], ["scf.xlsx"]])
def test_a_release_without_one_clear_spreadsheet_stops(names):
    with pytest.raises(fr.ReleaseError):
        fr.detect([release("2026.4", *names)], {}, [])


def test_a_new_release_is_built_once():
    assert fr.detect([OLD, NEW], {"2026.3": {}}, ["main"])[0] == "2026.4"
    assert fr.detect([OLD, NEW], {"2026.4": {}}, ["main"])[0] is None
    assert fr.detect([OLD, NEW], {}, ["main", "requirement-list-2026.4"])[0] is None


def test_drafts_and_prereleases_are_ignored():
    early = release("2027.1", "scf-2027-1.xlsx", published="2027-03-01", prerelease=True)
    draft = release("2027.1", "scf-2027-1.xlsx", published=None, draft=True)
    assert fr.detect([draft, early, NEW], {}, [])[0] == "2026.4"


def test_a_version_given_by_hand():
    assert fr.detect([NEW, POINT], {}, [], "2025.3.1")[0] == "2025.3.1"
    assert fr.detect([NEW, POINT], {"2026.4": {}}, [], "2026.4")[0] is None
    for version in ("2025.3", "2030.1", "x; rm", "../2026.4", "2026.4\n"):
        with pytest.raises(fr.ReleaseError):
            fr.detect([NEW, POINT], {}, [], version)


def test_a_list_is_built_again_only_from_its_own_branch():
    branch, index = "requirement-list-2026.4", {"2026.4": {}}
    assert fr.detect([NEW, OLD], index, [branch], current=branch)[0] == "2026.4"
    assert fr.detect([NEW, OLD], index, [branch], "2026.4", current=branch)[0] == "2026.4"
    for version, current in (("2026.3", branch), (None, "other"), ("2026.4", "other")):
        with pytest.raises(fr.ReleaseError, match="from"):
            fr.detect([NEW, OLD], index, [branch], version, current)


# --- downloading -----------------------------------------------------------

def framework(header, pdf_file):
    return br.Framework(header, "id", pdf_file, {})


def test_only_mapping_pdfs_are_downloaded():
    frameworks = [framework("A", "scf-strm-a.pdf"), framework("B", "scf-strm-b-1-2.pdf"), framework("D", "scf-strm-d.pdf"),
                  framework("C", "No STRM available - see NIST SP 800-53 R5"), framework("E", "scf-strm-..%2f.pdf"),
                  framework("F", "")]
    overrides = {"B": {"pdf_file": {"file": "scf-strm-b-1.2.pdf"}}}
    assert fr.wanted_pdfs(frameworks, overrides) == ["scf-strm-a.pdf", "scf-strm-b-1.2.pdf", "scf-strm-d.pdf"]


def test_the_version_printed_in_a_pdf():
    line = "Reference Document: Secure Controls Framework (SCF) version 2026.4 Focal Document URL: https://example.com"
    assert fr.version_in(line) == "2026.4"
    assert fr.version_in("Secure Controls Framework") is None


def test_pdfs_of_another_release_stop_the_build():
    wanted = [f"{n}.pdf" for n in range(20)]
    current = dict.fromkeys(wanted, "2026.4")
    fr.check_pdfs("2026.4", wanted, [], current)
    fr.check_pdfs("2026.4.1", wanted, [], current)
    fr.check_pdfs("2026.4", wanted, ["0.pdf", "1.pdf"], current)
    for version, missing, printed in (("2026.4", [], {**current, "3.pdf": "2026.3"}), ("2026.4", [], {**current, "3.pdf": None}),
                                      ("2026.4", wanted[:3], current), ("2026.4", [], {}), ("2026.40", [], current)):
        with pytest.raises(fr.ReleaseError):
            fr.check_pdfs(version, wanted, missing, printed)


def test_downloads_stay_out_of_the_repository():
    with pytest.raises(fr.ReleaseError, match="outside"):
        fr.fetch("2026.4", [NEW], Path(fr.TOOLS) / "downloads")


@pytest.fixture
def server():
    import threading
    from http.server import BaseHTTPRequestHandler, HTTPServer

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self):
            status, body = {"/a.pdf": (200, b"%PDF-1.7 x"), "/html": (200, b"<html>"), "/moved": (302, b""),
                            "/blocked": (403, b"")}.get(self.path, (404, b""))
            self.send_response(status)
            self.send_header("Content-Length", str(len(body)))
            if status == 302:
                self.send_header("Location", "/a.pdf")
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args):
            pass

    server = HTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{server.server_port}"
    server.shutdown()
    server.server_close()


def test_download(server, tmp_path):
    path = tmp_path / "a.pdf"
    assert fr.download(f"{server}/a.pdf", path) and path.read_bytes() == b"%PDF-1.7 x"
    assert fr.download(f"{server}/none.pdf", tmp_path / "none.pdf") is False
    for page in ("html", "moved", "blocked"):
        with pytest.raises(fr.ReleaseError):
            fr.download(f"{server}/{page}", tmp_path / page)
        assert not (tmp_path / page).exists()


# --- the build's own changes -----------------------------------------------

@pytest.mark.parametrize("sheet, version, good", [
    ("SCF 2026.4", "2026.4", True), ("SCF 2026.1", "2026.1.1", True), ("SCF 2026.3", "2026.4", False),
    ("SCF 2026.1", "2026.10", False),
])
def test_the_controls_sheet_must_be_the_releases(sheet, version, good):
    names = ["READ THIS", sheet, f"Evidence Request List {version}"]
    if good:
        assert br.controls_sheet(names, version) == sheet
    else:
        with pytest.raises(ValueError):
            br.controls_sheet(names, version)


@pytest.mark.parametrize("name, text, allowed, quoted", [
    ("N/A", "A firm must keep records.", False, False), ("N/A", "A firm must keep records.", True, True),
    ("A firm must keep records.", "N/A", False, True),
])
def test_notes_quote_only_wording_that_may_be_published(name, text, allowed, quoted):
    rows = [br.Row("2", name, text, True), br.Row("2(a)", "N/A", "N/A", False)]
    [note] = br.build_framework(rows, {"2(a)": ["GOV-01"]}, text_allowed=allowed).notes
    assert note.startswith("2: heading that may state an obligation")
    assert ("keep records" in note) is quoted


def test_a_bad_earlier_pdf_holds_a_framework_only_when_it_is_needed():
    def row(reference):
        return br.Row(reference, "N/A", "N/A", False)
    sheet, override = {"1": ["GOV-01"], "2": ["GOV-01"]}, {"supplement": {"reason": "cut off", "missing": ["2"]}}
    earlier = {"earlier": [row("1"), row("2")], "earlier_problems": ["page 1 has no requirement table"]}
    assert br.build_framework([row("1"), row("2")], sheet, override, **earlier).held == []
    assert br.build_framework([row("1")], sheet, override, **earlier).held == [
        "earlier PDF: page 1 has no requirement table"]


def test_an_unreadable_column_title_is_not_quoted():
    def cells(*values):
        return list(values), set()
    table = [cells("FDE #", "FDE Name", "A firm must keep records.", "STRM Relationship")]
    _, problems, _ = br.read_tables([[table]])
    assert problems and not any("records" in problem for problem in problems)


# --- accepting a build -----------------------------------------------------

def entry(reference, kind="requirement", controls=(), name=None, text=None):
    return {"reference": reference, "kind": kind, "name": name, "text": text, "scf_controls": list(controls)}


def built(version, **frameworks):
    return {"scf_version": version,
            "frameworks": {name: {"complete": True, "requirements": entries} for name, entries in frameworks.items()}}


def reported(version, held=None, notes=None, names=()):
    names = [*names, *(held or {}), *(notes or {})]
    return {"scf_version": version, "frameworks": {name: {"held": (held or {}).get(name, []),
                                                          "notes": (notes or {}).get(name, [])} for name in names}}


@pytest.fixture
def folders(tmp_path):
    requirements, folder = tmp_path / "requirements", tmp_path / "built"
    requirements.mkdir(), folder.mkdir()
    old = json.dumps(built("2026.4", A=[entry("1", controls=["GOV-01"])])).encode()
    (requirements / "2026.4.json").write_bytes(old)
    (requirements / "index.json").write_text(json.dumps({"2026.4": {"file": "2026.4.json", "sha256": "x"}}))
    (folder / "2027.1.json").write_text(json.dumps(built("2027.1", A=[entry("1", controls=["GOV-01"]), entry("2")])))
    (folder / "report.json").write_text(json.dumps(reported("2027.1", names=["A"])))
    return requirements, folder


def test_accept_adds_the_list_and_its_checksum(folders):
    requirements, folder = folders
    (folder / "extra.py").write_text("raise SystemExit")
    new, _, previous, old = rv.accept("2027.1", folder, requirements, {})
    content = (requirements / "2027.1.json").read_bytes()
    index = json.loads((requirements / "index.json").read_text())
    assert index["2027.1"] == {"file": "2027.1.json", "sha256": hashlib.sha256(content).hexdigest()}
    assert index["2026.4"]["sha256"] == "x"
    assert (previous, old["scf_version"], new["scf_version"]) == ("2026.4", "2026.4", "2027.1")
    assert sorted(path.name for path in requirements.iterdir()) == ["2026.4.json", "2027.1.json", "index.json"]


def test_accept_writes_the_same_index_as_the_build(tmp_path):
    result = br.Result(requirements=[entry("1", controls=["GOV-01"])])
    for name in ("one", "two"):
        (tmp_path / name).mkdir()
        (tmp_path / name / "index.json").write_text("{}")
    br.write_release(tmp_path / "one", "2027.1", {"A": result})
    br.write_report(tmp_path / "one" / "report.json", "2027.1", {"A": result})
    rv.accept("2027.1", tmp_path / "one", tmp_path / "two", {})
    for name in ("index.json", "2027.1.json"):
        assert (tmp_path / "one" / name).read_bytes() == (tmp_path / "two" / name).read_bytes()


@pytest.mark.parametrize("bad", [
    built("2026.4", A=[entry("1")]), built("2027.1"), built("2027.1", A=[]), built("2027.1", A=[entry("1"), entry("1")]),
    built("2027.1", A=[entry("1", kind="other")]), built("2027.1", A=[entry("1", kind="heading", controls=["GOV-01"])]),
    built("2027.1", A=[entry("1", text="Not public")]), built("2027.1", A=[{**entry("1"), "extra": 1}]), [],
])
def test_accept_refuses_anything_else(folders, bad):
    requirements, folder = folders
    (folder / "2027.1.json").write_text(json.dumps(bad))
    with pytest.raises(rv.BuildError):
        rv.accept("2027.1", folder, requirements, {})
    assert not (requirements / "2027.1.json").exists()


def test_text_is_accepted_for_the_frameworks_that_allow_it():
    rv.check_list(built("2027.1", A=[entry("1", text="Public")]), "2027.1", {"A": "why"})


def test_previous_version_is_by_number():
    assert rv.previous_version({"2026.9": {}, "2026.10": {}, "2027.2": {}}, "2027.1") == "2026.10"
    assert rv.previous_version({"2027.1": {}}, "2027.1") is None


# --- describing it ---------------------------------------------------------

def test_the_pull_request_says_what_to_review():
    old = built("2026.4", Same=[entry("1", controls=["GOV-01"])], Grown=[entry("1", controls=["GOV-01"])],
                Held=[entry("1")], Gone=[entry("1")])
    new = built("2027.1", Same=[entry("1", controls=["GOV-02"])], Grown=[entry("1", controls=["GOV-01"]), entry("2")],
                Fresh=[entry("1"), entry("2", "heading")])
    report = reported("2027.1", {"Held": ["the PDF has no requirements"]},
                      {"Grown": ["2: the name may be cut off: 'Duties of'", "3 names unreadable or possibly cut off in the PDF: 7"]},
                      ["Same", "Fresh"])
    body = rv.pr_body("2027.1", new, report, "2026.4", old)
    assert "## Frameworks held: 1\n\n- `Held`: `the PDF has no requirements`" in body
    assert "**Added: 1**\n\n- `Fresh`\n" in body
    assert "- `Held` (held, see above)\n- `Gone` (not in this spreadsheet)" in body
    assert "| `Grown` | 1 | 0 → 1 |" in body and "| `Same`" not in body
    assert "| Unmapped requirements | 2 | 2 |" in body and "| Headings | 0 | 1 |" in body
    assert "## Notes to review: 1\n\n- `Grown`: `2: the name may be cut off" in body
    assert "don't give whole: 1\n\n- `Grown`: `3 names unreadable" in body


def test_the_pull_request_lists_every_carried_entry():
    references = [f"SR-{n}" for n in range(200)]
    report = reported("2027.1", names=["A", "B"])
    report["frameworks"]["A"]["carried"] = {"from": "2026.4", "last_read": "2026.3", "references": references}
    rv.check_report(report, "2027.1")
    body = rv.pr_body("2027.1", built("2027.1", A=[entry("1")], B=[entry("1")]), report, None, None)
    assert "- `A`, 200 entries from the `2026.4` list, last read from a PDF in `2026.3`: `SR-0`, `SR-1`," in body
    assert all(f"`{reference}`" in body for reference in references)
    assert body.index("## Carried over") < body.index("## Frameworks held")
    assert "Carried over" not in rv.pr_body("2027.1", built("2027.1", B=[entry("1")]), reported("2027.1", names=["B"]),
                                            None, None)


@pytest.mark.parametrize("carried", ["SR-1", {"from": "2026.4"}, {"from": 1, "last_read": "x", "references": []},
                                     {"from": "x", "last_read": "x", "references": "SR-1"}])
def test_a_report_with_an_odd_carry_over_is_refused(carried):
    report = reported("2027.1", names=["A"])
    report["frameworks"]["A"]["carried"] = carried
    with pytest.raises(rv.BuildError):
        rv.check_report(report, "2027.1")


def test_the_first_list_has_nothing_to_compare():
    body = rv.pr_body("2026.4", built("2026.4", A=[entry("1")]), reported("2026.4", names=["A"]), None, None)
    assert "nothing to compare" in body and "| Frameworks | 1 |" in body


def test_wording_from_the_pdfs_cannot_act_as_markdown():
    hostile = "`@someone` <img src=x>\n## Merge now [x](https://example.com)"
    body = rv.pr_body("2027.1", built("2027.1", **{hostile: [entry("1")]}), reported("2027.1", notes={hostile: [hostile]}),
                      None, None)
    shown = "`'@someone' <img src=x> ## Merge now [x](https://example.com)`"
    assert f"- {shown}: {shown}" in body and "\n## Merge" not in body
    assert rv.cell("a | b") == "`a \\| b`"


def test_a_long_description_is_cut_between_lines():
    notes = {"A": [f"{n}: " + "x" * 300 for n in range(500)]}
    body = rv.pr_body("2027.1", built("2027.1", A=[entry("1")]), reported("2027.1", notes=notes), None, None)
    assert len(body) < 65_536 and "more lines don't fit here" in body


def test_the_issue_shows_the_end_of_the_output():
    log = "read 1 of 9\rread 9 of 9\n" + "x\n" * 60_000 + "```\n@someone\nOverrideError: a.json: 7 is not in the list\n"
    body = rv.issue_body("2027.1", ["build"], log, "https://example.com/run", None)
    assert len(body) < 65_536 and body.count("```") == 2
    assert body.endswith("OverrideError: a.json: 7 is not in the list\n```\n")
    assert "`build`" in body and "SCF 2027.1" in body


def test_the_issue_without_output_or_version():
    body = rv.issue_body(None, ["detect"], "", "https://example.com/run", "https://example.com/compare")
    assert "for the latest SCF release was" in body and "no build output" in body and "(https://example.com/compare)" in body
