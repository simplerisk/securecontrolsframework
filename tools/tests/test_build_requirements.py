import hashlib
import json
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import build_requirements as br
from build_requirements import Row


def row(reference, name="N/A", text="N/A", unmapped=False):
    return Row(reference, name, text, unmapped)


def gap(reference, name="N/A", text="N/A"):
    return row(reference, name, text, unmapped=True)


def build(rows, sheet, **options):
    return br.build_framework(rows, sheet, **options)


def kinds(result):
    return {r["reference"]: r["kind"] for r in result.requirements}


def references(result):
    return [r["reference"] for r in result.requirements]


def by_reference(result, reference):
    return next(r for r in result.requirements if r["reference"] == reference)


# --- kinds -----------------------------------------------------------------

def test_unmapped_parent_with_sub_items_is_a_heading():
    result = build([gap("4.0"), row("4.1")], {"4.1": ["GOV-01"]})
    assert kinds(result) == {"4.0": "heading", "4.1": "requirement"}

    result = build([gap("§ 164.306(a)"), row("§ 164.306(a)(1)")], {"§ 164.306(a)(1)": ["GOV-01"]})
    assert kinds(result)["§ 164.306(a)"] == "heading"


def test_a_parent_written_with_a_closing_dot():
    result = build([gap("I."), row("I.A"), gap("VII.")], {"I.A": ["GOV-01"]})
    assert kinds(result) == {"I.": "heading", "I.A": "requirement", "VII.": "requirement"}


def test_heading_of_only_unmapped_sub_items():
    result = build([row("3.1"), gap("4"), gap("4.1")], {"3.1": ["GOV-01"]})
    assert kinds(result) == {"3.1": "requirement", "4": "heading", "4.1": "requirement"}


@pytest.mark.parametrize("parent, other", [("1.1", "1.10"), ("35", "35A"), ("AC-1", "AC-10"), ("4.0", "40.1"), ("4.0", "4")])
def test_similar_number_is_not_a_sub_item(parent, other):
    result = build([gap(parent), row(other)], {other: ["GOV-01"]})
    assert kinds(result)[parent] == "requirement"


def test_mapped_parent_stays_a_requirement():
    result = build([row("4.0"), row("4.1")], {"4.0": ["GOV-01"], "4.1": ["GOV-02"]})
    assert kinds(result)["4.0"] == "requirement"


@pytest.mark.parametrize("name, text", [
    ("N/A", "Withdrawn"),
    ("Withdrawn", "Incorporated into 03.01.12."),
    ("Not Allocated", "Withdrawn by NIST."),
    ("Access Control | [Withdrawn: Moved to AC-3]", "N/A"),
])
def test_unmapped_item_marked_withdrawn(name, text):
    result = build([row("AC-01"), gap("AC-13", name, text)], {"AC-01": ["GOV-01"]})
    assert kinds(result)["AC-13"] == "withdrawn"


def test_a_requirement_about_withdrawing_something_is_not_withdrawn():
    result = build([row("1"), gap("64(3)", "Withdrawal of consent", "Consent may be withdrawn by the payer.")],
                   {"1": ["PRI-01"]})
    assert kinds(result)["64(3)"] == "requirement"


@pytest.mark.parametrize("name, text", [
    ("Repealed", "N/A"), ("(Repealed)", "N/A"), ("[Reserved]", "N/A"), ("N/A", "Reserved."), ("Deleted", "N/A"),
    ("Superseded by 1.6.3, 5.2.8 and 5.2.9", "N/A"), ("N/A", "[Repealed].7"), ("N/A", "[Repealed.] 12"),
    ("N/A", "(Deleted by order.)"), ("The Board", "(Repealed: 1/7/2020 - Decree Law - Article 12/3)"),
    ("N/A", "Yearly report. [Repealed]"), ("Duties of the holder [Repealed]", "N/A"),
    ("N/A", "Requirements for yearly reports [Repealed]"),
])
def test_an_unmapped_marker_of_a_removed_entry_is_withdrawn(name, text):
    rows = [row("1"), gap("2", name, text), gap("2(a)")]
    assert kinds(build(rows, {"1": ["GOV-01"]}))["2"] == "withdrawn"
    assert kinds(build([row("1", name, text)], {"1": ["GOV-01"]}))["1"] == "requirement"


@pytest.mark.parametrize("name, text", [
    ("Circulars Repealed", "N/A"), ("Reserved Seating", "N/A"), ("Policy documents and circulars superseded", "N/A"),
    ("N/A", "Deleted accounts must be logged."), ("N/A", "Reserved addresses are blocked."),
    ("N/A", "Superseded by a newer version, the old policy must be archived."),
    ("N/A", "(Repealed rules stay in force until the date of the new order.)"),
    ("Enforcement - penalties - repeal", "N/A"),
    ("N/A", "Old records must be destroyed (deleted)"), ("N/A", "Section 4 is repealed."),
    ("Yearly report", "Repealed by whom"),
    ("N/A", "The holder must keep a register. A register may not be shared. [Repealed]"),
    ("N/A", "Reserved 10 days ahead"), ("N/A", "The firm must keep a log [repealed]"),
    ("N/A", "Each bank shall send a yearly report. [Repealed]"), ("N/A", "No firm may share a list of clients [deleted]"),
])
def test_a_requirement_that_uses_a_marker_word_is_not_withdrawn(name, text):
    assert kinds(build([row("1"), gap("2", name, text)], {"1": ["GOV-01"]}))["2"] == "requirement"


def test_withdrawn_wins_over_heading_but_a_mapping_wins_over_both():
    rows = [gap("AC-13", "N/A", "Withdrawn"), gap("AC-13(01)", "N/A", "Withdrawn"), row("AC-14", "N/A", "Withdrawn")]
    assert kinds(build(rows, {"AC-14": ["IAC-01"]})) == {
        "AC-13": "withdrawn", "AC-13(01)": "withdrawn", "AC-14": "requirement"}


def test_override_keeps_a_control_family_parent_a_requirement():
    rows = [gap("AC-03", "Access Enforcement"), gap("AC-03(07)", "Role-based Access Control"), row("AC-04")]
    sheet = {"AC-04": ["NET-04"]}
    assert kinds(build(rows, sheet))["AC-03"] == "heading"
    override = {"kinds": {"AC-03": {"kind": "requirement", "reason": "A control, not a section title"}}}
    assert kinds(build(rows, sheet, override=override))["AC-03"] == "requirement"


def test_one_override_makes_every_parent_a_requirement():
    rows = [gap("T1496", "Resource Hijacking"), row("T1496.001"), gap("T1583", "N/A", "Withdrawn"), gap("T1583.001"),
            gap("T1584"), gap("T1584.001")]
    override = {"parents": {"kind": "requirement", "reason": "Techniques, not section titles"},
                "kinds": {"T1584": {"kind": "informational", "reason": "x"}}}
    result = kinds(build(rows, {"T1496.001": ["END-01"]}, override=override))
    assert (result["T1496"], result["T1583"], result["T1584"]) == ("requirement", "withdrawn", "informational")


DUTY = "The agency must notify the office. The report must include:"


@pytest.mark.parametrize("name, text", [
    ("N/A", "Upon completion, the contractor must return all information to the customer."),
    ("Notification", DUTY),
    ("Contractors shall keep records.", "N/A"),
    ("N/A", "Institutions should reduce the risks they are exposed to. These measures should include:"),
    ("N/A", "The agency must comply with all requirements in this publication"),
    ("N/A", "The Commission shall adopt guidelines on: End - The guidelines shall be public."),
    ("N/A", "A person shall not use a report unless"), ("N/A", "An agency may not share a report, unless -"),
    ("N/A", "A bank may not combine two forms, except as follows:"),
    ("N/A", "A firm shall not collect health data except:"),
    ("N/A", "No firm may collect a fingerprint unless it first:"),
    ("N/A", "A bank may lend money only if all of these are met:"),
    ("N/A", "A firm may send data abroad only where -"),
    ("N/A", "Data shall only be used in the following situations:"),
    ("N/A", "An agency may share a report only under the following circumstances:"),
    ("N/A", "A person shall not put up a fence near a clinic for the purpose of:"),
    ("N/A", "Calls are prohibited unless the person-"),
    ("N/A", "Firms will report changes in status, including:"), ("N/A", "Firms will report changes in status such as:"),
    ("N/A", "Data shall be erased if:"), ("N/A", "The use is not permitted if-"),
    ("N/A", "Moving the system abroad requires approval."),
    ("N/A", "A firm shall give customers a clear notice that includes:"),
    ("N/A", "The plan must fit the firm, and must include:"),
    ("N/A", "A firm must send its first report no later than:"),
    ("N/A", "All parties shall keep secrets, in particular:"),
    ("N/A", "Authorize access to the files based on:"), ("N/A", "Notify the owner of each file within:"),
    ("N/A", "The body shall refuse the request if any of these requirements is met:"),
    ("N/A", "This duty shall be construed broadly."),
    ("N/A", "It is an offence for a person to sell a stolen list if the person-"),
    ("N/A", "It is an offence for a firm to ask a client for a health file in connection with-"),
    ("N/A", "Include steps for checking new clients, to include, but not be limited to:"),
    ("N/A", "(iv) Have the room ready for the visitor.  As a minimum this will include:"),
    ("N/A", "Develop a plan for outages that"),
    ("N/A", "Keep a record of each file when:"), ("N/A", "(2) Establish procedures to train staff.  The firm will:"),
])
def test_a_heading_that_states_a_complete_obligation_is_noted(name, text):
    result = build([gap("2", name, text), row("2(a)")], {"2(a)": ["GOV-01"]})
    assert kinds(result)["2"] == "heading"
    assert len(result.notes) == 1 and result.notes[0].startswith("2: heading that may state an obligation")
    assert result.requirements[0]["text"] is None


@pytest.mark.parametrize("name, text", [
    ("N/A", "The contractor shall:"), ("N/A", "Members must -"), ("N/A", "A person must not:"),
    ("N/A", "The plan shall include:"), ("N/A", "A person shall not do any of the following:"),
    ("N/A", "This section shall not apply to a person who -"),
    ("N/A", "Nothing here shall be construed to limit a right if:"),
    ("Prohibited uses", "N/A"), ("Review of records.", "N/A"), ("N/A", "Manage accounts by:"),
    ("N/A", "A firm may share data if:"), ("N/A", "The following terms are used in this part:"),
    ("N/A", "It is an offence for a person-"), ("N/A", "Include:"), ("N/A", "Have a plan to:"), ("N/A", "Ensure that:"),
    ("N/A", "It is a defence for a person to prove that-"),
    ("Consent required", "N/A"), ("N/A", "This section describes the scope."), ("N/A", "Personal data shall be"),
    ("N/A", "The plan must include the following"), ("N/A", "This shall not apply in the cases set forth in the following."),
])
def test_a_lead_in_or_title_is_not_noted(name, text):
    assert build([gap("2", name, text), row("2(a)")], {"2(a)": ["GOV-01"]}).notes == []


@pytest.mark.parametrize("parent, item, noted", [
    ("The following uses are prohibited:", "the use of cameras in shops, save for these purposes:", True),
    ("A firm may not:", "the use of cameras in shops, save for these purposes:", True),
    ("The following uses are prohibited:", "N/A", False),
    ("A firm must:", "the use of cameras in shops, save for these purposes:", False),
    ("Prohibited uses", "the use of cameras in shops, save for these purposes:", False),
])
def test_an_item_of_a_ban_is_noted_when_another_item_is_mapped(parent, item, noted):
    rows = [row("5.1", "N/A", parent), row("5.1(a)"), gap("5.1(h)", "N/A", item), gap("5.1(h)(i)")]
    notes = build(rows, {"5.1": ["GOV-01"], "5.1(a)": ["GOV-01"]}).notes
    assert [note.split(":")[0] for note in notes] == (["5.1(h)"] if noted else [])
    assert build(rows, {"5.1": ["GOV-01"]}).notes == []


@pytest.mark.parametrize("cut", ["name", "text"])
def test_the_obligation_note_reads_wording_that_is_not_published(cut):
    cells = {"name": "N/A", "text": "N/A", cut: "The agency must encrypt all files and "}
    rows, _, _ = br.read_tables([[table(data("2", **cells, relationship="No Relationship"), data("2(a)"))]])
    assert getattr(rows[0], cut) is None
    assert any("obligation" in note for note in build(rows, {"2(a)": ["GOV-01"]}).notes)


def test_a_reviewed_heading_is_not_noted_again():
    rows = [gap("2", "N/A", DUTY), row("2(a)"), gap("3", "N/A", DUTY), row("3(a)"), gap("4", "N/A", DUTY), row("4(a)")]
    sheet = {"2(a)": ["GOV-01"], "3(a)": ["GOV-01"], "4(a)": ["GOV-01"]}
    override = {"headings": {"2": "Its sub-items repeat the duty"},
                "kinds": {"3": {"kind": "requirement", "reason": "Its own duty"}}}
    result = build(rows, sheet, override=override)
    assert (kinds(result)["2"], kinds(result)["3"]) == ("heading", "requirement")
    assert [note[:2] for note in result.notes] == ["4:"]


@pytest.mark.parametrize("override", [
    {"kinds": {"9.9": {"kind": "informational", "reason": "x"}}},
    {"kinds": {"1.1": {"kind": "informational", "reason": "x"}}},
    {"kinds": {"1.2": {"kind": "scope", "reason": "x"}}},
    {"kinds": {"1.2": {"kind": "informational"}}},
    {"names": {"9.9": {"name": "Gone", "reason": "x"}}},
    {"kind": {}},
    {"headings": {"9.9": "Gone"}},
    {"headings": {"1.2": ""}},
    {"headings": {"1.1": "Mapped now"}},
    {"parents": {"kind": "requirement"}},
    {"parents": {"kind": "scope", "reason": "x"}},
])
def test_an_override_that_cannot_apply_is_an_error(override):
    """Unknown reference, mapped reference, unknown kind, no reason, unknown reference, unknown setting, then headings
    that are gone, unexplained or mapped, and parents."""
    with pytest.raises(br.OverrideError):
        build([row("1.1"), gap("1.2")], {"1.1": ["GOV-01"]}, override=override)


# --- held for review -------------------------------------------------------

def test_held_without_rows():
    result = build([], {"1.1": ["GOV-01"]})
    assert result.held and result.requirements == []


def test_held_when_the_pdf_lacks_a_mapped_reference():
    result = build([row("1.1")], {"1.1": ["GOV-01"], "1.2": ["GOV-02"]})
    assert "1.2" in result.held[0]
    assert result.requirements == []


def test_held_when_the_pdf_says_unmapped_but_the_spreadsheet_maps_it():
    result = build([row("1.1"), gap("1.2")], {"1.1": ["GOV-01"], "1.2": ["GOV-02"]})
    assert "1.2" in result.held[0]


def test_not_held_when_only_one_of_the_rows_says_no_relationship():
    result = build([gap("1.1"), row("1.1")], {"1.1": ["GOV-01"]})
    assert not result.held


def test_held_when_the_pdf_reader_found_a_problem():
    result = build([row("1.1")], {"1.1": ["GOV-01"]}, problems=["page 3 has no requirement table"])
    assert result.held == ["page 3 has no requirement table"]


def test_held_without_spreadsheet_mappings():
    assert build([gap("1.1")], {}).held


# --- incomplete PDFs -------------------------------------------------------

SHORT = [row("SR-1"), row("SR-2"), gap("SR-3"), row("XX-1")]
SHORT_SHEET = {"SR-1": ["A-1"], "SR-2": ["A-2"], "XX-1": ["A-3"], "SR-10": ["A-5", "A-6"], "SR-2(1)": ["A-4"]}


def test_approved_incomplete_framework_gets_missing_references_by_natural_sort():
    override = {"incomplete": {"reason": "PDF is cut off", "missing": ["SR-10", "SR-2(1)"]}}
    result = build(SHORT, SHORT_SHEET, override=override)
    assert not result.held
    assert result.complete is False
    assert references(result) == ["SR-1", "SR-2", "SR-2(1)", "SR-3", "SR-10", "XX-1"]
    assert by_reference(result, "SR-10") == {
        "reference": "SR-10", "kind": "requirement", "name": None, "text": None, "scf_controls": ["A-5", "A-6"]}


def test_approval_covers_only_the_gap_that_was_reviewed():
    override = {"incomplete": {"reason": "PDF is cut off", "missing": ["SR-10"]}}
    assert "SR-2(1)" in build(SHORT, SHORT_SHEET, override=override).held[0]


def test_a_framework_with_every_reference_is_complete():
    assert build([row("1.1")], {"1.1": ["GOV-01"]}).complete is True


SUPPLEMENT = {"supplement": {"reason": "2026.4 PDF is cut off after SR-2", "missing": ["SR-10", "SR-3"]}}
EARLIER = [row("SR-1", "One"), row("SR-2", "Two"), row("SR-10", "Ten"), gap("SR-3", "Three"), row("SR-4", "Four"),
           gap("SR-5", "N/A", "Withdrawn")]


def test_earlier_pdf_supplies_only_what_is_missing_in_its_own_order():
    current = [row("SR-1", "One now"), row("SR-2", "Two")]
    sheet = {"SR-1": ["A-1"], "SR-2": ["A-2"], "SR-3": ["A-3"], "SR-10": ["A-9"]}
    result = build(current, sheet, override=SUPPLEMENT, earlier=EARLIER)
    assert not result.held
    assert result.complete is True
    assert references(result) == ["SR-1", "SR-2", "SR-10", "SR-3", "SR-4", "SR-5"]
    assert by_reference(result, "SR-1")["name"] == "One now"
    assert any("SR-1" in note and "One now" in note for note in result.notes)


def test_mapped_state_comes_from_the_spreadsheet_not_the_earlier_pdf():
    sheet = {"SR-1": ["A-1"], "SR-2": ["A-2"], "SR-3": ["A-3"], "SR-10": ["A-9"]}
    result = build([row("SR-1"), row("SR-2")], sheet, override=SUPPLEMENT, earlier=EARLIER)
    assert by_reference(result, "SR-3")["scf_controls"] == ["A-3"]
    assert by_reference(result, "SR-4")["scf_controls"] == []
    assert kinds(result)["SR-5"] == "withdrawn"


def test_earlier_pdf_is_ignored_without_an_override():
    sheet = {"SR-1": ["A-1"], "SR-10": ["A-9"]}
    assert build([row("SR-1")], sheet, earlier=EARLIER).held


def test_supplement_holds_when_the_two_pdfs_disagree():
    sheet = {"SR-1": ["A-1"], "SR-2": ["A-2"], "SR-3": ["A-3"], "SR-10": ["A-9"]}
    reordered = build([row("SR-2"), row("SR-1")], sheet, override=SUPPLEMENT, earlier=EARLIER)
    renumbered = build([row("SR-1"), row("SR-2"), gap("SR-2.5")], sheet, override=SUPPLEMENT, earlier=EARLIER)
    no_folder = build([row("SR-1"), row("SR-2")], sheet, override=SUPPLEMENT)
    assert "order" in reordered.held[0]
    assert "SR-2.5" in renumbered.held[0]
    assert "earlier" in no_folder.held[0]


def test_supplement_that_still_leaves_a_gap_is_held():
    sheet = {"SR-1": ["A-1"], "SR-3": ["A-3"], "SR-10": ["A-9"], "SR-99": ["A-7"]}
    override = {"supplement": {"reason": "cut off", "missing": ["SR-10", "SR-3", "SR-99"]}}
    assert "SR-99" in build([row("SR-1"), row("SR-2")], sheet, override=override, earlier=EARLIER).held[0]


LISTED = {"supplement": {**SUPPLEMENT["supplement"], "last_read": "2026.3"}}
SHEET = {"SR-1": ["A-1"], "SR-2": ["A-2"], "SR-3": ["A-3"], "SR-10": ["A-9"]}


def published(*entries, complete=True):
    return "2026.4", {"complete": complete, "requirements": [
        {"reference": reference, "kind": kind, "name": name, "text": text, "scf_controls": controls}
        for reference, kind, name, text, controls in entries]}


LIST = published(("SR-1", "requirement", "One", "First.", ["OLD-1"]), ("SR-2", "requirement", "Two", None, ["OLD-2"]),
                 ("SR-10", "requirement", "Ten ", "Keep  ten.", ["OLD-9"]), ("SR-3", "requirement", None, None, ["OLD-3"]),
                 ("SR-4", "informational", "Four", None, []), ("SR-5", "withdrawn", "Five", None, []))
CUT = [row("SR-1", "One", "First now."), row("SR-2", "Two")]


def test_a_published_list_fills_the_end_of_a_pdf_that_is_cut_short():
    result = build(CUT, SHEET, override=LISTED, published=LIST, text_allowed=True)
    assert not result.held and result.complete
    assert references(result) == ["SR-1", "SR-2", "SR-10", "SR-3", "SR-4", "SR-5"]
    assert by_reference(result, "SR-1")["text"] == "First now."
    assert by_reference(result, "SR-10") == {"reference": "SR-10", "kind": "requirement", "name": "Ten ",
                                             "text": "Keep  ten.", "scf_controls": ["A-9"]}
    assert by_reference(result, "SR-3")["name"] is None
    assert kinds(result)["SR-4"] == "informational" and kinds(result)["SR-5"] == "withdrawn"
    assert result.carried == {"from": "2026.4", "last_read": "2026.3", "references": ["SR-10", "SR-3", "SR-4", "SR-5"]}


def test_carried_text_still_needs_permission():
    result = build(CUT, SHEET, override=LISTED, published=LIST)
    assert all(requirement["text"] is None for requirement in result.requirements)


def test_carried_entries_follow_the_new_mappings():
    mapped = build(CUT, {**SHEET, "SR-4": ["A-4"]}, published=LIST, override={
        "supplement": {**LISTED["supplement"], "missing": ["SR-10", "SR-3", "SR-4"]}})
    assert by_reference(mapped, "SR-4")["kind"] == "requirement" and by_reference(mapped, "SR-4")["scf_controls"] == ["A-4"]
    sheet = {reference: controls for reference, controls in SHEET.items() if reference != "SR-3"}
    unmapped = build(CUT, sheet, published=LIST, override={"supplement": {**LISTED["supplement"], "missing": ["SR-10"]}})
    assert by_reference(unmapped, "SR-3")["scf_controls"] == []
    assert any(note.startswith("SR-3: mapped in 2026.4 and no longer") for note in unmapped.notes)


def test_a_published_list_is_used_only_as_approved():
    def held(rows=CUT, sheet=SHEET, override=LISTED, source=LIST):
        result = build(rows, sheet, override=override, published=source)
        assert result.carried is None and not result.requirements
        return result.held[0]
    assert "lacks mapped references" in held(override=None)
    assert "lacks mapped references" in held(sheet={**SHEET, "SR-5": ["A-5"]})
    assert "last_read" in held(override=SUPPLEMENT)
    assert "order" in held(rows=CUT[::-1])
    assert "SR-2.5" in held(rows=[*CUT, gap("SR-2.5")])
    assert "before the end" in held(rows=[*CUT, row("SR-4")])
    assert "also lacks" in held(source=published(*[("SR-1", "requirement", None, None, ["X"]), ("SR-2", "requirement", None, None, ["X"])]))


def test_a_whole_pdf_carries_nothing_over():
    rows = [*CUT, row("SR-10"), row("SR-3")]
    result = build(rows, SHEET, override=LISTED, published=LIST)
    assert result.carried is None and references(result) == ["SR-1", "SR-2", "SR-10", "SR-3"]
    assert any("override can go" in note for note in result.notes)


def test_an_earlier_pdf_comes_before_a_published_list():
    result = build(CUT, SHEET, override=LISTED, earlier=EARLIER, published=LIST)
    assert result.carried is None and by_reference(result, "SR-10")["name"] == "Ten"


def test_a_list_marked_incomplete_stays_incomplete():
    assert build(CUT, SHEET, override=LISTED, published=(LIST[0], {**LIST[1], "complete": False})).complete is False


def test_the_list_before_a_release(tmp_path):
    assert br.published_before(tmp_path, "2026.4") is None
    for version in ("2026.9", "2026.10", "2027.1"):
        br.write_release(tmp_path, version, {"A": br.Result()})
    assert br.published_before(tmp_path, "2027.1")[0] == "2026.10"
    assert br.published_before(tmp_path, "2026.9") is None


# --- names, text and order -------------------------------------------------

def test_text_only_for_allowed_frameworks():
    rows, sheet = [row("1.1", "Policies", "Have policies.")], {"1.1": ["GOV-02"]}
    assert build(rows, sheet).requirements[0]["text"] is None
    assert build(rows, sheet, text_allowed=True).requirements[0]["text"] == "Have policies."


@pytest.mark.parametrize("text", ["N/A", "[no content]", "No content", "See FDE for details", "See FD for details.",
                                  "[see focal document for details]", "This is merely a section title without content.",
                                  "For specific requirement details, buy a licensed copy of the Focal Document at: x"])
def test_placeholder_text_is_null(text):
    assert build([row("1", "A", text)], {"1": ["GOV-01"]}, text_allowed=True).requirements[0]["text"] is None


def test_name_not_available_is_null():
    assert build([row("1.1", "N/A")], {"1.1": ["GOV-02"]}).requirements[0]["name"] is None


def test_published_order_is_kept():
    result = build([row("GV.RR-04"), row("GV.PO-01")], {"GV.PO-01": ["GOV-02"], "GV.RR-04": ["HRS-01"]})
    assert references(result) == ["GV.RR-04", "GV.PO-01"]


def test_one_entry_per_reference_with_the_spreadsheets_controls():
    rows = [row("5.1", "Policies"), row("5.1", "Policies"), row("5.2")]
    result = build(rows, {"5.2": ["HRS-03"], "5.1": ["GOV-02", "GOV-03"]})
    assert [(r["reference"], r["scf_controls"]) for r in result.requirements] == [
        ("5.1", ["GOV-02", "GOV-03"]), ("5.2", ["HRS-03"])]


def test_a_cut_off_name_gives_way_to_the_full_one():
    rows = [row("1", "Multiple System"), row("1", "Multiple System Accounts"), row("1", None)]
    assert build(rows, {"1": ["GOV-01"]}).requirements[0]["name"] == "Multiple System Accounts"


def test_conflicting_names_are_not_guessed():
    result = build([row("8", "Security"), row("8", "Transparency")], {"8": ["GOV-01"]})
    assert result.requirements[0]["name"] is None
    assert any("8" in note for note in result.notes)


def test_conflicting_text_is_reported_only_where_text_is_published():
    rows = [row("8", text="Encrypt files."), row("8", text="Keep records."), Row("9", "N/A", None, False, "", "Do"),
            row("10", text="Do it.")]
    sheet = {"8": ["GOV-01"], "9": ["GOV-01"], "10": ["GOV-01"]}
    result = build(rows, sheet, text_allowed=True)
    assert [r["text"] for r in result.requirements] == [None, None, "Do it."]
    assert result.notes == ["2 of 3 entries have no text",
                            "1 text unreadable or possibly cut off in the PDF: 9",
                            "1 text left out because the PDF gives several: 8"]
    assert build(rows, sheet).notes == []


@pytest.mark.parametrize("name", ["Information Commissioner,", "Power to make regulations and", "Transfer of"])
def test_a_name_that_ends_mid_phrase_is_noted_until_reviewed(name):
    rows, sheet = [row("1", name), row("2", "Policies")], {"1": ["GOV-01"], "2": ["GOV-01"]}
    result = build(rows, sheet)
    assert result.requirements[0]["name"] == name
    assert result.notes == [f"1: the name may be cut off: {name!r}"]
    override = {"names": {"1": {"name": None, "reason": "The PDF cuts it off"}}}
    result = build(rows, sheet, override=override)
    assert result.requirements[0]["name"] is None and result.notes == []


def test_name_override():
    override = {"names": {"1": {"name": "Internal Normalized Format", "reason": "Last line is cut off"}}}
    result = build([row("1", "Internal Normalized")], {"1": ["GOV-01"]}, override=override)
    assert result.requirements[0]["name"] == "Internal Normalized Format"


# --- references ------------------------------------------------------------

def test_formatting_differences_use_the_spreadsheets_spelling():
    result = build([row("AC-2 (1)"), gap("AC-2 (2)")], {"AC-2(1)": ["IAC-01"]})
    assert references(result) == ["AC-2(1)", "AC-2 (2)"]


@pytest.mark.parametrize("one, other", [
    ("4(2)(c)", "4(2)(ç)"), ("Article 12(6)(n)", "Article 12(6)(ñ)"), ("22(1)(i)", "22(1)(ı)"),
    ("18(5)(c)(i)", "18(5)(c)(I)"),
])
def test_numbers_that_differ_in_case_or_accent_stay_separate(one, other):
    result = build([row(one, "First"), row(other, "Second"), row(other, "Second")], {one: ["A-1"], other: ["B-2"]})
    assert [(r["reference"], r["name"], r["scf_controls"]) for r in result.requirements] == [
        (one, "First", ["A-1"]), (other, "Second", ["B-2"])]
    result = build([row(one), gap(other)], {one: ["A-1"]})
    assert [r["scf_controls"] for r in result.requirements] == [["A-1"], []] and not result.held


def test_natural_sort():
    assert sorted(["SR-10", "SR-2(1)", "SR-2"], key=br.natural_key) == ["SR-2", "SR-2(1)", "SR-10"]


def test_natural_sort_accepts_digits_that_are_not_ascii():
    assert sorted(["5²", "4³"], key=br.natural_key) == ["4³", "5²"]


# --- spreadsheet -----------------------------------------------------------

def test_column_header_matches_the_simplerisk_importer():
    """PHP: preg_replace('/\\s+/', ' ', trim($header)); both are ASCII only."""
    assert br.column_header(" AICPA\nTrust Services  Criteria (TSC)\r\n2022 ") == "AICPA Trust Services Criteria (TSC) 2022"
    assert br.column_header("PCI DSS\nSAQ P2PE\n4.0.1 ") == "PCI DSS SAQ P2PE 4.0.1"
    assert br.column_header("BSI \nStandard 200-1\n1.0") == "BSI Standard 200-1 1.0"
    assert br.column_header("A\u00a0B\u00a0") == "A\u00a0B\u00a0"


def test_split_references_matches_the_simplerisk_importer():
    assert br.split_references("5.1\r\n 5.37 \n\n5.1\rA.  1") == ["5.1", "5.37", "A.  1"]
    assert br.split_references(None) == []


def make_workbook(path, controls, focal=None):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "SCF 2026.4"
    for values in controls:
        sheet.append(values)
    documents = book.create_sheet("Focal Documents (FD)")
    documents.append(["Geography", "SCF Column Header", "Focal Document Identifier (FDI)",
                      "Set Theory Relationship Mapping (STRM) URL"])
    for values in focal or [["General", "ISO\n27002\n2022", "general-iso-27002-2022",
                             "https://example.test/strm/scf-strm-general-iso-27002-2022.pdf"]]:
        documents.append(values)
    book.save(path)


def test_read_workbook(tmp_path):
    make_workbook(tmp_path / "scf.xlsx", [["SCF #", "ISO\n27002\n2022"], ["GOV-02", "5.1\n5.37"], ["GOV-03", "5.1"],
                                          ["GOV-04", None]])
    frameworks = br.read_workbook(tmp_path / "scf.xlsx", "2026.4")
    assert frameworks == [br.Framework("ISO 27002 2022", "general-iso-27002-2022", "scf-strm-general-iso-27002-2022.pdf",
                                       {"5.1": ["GOV-02", "GOV-03"], "5.37": ["GOV-02"]})]


def test_read_workbook_rejects_numbers_in_mapping_cells(tmp_path):
    make_workbook(tmp_path / "scf.xlsx", [["SCF #", "ISO\n27002\n2022"], ["GOV-02", 5.1]])
    with pytest.raises(ValueError, match="GOV-02"):
        br.read_workbook(tmp_path / "scf.xlsx", "2026.4")


# --- PDF tables ------------------------------------------------------------

HEADER = ["FDE #", "FDE Name", "Focal Document Element (FDE)\nDescription", "STRM\nRationale", "STRM\nRelationship",
          "SCF Control", "SCF #"]


def data(reference, name="Name", text="Text", relationship="Equal"):
    return [reference, name, text, "Functional", relationship, "Control", "GOV-01"]


def table(*rows, header=HEADER, dirty=None):
    lines = [["NIST IR 8477-Based", "", "", "", "", "", ""], header, *rows]
    return [(cells, (dirty or {}).get(i - 2, set())) for i, cells in enumerate(lines)]


@pytest.mark.parametrize("heading", ["FDE #", "FDE#", "CMMC\nFDE#", "FDE # "])
def test_both_reference_headings_are_accepted(heading):
    rows, problems, _ = br.read_tables([[table(data("5.1"), header=[heading, *HEADER[1:]])]])
    assert rows == [Row("5.1", "Name", "Text", False)] and problems == []


def test_unmapped_rows_are_recognized():
    rows, _, _ = br.read_tables([[table(data("5.1", relationship="No \nRelationship"))]])
    assert rows[0].unmapped is True


def test_wrapped_lines_are_joined_as_written():
    cells = data("§ 164.504(e)(1\n)", "Policies for \ninformation security", "organization-\ndefined \nlist:\na. one")
    rows, _, _ = br.read_tables([[table(cells)]])
    assert rows[0][:3] == ("§ 164.504(e)(1)", "Policies for information security", "organization-defined list: a. one")


@pytest.mark.parametrize("cell, joined", [
    ("Modify non-\nreleasable information", "Modify non-releasable information"),
    ("Portable storage devices -\nrestricted use", "Portable storage devices - restricted use"),
    ("OFFICE OF THE DATA \nPROTECTION\nCOMMISSIONER", "OFFICE OF THE DATA PROTECTION COMMISSIONER"),
    ("Heterogeneity:Virtualizati\non techniques", "Heterogeneity:Virtualization techniques"),
    ("INFORMÁCIÓSZABADSÁ\nG HATÓSÁG", "INFORMÁCIÓSZABADSÁG HATÓSÁG"),
    ("Redundant/independ\nent Filtering", "Redundant/independent Filtering"),
    ("sites/applications\niv) Enforce it", "sites/applications iv) Enforce it"),
])
def test_line_joins_without_a_trailing_space(cell, joined):
    assert br.join_lines(cell) == joined


def test_a_row_continued_on_the_next_page():
    pages = [[table(data("9(5)", "Enforcement", "Before bringing an action, the \nAttorney"))],
             [table(["", "", "General shall give notice.", "", "", "", ""], data("9(6)"))]]
    rows, problems, _ = br.read_tables(pages)
    assert [r.reference for r in rows] == ["9(5)", "9(6)"] and problems == []
    assert rows[0].text == "Before bringing an action, the Attorney General shall give notice."


def test_a_title_without_a_number_is_skipped_and_reported():
    rows, problems, notes = br.read_tables([[table(data("", "Objective A", "x", "No Relationship"), data("1100"))]])
    assert [r.reference for r in rows] == ["1100"] and problems == []
    assert "Objective A" in notes[0]


def test_overlapping_print_is_never_published():
    rows, problems, _ = br.read_tables([[table(data("1"), data("2"), dirty={0: {1, 2}, 1: {4}})]])
    assert rows == [Row("1", None, None, False, "Name", "Text"), Row("2", "Name", "Text", False)] and problems == []
    _, problems, _ = br.read_tables([[table(data("1"), dirty={0: {0}})]])
    assert "page 1" in problems[0]


def test_a_number_that_lost_its_last_line_is_a_problem():
    for number in ("Schedule 1 -", "Title 2, Chapter IV,"):
        _, problems, _ = br.read_tables([[table(data(number))]])
        assert "cut off" in problems[0]


def test_a_name_or_text_that_lost_its_last_line_is_never_published():
    """Excel drops the lines that do not fit, which leaves the space or hyphen of the last line break."""
    rows, problems, _ = br.read_tables([[table(data("AC-02(02)", "Emergency Account ", "Use organization-"),
                                               data("AC-02(02)", "Emergency Account \nManagement", "Use it - "))]])
    assert [(r.name, r.text) for r in rows] == [(None, None), ("Emergency Account Management", None)]
    assert problems == []


def test_text_as_tall_as_a_row_can_be_is_never_published():
    """Excel rows stop at 30 lines, so text that fills one has probably lost its end."""
    tall = lambda lines: "\n".join(f"{n}. Item" for n in range(lines))
    rows, _, _ = br.read_tables([[table(data("1", "A", tall(30)), data("2", "B", tall(29)))]])
    assert rows[0].text is None
    assert rows[1].text.endswith("28. Item")


def test_missing_names_are_reported():
    result = build([row("1", None), row("2", "N/A")], {"1": ["A-1"], "2": ["A-1"]})
    assert [r["name"] for r in result.requirements] == [None, None]
    assert result.notes == ["1 name unreadable or possibly cut off in the PDF: 1"]


def test_a_page_without_a_requirement_table_is_a_problem():
    _, problems, _ = br.read_tables([[table(data("1"))], []])
    assert "page 2" in problems[0]
    _, problems, _ = br.read_tables([[table(data("1"), header=["Number", *HEADER[1:]])]])
    assert "page 1" in problems[0]


# --- output ----------------------------------------------------------------

def test_write_release_updates_the_index_and_keeps_other_releases(tmp_path):
    (tmp_path / "index.json").write_text('{"2026.3": {"file": "2026.3.json", "sha256": "abc"}}')
    published = {"ISO 27002 2022": build([row("5.1", "Policies – §")], {"5.1": ["GOV-02"]})}
    br.write_release(tmp_path, "2026.4", published)
    content = (tmp_path / "2026.4.json").read_bytes()
    assert json.loads(content) == {"scf_version": "2026.4", "frameworks": {"ISO 27002 2022": {
        "complete": True, "requirements": [{"reference": "5.1", "kind": "requirement", "name": "Policies – §",
                                            "text": None, "scf_controls": ["GOV-02"]}]}}}
    assert json.loads((tmp_path / "index.json").read_text()) == {
        "2026.3": {"file": "2026.3.json", "sha256": "abc"},
        "2026.4": {"file": "2026.4.json", "sha256": hashlib.sha256(content).hexdigest()}}


@pytest.mark.parametrize("cell, joined", [
    ("https://www.example.mil/issuances/5205\n07p.pdf?ver=2020", "https://www.example.mil/issuances/520507p.pdf?ver=2020"),
    ("https://www.example.mil/forms/dd0254.pdf)\n, is assigned", "https://www.example.mil/forms/dd0254.pdf), is assigned"),
])
def test_a_wrapped_link_is_joined_without_a_space(cell, joined):
    assert br.join_lines(cell) == joined
