#!/usr/bin/env python3
"""Build SimpleRisk's requirement lists for one Secure Controls Framework (SCF) release.

The SCF spreadsheet says which requirements its controls map to. The SCF's mapping PDFs
(one per framework) also list the requirements no control maps to, with their names and
published order. This script merges the two into requirements/<version>.json.

The spreadsheet decides every mapping. A framework whose PDF does not agree with it is
held for review and left out of the file. See tools/README.md.
"""

import argparse
import hashlib
import json
import re
import sys
from bisect import bisect_right
from collections import Counter, defaultdict, namedtuple
from dataclasses import dataclass, field
from multiprocessing import Pool
from pathlib import Path

import openpyxl
import pdfplumber

TOOLS = Path(__file__).resolve().parent
KINDS = ("requirement", "heading", "withdrawn", "informational")
OVERRIDE_SETTINGS = {"framework", "pdf_file", "supplement", "incomplete", "parents", "kinds", "headings", "names"}
PAGES_PER_JOB = 25
ROW_LINES = 30  # the lines that fit Excel's tallest row at the size the SCF prints

# What the SCF writes where it gives no requirement text.
NO_TEXT = re.compile(r"\W*(n/a|no content|see (fde?|focal document) for .*|this is merely a section title.*"
                     r"|this is intentional invisible text.*|.*\ba licensed copy of the focal document\b.*)?\W*", re.I)

# The whole of a name or text that only marks a removed entry. In brackets the marker may also say when or by
# what, as in "(Repealed: 2/7/2018)", and it may follow a title that sets no duty, as in "Yearly report. [Repealed]".
REMOVED = re.compile(r"\W*(repealed|reserved|deleted|superseded( by( (the|and|or|of|section|article|clause|paragraph"
                     r"|control|requirement|\S*\d\S*))+)?)\W*"
                     r"|\W*[\[(](repealed|reserved|deleted)(\s*:[^\])]*| by \w+)?\W*[\])]\W*\d*\W*"
                     r"|(?P<title>[^.;:]*[.;:]?)\s*\[(repealed|reserved|deleted)\]\W*", re.I)

# Words that show a sentence sets a duty, and endings that show a sentence only introduces a list.
DUTY = re.compile(r"\b(shall|must|should|will|cannot|may not|may only|requires|required to|(is|are) (\w+ )?required"
                  r"|(is|are) (prohibited|not permitted)|may [^.;:]{1,120} only|responsible for)\b", re.I)
FUNCTION_WORD = (r"(a|an|the|and|or|nor|of|to|for|from|by|with|in|on|at|as|that|which|if|unless|when|whether|between"
                 r"|under|into|be|is|are|shall|must|should|will|following|includ(e|es|ing))")
LEAD_IN = re.compile(rf"([:;,\-–—]\W*|\b{FUNCTION_WORD}[^\w.!?]*|\bfollowing\W*)$", re.I)
CUT_LEAD_IN = re.compile(r"[:;,\-–—]\W*$")
MID_PHRASE = re.compile(rf"(,|\s{FUNCTION_WORD})$", re.I)

# A duty that is complete before its list, because the list only gives exceptions, conditions, deadlines,
# examples or contents.
OPEN_ENDING = re.compile(
    r"^(?!.*\bbe construed\b).*\b(unless|except|only|if|when|where|including|such as|provided|circumstances|cases"
    r"|situations|to include|in particular|based on|within|not? later than"
    r"|(that|which|and) ((shall|must|should) )?includes?)\b"
    r"(,? (that|in|under|after|by|for|to|as|with|any|all|one|or|at|least|of|it|the|these|be|first|following|conditions?"
    r"|circumstances|cases|situations|requirements?|is|are|apply|applies|met|true|but|not|limited|a"
    r"|minimum))*[^\w.!?]*$", re.I)

# A ban or a limit that says what it covers, so it is complete whatever follows it.
BAN = re.compile(r"\b((shall|must|should|may) not|cannot|(is|are) (prohibited|not permitted)"
                 r"|an offen[cs]e for|no [^.;:]{1,60} (may|shall)|(may|shall|must) [^.;:]{0,120}\b(only|solely))\b"
                 r"(?! (apply|restrict|(be )?(applied|construed)))(?=(\W+\w+){3})"
                 r"(?!.*\bany of the following\W*$)", re.I)

# A ban that only introduces its list, as in "The following are prohibited:". Each item is then a ban.
BAN_LEAD_IN = re.compile(r"\b((shall|must|should|may) not|cannot|prohibited|not permitted):?\W*$", re.I)

# A sentence that opens with a command, such as "Establish procedures", and not a title such as "Review of".
COMMAND = re.compile(r"\W*(\(?\w{1,4}\)\s*)*(adopt|appoint|assess|authorize|conduct|define|develop|disable|document"
                     r"|enforce|ensure|establish|have|identify|implement|include|inform|keep|limit|maintain|monitor|notify"
                     r"|obtain|perform|permit|prevent|prohibit|protect|provide|release|report|require|restrict|retain"
                     r"|return|review|submit|test|train|update|use|verify)\b(?! of\b)(?=(\W+\w+){3})", re.I)

# One row of a mapping PDF. A name or text of None could not be read reliably. cut_name and cut_text
# then hold what did print, which is only used to find headings that may state an obligation.
Row = namedtuple("Row", "reference name text unmapped cut_name cut_text", defaults=["", ""])

# One framework column of the spreadsheet. references: {reference: [SCF control, ...]}
Framework = namedtuple("Framework", "header identifier pdf_file references")


class OverrideError(Exception):
    """An override file says something that cannot apply."""


@dataclass
class Result:
    requirements: list = field(default_factory=list)
    complete: bool = True
    held: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    carried: dict | None = None  # {"from": version, "last_read": version, "references": [...]}


# --- Spreadsheet -----------------------------------------------------------
# These two mirror SimpleRisk's importer, whose trim() and \s know only ASCII whitespace.

def php_trim(value):
    return value.strip(" \t\n\r\0\x0b")


def column_header(value):
    return re.sub(r"[ \t\n\r\f\v]+", " ", php_trim(str(value or "")))


def split_references(cell):
    lines = (php_trim(line) for line in re.split(r"\r\n|\r|\n", cell or ""))
    return list(dict.fromkeys(line for line in lines if line))


def is_version(printed, version):
    """Whether a sheet or PDF marked with this version belongs to the release. 2026.1.1 kept the mark 2026.1."""
    return version == printed or version.startswith(f"{printed}.")


def controls_sheet(names, version):
    sheets = [name for name in names if re.fullmatch(r"SCF \d{4}(\.\d+)+", name)]
    if len(sheets) != 1 or not is_version(sheets[0].removeprefix("SCF "), version):
        raise ValueError(f"expected one controls sheet for SCF {version}, found {sheets}")
    return sheets[0]


def read_workbook(path, version):
    """Every framework column of the SCF spreadsheet, in the order of its Focal Documents sheet."""
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    controls = book[controls_sheet(book.sheetnames, version)].iter_rows(values_only=True)
    headers = [column_header(value) for value in next(controls)]
    controls = list(controls)
    number = headers.index("SCF #")

    documents = book["Focal Documents (FD)"].iter_rows(values_only=True)
    titles = [column_header(value) for value in next(documents)]
    header_at = titles.index("SCF Column Header")
    identifier_at = titles.index("Focal Document Identifier (FDI)")
    url_at = next(i for i, title in enumerate(titles) if "(STRM)" in title)

    frameworks = []
    for document in documents:
        header = column_header(document[header_at])
        if not header:
            continue
        column = headers.index(header)
        references = defaultdict(list)
        for control in controls:
            cell = control[column]
            if cell is not None and not isinstance(cell, str):
                raise ValueError(f"{header}, {control[number]}: {cell!r} is not stored as text, so 5.10 may read as 5.1")
            for reference in split_references(cell):
                references[reference].append(column_header(control[number]))
        pdf_file = column_header(document[url_at]).rsplit("/", 1)[-1]
        frameworks.append(Framework(header, column_header(document[identifier_at]), pdf_file, dict(references)))
    return frameworks


# --- Mapping PDFs ----------------------------------------------------------

def join_lines(cell):
    """Undo the table's line wrapping. A soft wrap keeps its space at the end of the line."""
    lines = (cell or "").split("\n")
    joined = lines[0]
    for previous, line in zip(lines, lines[1:]):
        # A line of 18 or more characters without a space was too long for its column, unless a list item follows.
        too_long = len(previous) >= 18 and " " not in previous and not re.match(r"\w{1,4}[.)](\s|$)|[^\w,.;:)?]", line)
        broken_word = re.search(r"\S[-–—/]$", previous) or too_long
        joined += line if broken_word or previous.endswith(" ") else " " + line
    return joined.strip()


def is_cut_off(cell):
    """Whether a cell may have lost its last lines, which Excel drops when they don't fit the row.

    That usually leaves the space or hyphen of the last line break. A row also can't be taller
    than ROW_LINES. Some of the SCF's own complete cells end the same way and count as cut off.
    """
    cell = cell or ""
    return re.search(r"(\s|\S[-–—])$", cell) is not None or cell.count("\n") + 1 >= ROW_LINES


def page_tables(page):
    """Each table as [(cells, dirty)]. dirty holds the columns whose print runs into another row.

    Excel lets a cell's overflowing text print over the rows above and below. The PDF still
    writes one cell after another, so a cell is clean when its characters are consecutive in
    the file and the characters next to them belong to another column.
    """
    tables = []
    for table in page.find_tables():
        # Text flow and blank characters keep the original character order and line-end spaces.
        rows = table.extract(use_text_flow=True, keep_blank_chars=True)
        dirty = defaultdict(set)
        whole = next((row for row in table.rows if None not in row.cells), None)
        if whole:
            lefts = [cell[0] for cell in whole.cells]
            tops = [row.bbox[1] for row in table.rows]
            previous, seen = None, set()
            for char in page.chars:
                if char["text"].isspace():
                    continue
                x, y = (char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2
                inside = lefts[0] <= x < table.bbox[2] and tops[0] <= y < table.bbox[3]
                cell = (bisect_right(tops, y) - 1, bisect_right(lefts, x) - 1) if inside else None
                if cell == previous:
                    continue
                if cell and cell in seen:
                    dirty[cell[0]].add(cell[1])
                if cell and previous and cell[1] == previous[1]:
                    dirty[cell[0]].add(cell[1])
                    dirty[previous[0]].add(cell[1])
                seen.add(cell)
                previous = cell
        tables.append([(cells, dirty.get(i, set())) for i, cells in enumerate(rows)])
    return tables


def read_tables(pages):
    """The requirement rows of one PDF, plus problems that hold it and notes for the reviewer."""
    rows, problems, notes = [], [], []
    for page_number, tables in enumerate(pages, 1):
        has_requirements = False
        for table in tables:
            columns = None
            for cells, dirty in table:
                titles = [join_lines(cell) for cell in cells]
                if re.search(r"FDE ?#$", titles[0]):
                    columns = [0] + [next((i for i, title in enumerate(titles) if title.startswith(start)), None)
                                     for start in ("FDE Name", "Focal Document Element", "STRM Relationship")]
                    if None in columns:
                        # Not quoted, because requirement text can print over the titles and these notes are public.
                        problems.append(f"page {page_number}: a column title is missing or can't be read")
                        columns = None
                    has_requirements = columns is not None
                    continue
                if not columns or not any(titles):
                    continue
                reference = None if columns[0] in dirty else titles[columns[0]]
                name, text = (None if at in dirty or is_cut_off(cells[at]) else titles[at] for at in columns[1:3])
                relationship = titles[columns[3]]
                if reference is None:
                    problems.append(f"page {page_number}: overlapping print in the number {titles[0]!r}")
                elif reference:
                    # Numbers are never hard-wrapped, so a line break in one is not a space.
                    reference = (cells[0] or "").replace("\n", "").strip()
                    if re.search(r"\s[-–—]$|,$", reference):
                        problems.append(f"page {page_number}: the number {reference!r} is cut off")
                    rows.append(Row(reference, name, text, relationship.lower() == "no relationship",
                                    titles[columns[1]] if name is None else "",
                                    titles[columns[2]] if text is None else ""))
                elif relationship:
                    notes.append(f"page {page_number}: skipped a row without a number: {titles[1]!r}")
                elif rows:
                    last = rows[-1]
                    name, cut_name = continued(last.name, last.cut_name, name, titles[columns[1]])
                    text, cut_text = continued(last.text, last.cut_text, text, titles[columns[2]])
                    rows[-1] = last._replace(name=name, text=text, cut_name=cut_name, cut_text=cut_text)
        if not has_requirements:
            problems.append(f"page {page_number} has no requirement table")
    return rows, problems, notes


def continued(start, cut_start, rest, printed):
    """A value and its continuation on the next page, as (whole value or None, what printed if None)."""
    joined = f"{start or cut_start} {printed}".strip()
    return (None, joined) if start is None or rest is None else (joined, "")


# --- Building one framework ------------------------------------------------

def normalized(reference):
    """Ignores spacing, to find the spreadsheet's spelling of a PDF's reference."""
    return re.sub(r"\s+", "", reference)


def natural_key(reference):
    return [(0, int(part), "") if part.isdecimal() else (1, 0, part.casefold())
            for part in re.findall(r"[0-9]+|[^0-9]+", reference)]


def best_value(values):
    """The one value the PDF gives, None when it gives none, and whether its rows disagree.

    Rows repeat a requirement once per mapped control, and a page can cut one of them short.
    """
    values = list(dict.fromkeys(value for value in values if value))
    letters = {value: re.sub(r"\W+", "", value).casefold() for value in values}
    longest = max(values, key=lambda value: len(letters[value]), default=None)
    if any(not letters[longest].startswith(letters[value]) for value in values):
        return None, True
    return longest, False


def published_name(name):
    return "" if name == "N/A" else name


def published_text(text):
    return None if text is None or NO_TEXT.fullmatch(text) else text


def is_withdrawn(*values):
    return any(re.match(r"\W*withdrawn\b", value, re.I) or re.search(r"[\[(]withdrawn\b", value, re.I)
               for value in values if value) or any(is_removed(value) for value in values if value)


def is_removed(value):
    marker = REMOVED.fullmatch(value)
    title = marker and marker["title"] or ""
    return bool(marker) and not DUTY.search(title) and not BAN.search(title)


def states_duty(value, lead_in=LEAD_IN):
    """Whether a name or text has a sentence that sets a duty by itself, not one that needs its list."""
    for sentence in re.split(r"(?<=[.!?])[\"”’)\]]*\s+", value):
        duty, command = DUTY.search(sentence), COMMAND.match(sentence)
        if (duty and not lead_in.search(sentence)) or (command and re.search(r"(\.|\bthat\W*)$", sentence)):
            return True
        if ((duty or command) and OPEN_ENDING.search(sentence)) or BAN.search(sentence):
            return True
    return False


def with_sub_items(references):
    """The references others are numbered beneath: 4.0 has 4.1, I. has I.A and (a) has (a)(1), but 1.1 has no 1.10."""
    beginnings = Counter(reference[:at] for reference in references
                         for at in range(1, len(reference)) if not reference[at].isalnum())
    parents = set()
    for reference in references:
        stem = re.sub(r"\.0?$", "", reference)
        itself = stem != reference
        if beginnings[stem] > itself:
            parents.add(reference)
    return parents


def parent_of(reference, parents):
    """The reference this one is numbered beneath: Article 5.1(h) is beneath Article 5.1, and 4.1 beneath 4.0 or 4."""
    for at in range(len(reference) - 1, 0, -1):
        if not reference[at].isalnum():
            for parent in (reference[:at], f"{reference[:at]}.", f"{reference[:at]}.0"):
                if parent in parents and parent != reference:
                    return parent
    return None


def collect(rows, sheet):
    """One entry per reference, in PDF order, spelled as the spreadsheet spells it."""
    spelling = {normalized(reference): reference for reference in sheet}
    entries = {}
    for row in rows:
        reference = row.reference
        if reference not in sheet:
            reference = spelling.get(normalized(reference), reference)
        entry = entries.setdefault(reference, {"names": [], "texts": [], "cut_names": [], "cut_texts": [],
                                               "unmapped": True})
        entry["names"].append(published_name(row.name))
        entry["texts"].append(published_text(row.text))
        entry["cut_names"].append(row.cut_name)
        entry["cut_texts"].append(row.cut_text)
        entry["unmapped"] = entry["unmapped"] and row.unmapped
    return entries


def collect_published(requirements, sheet):
    """The entries of a published list, as collect() gives a PDF's. published keeps each one's own values."""
    spelling = {normalized(reference): reference for reference in sheet}
    return {spelling.get(normalized(entry["reference"]), entry["reference"]): {
        "names": [entry["name"]] if entry["name"] else [], "texts": [entry["text"]] if entry["text"] else [],
        "cut_names": [], "cut_texts": [], "unmapped": not entry["scf_controls"], "published": entry,
    } for entry in requirements}


def carry_over(entries, published, repair, sheet, result):
    """Add the end of a list whose PDF is cut short, from the list we published for an earlier release."""
    version, framework = published
    if not repair.get("last_read"):
        result.held.append("the override needs last_read, the release whose PDF last had the missing entries")
        return entries
    filled = add_from_earlier(entries, collect_published(framework["requirements"], sheet), result, "list")
    if not result.held and list(filled)[:len(entries)] != list(entries):
        result.held.append("the earlier list has entries before the end of this PDF that this PDF lacks")
    if result.held:
        return entries
    carried = list(filled)[len(entries):]
    result.carried = {"from": version, "last_read": repair["last_read"], "references": carried}
    result.complete = framework["complete"]
    for reference in carried:
        if reference not in sheet and not filled[reference]["unmapped"]:
            result.notes.append(f"{reference}: mapped in {version} and no longer, so check its kind")
    return filled


def add_from_earlier(entries, earlier, result, source="PDF"):
    """Add the requirements only the earlier release's PDF or list has, each after its predecessor there."""
    unknown = [reference for reference in entries if reference not in earlier]
    if unknown:
        result.held.append(f"the earlier {source} lacks {listed(unknown)}")
    elif [r for r in earlier if r in entries] != list(entries):
        result.held.append(f"the earlier {source} has a different order")
    if result.held:
        return entries
    for reference in entries:
        now, before = (best_value(source[reference]["names"])[0] for source in (entries, earlier))
        if now != before:
            result.notes.append(f"{reference}: named {now!r} here and {before!r} in the earlier {source}")
    return {reference: entries.get(reference, entry) for reference, entry in earlier.items()}


def add_from_spreadsheet(entries, missing):
    """Add mapped references no PDF has, each after its nearest preceding number."""
    order = list(entries)
    for reference in sorted(missing, key=natural_key):
        before = [other for other in order if natural_key(other) < natural_key(reference)]
        at = order.index(max(before, key=natural_key)) + 1 if before else 0
        order.insert(at, reference)
    blank = {"names": [], "texts": [], "cut_names": [], "cut_texts": [], "unmapped": False}
    return {reference: entries.get(reference, blank) for reference in order}


def listed(references):
    return f"{len(references)}: " + ", ".join(sorted(references, key=natural_key))


def counted(references, thing, problem):
    """One note for a problem several entries share, or none."""
    if not references:
        return []
    return [f"{len(references)} {thing}{'s' * (len(references) > 1)} {problem}: " + ", ".join(references)]


def check_override(override):
    if set(override) - OVERRIDE_SETTINGS:
        raise OverrideError(f"unknown settings {sorted(set(override) - OVERRIDE_SETTINGS)}")
    entries = [override[key] for key in ("pdf_file", "supplement", "incomplete", "parents") if key in override]
    entries += [*override.get("kinds", {}).values(), *override.get("names", {}).values()]
    if any(not entry.get("reason") for entry in entries) or not all(override.get("headings", {}).values()):
        raise OverrideError("every override needs a reason")
    kinds = [*override.get("kinds", {}).values(), *([override["parents"]] if "parents" in override else [])]
    if any(entry.get("kind") not in KINDS for entry in kinds):
        raise OverrideError(f"kind must be one of {KINDS}")


def build_framework(rows, sheet, override=None, earlier=None, text_allowed=False, problems=(),
                    earlier_problems=(), published=None):
    """Merge one PDF's rows with the spreadsheet's {reference: [SCF control]}.

    earlier: an earlier release's rows, used only when the override names a supplement and this PDF needs it.
    published: (version, framework) from an earlier list of ours, used in the same case when there is no earlier PDF.
    """
    override = override or {}
    check_override(override)
    result = Result(held=list(problems))
    if not rows:
        result.held.append("the PDF has no requirements")
    if not sheet:
        result.held.append("the spreadsheet maps nothing to this framework")
    if result.held:
        return result

    entries = collect(rows, sheet)
    contradicted = [reference for reference in sheet if reference in entries and entries[reference]["unmapped"]]
    if contradicted:
        result.held.append(f"the PDF says No Relationship for mapped references, {listed(contradicted)}")

    missing = [reference for reference in sheet if reference not in entries]
    repair = override.get("supplement") or override.get("incomplete")
    if missing and not (repair and set(missing) == set(repair["missing"])):
        result.held.append(f"the PDF lacks mapped references, {listed(missing)} (its last is {rows[-1].reference})")
    elif missing and "supplement" in override:
        source = "PDF" if earlier is not None else "list"
        if earlier_problems:
            result.held += [f"earlier PDF: {problem}" for problem in earlier_problems]
        elif earlier is not None:
            entries = add_from_earlier(entries, collect(earlier, sheet), result)
        elif published:
            entries = carry_over(entries, published, repair, sheet, result)
        else:
            result.held.append("the override needs an earlier release's PDF, or a published list with this framework")
        still_missing = [reference for reference in missing if reference not in entries]
        if still_missing and not result.held:
            result.held.append(f"the earlier {source} also lacks {listed(still_missing)}")
            result.carried = None
    elif missing:
        entries = add_from_spreadsheet(entries, missing)
        result.complete = False
    elif repair:
        result.notes.append("the PDF now has every mapped reference, so its supplement or incomplete override can go")

    if result.held:
        return result

    kinds, headings, names = (override.get(key, {}) for key in ("kinds", "headings", "names"))
    for reference in [*kinds, *headings, *names]:
        if reference not in entries:
            raise OverrideError(f"{reference} is not in the list")
    for reference in [*kinds, *headings]:
        if reference in sheet:
            raise OverrideError(f"{reference} is mapped, so it is always a requirement")

    parents = with_sub_items(entries)
    bans = {reference for reference in parents
            if any(value and BAN_LEAD_IN.search(value)
                   for value in (*entries[reference]["names"], *entries[reference]["texts"]))}
    bans_with_mapped_items = {parent_of(reference, parents) for reference in sheet} & bans
    unread_names, unread_texts, several_texts = [], [], []
    for reference, entry in entries.items():
        name, names_differ = best_value(entry["names"])
        text, texts_differ = best_value(entry["texts"])
        if reference in names:
            name = names[reference]["name"]
        elif names_differ:
            result.notes.append(f"{reference}: no name, because the PDF gives several: "
                                + " / ".join(dict.fromkeys(filter(None, entry["names"]))))
        elif name is None and None in entry["names"]:
            unread_names.append(reference)
        elif name and MID_PHRASE.search(name):
            result.notes.append(f"{reference}: the name may be cut off: {name!r}")
        if texts_differ:
            several_texts.append(reference)
        elif text is None and any(entry["cut_texts"]):
            unread_texts.append(reference)

        if reference in sheet:
            kind = "requirement"
        elif reference in kinds:
            kind = kinds[reference]["kind"]
        elif "published" in entry and entry["unmapped"]:
            kind = entry["published"]["kind"]
        elif is_withdrawn(*entry["names"], *entry["texts"]):
            kind = "withdrawn"
        elif reference in parents:
            kind = override["parents"]["kind"] if "parents" in override else "heading"
        else:
            kind = "requirement"
        if kind == "heading" and reference not in kinds and reference not in headings:
            duties = [value for value in (*entry["names"], *entry["texts"]) if value and states_duty(value)]
            # Wording that is cut off can stop at any word, so only punctuation shows it introduces a list.
            duties += [value for value in (*entry["cut_names"], *entry["cut_texts"])
                       if value and states_duty(value, CUT_LEAD_IN)]
            if not duties and parent_of(reference, parents) in bans_with_mapped_items:
                duties = [value for value in (*entry["names"], *entry["texts"])
                          if value and not NO_TEXT.fullmatch(value)]
            if duties:
                wording = max(duties, key=len)
                # The notes of an automatic build are public, so they may quote only what the list may publish.
                public = text_allowed or wording in (*entry["names"], *entry["cut_names"])
                result.notes.append(f"{reference}: heading that may state an obligation: "
                                    + (repr(wording) if public else "read it in the PDF, its text isn't published"))
        result.requirements.append({
            "reference": reference,
            "kind": kind,
            "name": name,
            "text": text if text_allowed else None,
            "scf_controls": sheet.get(reference, []),
        })

    result.notes += counted(unread_names, "name", "unreadable or possibly cut off in the PDF")
    if text_allowed and (unread_texts or several_texts):
        blank = sum(requirement["text"] is None for requirement in result.requirements)
        result.notes.append(f"{blank} of {len(entries)} entries have no text")
        result.notes += counted(unread_texts, "text", "unreadable or possibly cut off in the PDF")
        result.notes += counted(several_texts, "text", "left out because the PDF gives several")
    return result


# --- Files -----------------------------------------------------------------

def read_overrides(folder, frameworks):
    """{framework header: override}. Files are named after the SCF's Focal Document Identifier."""
    identifiers = {framework.identifier: framework.header for framework in frameworks}
    overrides = {}
    for path in sorted(folder.glob("*.json")):
        override = json.loads(path.read_text(encoding="utf-8"))
        if identifiers.get(path.stem) != override.get("framework"):
            raise OverrideError(f"{path.name}: the spreadsheet has no such framework")
        overrides[override["framework"]] = override
    return overrides


def read_text_allowed(path, frameworks):
    allowed = json.loads(path.read_text(encoding="utf-8"))["frameworks"]
    unknown = set(allowed) - {framework.header for framework in frameworks}
    if unknown:
        raise OverrideError(f"{path.name}: the spreadsheet has no {sorted(unknown)}")
    return allowed


def count_pages(path):
    with pdfplumber.open(path) as pdf:
        return len(pdf.pages)


def read_pages(job):
    path, start, stop = job
    pages = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages[start:stop]:
            pages.append(page_tables(page))
            page.close()
    return path, start, pages


def read_pdfs(paths, jobs):
    """{path: (rows, problems, notes)}, reading long PDFs in parts so they share the workers."""
    parts = defaultdict(dict)
    with Pool(jobs) as pool:
        work = [(path, start, start + PAGES_PER_JOB)
                for path, pages in zip(paths, pool.map(count_pages, paths))
                for start in range(0, pages, PAGES_PER_JOB)]
        for done, (path, start, pages) in enumerate(pool.imap_unordered(read_pages, work), 1):
            parts[path][start] = pages
            print(f"\rread {done} of {len(work)} parts", end="", file=sys.stderr, flush=True)
    print(file=sys.stderr)
    return {path: read_tables([page for start in sorted(parts[path]) for page in parts[path][start]])
            for path in paths}


def write_release(folder, version, published):
    """Write <version>.json with one requirement per line, so releases can be compared, and its index entry."""
    def dump(value):
        return json.dumps(value, ensure_ascii=False)

    frameworks = []
    for header, result in published.items():
        requirements = ",\n".join(dump(requirement) for requirement in result.requirements)
        frameworks.append(f'{dump(header)}: {{"complete": {dump(result.complete)}, "requirements": [\n{requirements}\n]}}')
    content = (f'{{"scf_version": {dump(version)}, "frameworks": {{\n' + ",\n".join(frameworks) + "\n}}\n").encode()

    folder.mkdir(parents=True, exist_ok=True)
    (folder / f"{version}.json").write_bytes(content)
    index_path = folder / "index.json"
    index = json.loads(index_path.read_text(encoding="utf-8")) if index_path.exists() else {}
    index[version] = {"file": f"{version}.json", "sha256": hashlib.sha256(content).hexdigest()}
    index_path.write_text(json.dumps(index, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def published_before(folder, version):
    """(version, frameworks) of the newest list before this release, or None."""
    def key(value):
        return [int(part) for part in value.split(".")]

    index_path = folder / "index.json"
    index = json.loads(index_path.read_text(encoding="utf-8")) if index_path.exists() else {}
    newest = max((other for other in index if key(other) < key(version)), key=key, default=None)
    return read_list(folder / index[newest]["file"]) if newest else None


def read_list(path):
    published = json.loads(path.read_text(encoding="utf-8"))
    return published["scf_version"], published["frameworks"]


def write_report(path, version, results):
    """What the reviewer needs to know about each framework, for tools/review.py."""
    frameworks = {header: {"held": result.held, "notes": result.notes, "carried": result.carried}
                  for header, result in results.items()}
    path.write_text(json.dumps({"scf_version": version, "frameworks": frameworks}, ensure_ascii=False, indent=1) + "\n",
                    encoding="utf-8")


def report(results):
    published = {header: result for header, result in results.items() if not result.held}
    print(f"Published {len(published)} of {len(results)} frameworks")
    for header, result in published.items():
        kinds = Counter(requirement["kind"] for requirement in result.requirements)
        unmapped = sum(r["kind"] == "requirement" and not r["scf_controls"] for r in result.requirements)
        print(f"  {header}: {len(result.requirements)} entries, {kinds['requirement']} requirements ({unmapped} not "
              f"mapped), {kinds['heading']} headings, {kinds['withdrawn']} withdrawn, "
              f"{kinds['informational']} informational{'' if result.complete else ', INCOMPLETE'}")
        if result.carried:
            print(f"    carried over from the {result.carried['from']} list, last read from a PDF in "
                  f"{result.carried['last_read']}: {', '.join(result.carried['references'])}")
        for note in result.notes:
            print(f"    note: {note}")
    print(f"\nHeld for review: {len(results) - len(published)}")
    for header, result in results.items():
        for reason in result.held:
            print(f"  {header}: {reason}")
    return published


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("version", help="SCF release, for example 2026.4")
    parser.add_argument("workbook", type=Path, help="the release's SCF spreadsheet (.xlsx)")
    parser.add_argument("pdfs", type=Path, help="folder of the release's mapping PDFs (scf-strm-*.pdf)")
    parser.add_argument("--earlier-pdfs", type=Path, help="an earlier release's PDFs, for supplement overrides only")
    parser.add_argument("--earlier-list", type=Path, help="the published list that fills a supplement override when "
                        "there is no earlier PDF (default: the newest in requirements/ before this version)")
    parser.add_argument("--output", type=Path, default=TOOLS.parent / "requirements")
    parser.add_argument("--report", type=Path, help="also write the frameworks held and the notes to this JSON file")
    parser.add_argument("--jobs", type=int, default=6, help="worker processes (default 6)")
    args = parser.parse_args()

    frameworks = read_workbook(args.workbook, args.version)
    overrides = read_overrides(TOOLS / "overrides", frameworks)
    text_allowed = read_text_allowed(TOOLS / "text_allowed.json", frameworks)
    published = (read_list(args.earlier_list) if args.earlier_list
                 else published_before(TOOLS.parent / "requirements", args.version))

    current, earlier = {}, {}
    for framework in frameworks:
        override = overrides.get(framework.header, {})
        file = override["pdf_file"]["file"] if "pdf_file" in override else framework.pdf_file
        if (args.pdfs / file).is_file():
            current[framework.header] = args.pdfs / file
        if "supplement" in override and args.earlier_pdfs and (args.earlier_pdfs / file).is_file():
            earlier[framework.header] = args.earlier_pdfs / file
    pdfs = read_pdfs(sorted({*current.values(), *earlier.values()}), args.jobs)

    results = {}
    for framework in frameworks:
        header = framework.header
        if header not in current:
            results[header] = Result(held=[f"no PDF ({framework.pdf_file})"])
            continue
        rows, problems, notes = pdfs[current[header]]
        earlier_rows, earlier_problems, _ = pdfs[earlier[header]] if header in earlier else (None, [], [])
        try:
            results[header] = build_framework(rows, framework.references, overrides.get(header), earlier_rows,
                                              header in text_allowed, problems, earlier_problems,
                                              (published[0], published[1][header])
                                              if published and header in published[1] else None)
        except OverrideError as error:
            raise OverrideError(f"{framework.identifier}.json: {error}") from error
        results[header].notes[:0] = notes

    if args.report:
        write_report(args.report, args.version, results)
    write_release(args.output, args.version, report(results))


if __name__ == "__main__":
    main()
