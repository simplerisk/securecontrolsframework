#!/usr/bin/env python3
"""Accept an automatic build and describe it for its reviewer. See tools/README.md.

    review.py accept 2026.4 built-folder body.md
    review.py issue body.md [--version 2026.4] [--log build.log] [--run URL] [--compare URL] [--failed JOB ...]

These run with write permission, so they use only the standard library and treat the build's files as
untrusted: every value is checked, and the SCF's wording is shown as code so Markdown can't act on it.
"""

import argparse
import hashlib
import json
import re
import sys
from collections import Counter
from pathlib import Path

TOOLS = Path(__file__).resolve().parent
KINDS = ("requirement", "heading", "withdrawn", "informational")
FIELDS = {"reference", "kind", "name", "text", "scf_controls"}
MAX_BODY = 60_000  # GitHub allows 65,536 characters
MAX_LINE = 400
COUNTS = ("mapped", "unmapped", "heading", "withdrawn", "informational")

# Notes that only count what the PDF did not print. The rest ask for a decision.
COUNT_NOTE = re.compile(r"\d+ (names?|texts?) (unreadable|left out)|\d+ of \d+ entries have no text"
                        r"|page \d+: skipped a row|.*: named .* in the earlier (PDF|list)$")


class BuildError(Exception):
    """The build's files are not what the build writes."""


# --- Accepting -------------------------------------------------------------

def is_strings(value):
    return isinstance(value, list) and all(isinstance(item, str) for item in value)


def check_list(built, version, text_allowed):
    """Raise BuildError unless this is a requirement list that may be published."""
    if not isinstance(built, dict) or set(built) != {"scf_version", "frameworks"} or built["scf_version"] != version:
        raise BuildError(f"not a requirement list for SCF {version}")
    if not isinstance(built["frameworks"], dict) or not built["frameworks"]:
        raise BuildError("the list has no frameworks")
    for header, framework in built["frameworks"].items():
        if (not isinstance(framework, dict) or set(framework) != {"complete", "requirements"}
                or not isinstance(framework["complete"], bool) or not isinstance(framework["requirements"], list)
                or not framework["requirements"]):
            raise BuildError(f"{header!r} is not a list of requirements")
        seen = set()
        for entry in framework["requirements"]:
            if (not isinstance(entry, dict) or set(entry) != FIELDS or entry["kind"] not in KINDS
                    or not isinstance(entry["reference"], str) or not entry["reference"]
                    or not isinstance(entry["name"], (str, type(None)))
                    or not isinstance(entry["text"], (str, type(None)))
                    or not is_strings(entry["scf_controls"])):
                raise BuildError(f"{header!r} has an entry with unexpected contents")
            if entry["reference"] in seen:
                raise BuildError(f"{header!r} lists {entry['reference']!r} twice")
            seen.add(entry["reference"])
            if entry["scf_controls"] and entry["kind"] != "requirement":
                raise BuildError(f"{header!r}: {entry['reference']!r} is mapped but is not a requirement")
            if entry["text"] is not None and header not in text_allowed:
                raise BuildError(f"{header!r} has text, but is not in text_allowed.json")


def is_carried(value):
    return value is None or (isinstance(value, dict) and set(value) == {"from", "last_read", "references"}
                             and is_strings([value["from"], value["last_read"]]) and is_strings(value["references"]))


def check_report(report, version):
    if (not isinstance(report, dict) or report.get("scf_version") != version
            or not isinstance(report.get("frameworks"), dict)
            or not all(isinstance(entry, dict) and is_strings(entry.get("held")) and is_strings(entry.get("notes"))
                       and is_carried(entry.get("carried"))
                       for entry in report["frameworks"].values())):
        raise BuildError(f"not a build report for SCF {version}")


def accept(version, built, requirements, text_allowed):
    """Copy a checked list into requirements/, index it, and return (list, report, previous version and list)."""
    if not re.fullmatch(r"\d{4}(\.\d+)+", version):
        raise BuildError("the version must look like 2026.4")
    content = (built / f"{version}.json").read_bytes()
    new, report = json.loads(content), json.loads((built / "report.json").read_bytes())
    check_list(new, version, text_allowed)
    check_report(report, version)

    index_path = requirements / "index.json"
    index = json.loads(index_path.read_text(encoding="utf-8"))
    previous = previous_version(index, version)
    old = json.loads((requirements / index[previous]["file"]).read_text(encoding="utf-8")) if previous else None
    (requirements / f"{version}.json").write_bytes(content)
    index[version] = {"file": f"{version}.json", "sha256": hashlib.sha256(content).hexdigest()}
    index_path.write_text(json.dumps(index, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    return new, report, previous, old


def previous_version(index, version):
    def key(value):
        return [int(part) for part in value.split(".")]
    return max((other for other in index if key(other) < key(version)), key=key, default=None)


# --- Describing ------------------------------------------------------------

def code(value, limit=MAX_LINE):
    """Show untrusted words as inline code: no links, mentions, HTML or line breaks."""
    value = re.sub(r"\s+", " ", value).replace("`", "'").strip()
    value = value if len(value) <= limit else value[:limit] + "…"
    return f"`{value or ' '}`"


def cell(value):
    return code(value).replace("|", "\\|")


def count(framework):
    counts = Counter()
    for entry in framework["requirements"]:
        kind = entry["kind"]
        counts[("mapped" if entry["scf_controls"] else "unmapped") if kind == "requirement" else kind] += 1
    return counts


def total(built):
    return sum((count(framework) for framework in built["frameworks"].values()), Counter())


def section(title, lines, empty):
    return [f"## {title}", "", *(lines or [empty]), ""]


def change(before, after):
    return f"{after:,}" if before == after else f"{before:,} → {after:,}"


def describe_changes(new, old, previous, report):
    if old is None:
        return ["This is the first list, so there is nothing to compare it with."]
    now, then = new["frameworks"], old["frameworks"]
    lines = []
    for title, names in (("Added", [name for name in now if name not in then]),
                         ("Removed", [name for name in then if name not in now])):
        lines += [f"**{title}: {len(names)}**", ""]
        for name in names:
            held = report["frameworks"].get(name, {}).get("held")
            why = "" if title == "Added" else " (held, see above)" if held else " (not in this spreadsheet)"
            lines.append(f"- {code(name)}{why}")
        lines += [""] if names else []
    changed = [(name, count(then[name]), count(now[name])) for name in now if name in then]
    changed = [(name, a, b) for name, a, b in changed
               if (a["mapped"], a["unmapped"]) != (b["mapped"], b["unmapped"])]
    lines.append(f"**Different number of requirements: {len(changed)}**")
    if changed:
        lines += ["", f"| Framework | Mapped, {previous} → now | Unmapped, {previous} → now |", "|---|---|---|"]
        lines += [f"| {cell(name)} | {change(a['mapped'], b['mapped'])} | {change(a['unmapped'], b['unmapped'])} |"
                  for name, a, b in changed]
    return lines


def pr_body(version, new, report, previous, old, run=None):
    held = {name: entry["held"] for name, entry in report["frameworks"].items() if entry["held"]}
    decide, counted = [], []
    for name, entry in report["frameworks"].items():
        if name in new["frameworks"]:
            for note in entry["notes"]:
                (counted if COUNT_NOTE.match(note) else decide).append(f"- {code(name)}: {code(note)}")
    carried = [f"- {code(name)}, {len(entry['carried']['references'])} entries from the {code(entry['carried']['from'])} "
               f"list, last read from a PDF in {code(entry['carried']['last_read'])}: "
               + ", ".join(code(reference) for reference in entry["carried"]["references"])
               for name, entry in report["frameworks"].items() if entry.get("carried") and not entry["held"]]
    incomplete = [f"- {code(name)}" for name, framework in new["frameworks"].items() if not framework["complete"]]
    now, then = total(new), total(old) if old else None

    lines = [
        f"The requirement list for SCF {version}, built automatically from the SCF's spreadsheet and mapping PDFs"
        + (f" by [this run]({run})." if run else "."), "",
        "**Merging publishes it to SimpleRisk users.** Before merging, read the held frameworks and the notes, and "
        "spot-check some requirements against their PDFs, as `tools/README.md` describes. To change a decision, add an "
        "override to this branch, then run the workflow again **from this branch**.", "",
        "| | " + (f"{previous} | " if old else "") + f"{version} |", "|---|---|" + ("---|" if old else ""),
        "| Frameworks | " + (f"{len(old['frameworks']):,} | " if old else "") + f"{len(new['frameworks']):,} |",
    ]
    for kind in COUNTS:
        label = {"mapped": "Mapped requirements", "unmapped": "Unmapped requirements", "heading": "Headings"}.get(
            kind, kind.capitalize())
        lines.append(f"| {label} | " + (f"{then[kind]:,} | " if old else "") + f"{now[kind]:,} |")
    lines.append("")
    if carried:
        lines += ["## Carried over, not read from this release's PDFs", "",
                  "These PDFs are still cut short, so the names and text below are our earlier list's. The mappings are "
                  "this release's. **Check that the requirements themselves haven't changed**, and report the PDFs to "
                  "the SCF. The override in `tools/overrides/` can go once a PDF is whole.", "", *carried, ""]
    lines += section(f"Frameworks held: {len(held)}",
                     [f"- {code(name)}: {'; '.join(code(reason) for reason in dict.fromkeys(reasons))}"
                      for name, reasons in held.items()], "None.")
    lines += section("Changes" + (f" since {previous}" if old else ""),
                     describe_changes(new, old, previous, report), "None.")
    lines += section(f"Notes to review: {len(decide)}", decide, "None.")
    lines += section(f"Marked incomplete: {len(incomplete)}", incomplete, "None.")
    lines += section(f"Names and text the PDFs don't give whole: {len(counted)}", counted, "None.")
    return fit(lines, "The rest is in `report.json`, in the files attached to the run.")


def fit(lines, rest):
    """As many whole lines as a pull request or issue can hold."""
    kept, size = [], 0
    for at, line in enumerate(lines):
        size += len(line) + 1
        if size > MAX_BODY:
            return "\n".join([*kept, "", f"**{len(lines) - at} more lines don't fit here.** {rest}"]) + "\n"
        kept.append(line)
    return "\n".join(kept).rstrip() + "\n"


def issue_body(version, failed, log, run, compare):
    """One body for the one open issue. log is the build's output, which quotes downloaded files."""
    log = "\n".join(line.rsplit("\r", 1)[-1] for line in log.replace("\r\n", "\n").split("\n")).strip()
    log = re.sub(r"`{3,}", "'''", log)[-MAX_BODY // 2:]
    lines = [f"The requirement list for {f'SCF {version}' if version else 'the latest SCF release'} was not proposed. SimpleRisk still works, "
             "but can't show that release's unmapped requirements until its list is merged.", ""]
    lines += [f"- Failed: {', '.join(code(job) for job in failed)}"] if failed else []
    lines += [f"- Run: {run}"] if run else []
    lines += [f"- The list was built and pushed, but the pull request could not be opened. [Open it here]({compare}), "
              "as a draft. Its text is in the run's summary."] if compare else []
    lines += ["", "`tools/README.md` explains what each stop means. Fix it and run the workflow by hand, or build the "
              "list locally, then close this issue. Each failed run updates this text.", ""]
    lines += ["```text", log, "```"] if log else ["There is no build output. See the run."]
    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("accept", help="check a build, add it to requirements/ and describe it")
    command.add_argument("version")
    command.add_argument("built", type=Path, help="folder with <version>.json and report.json")
    command.add_argument("body", type=Path, help="where to write the pull request's text")
    command.add_argument("--run", help="the workflow run's address")
    command.add_argument("--requirements", type=Path, default=TOOLS.parent / "requirements")
    command = commands.add_parser("issue", help="describe a build that stopped")
    command.add_argument("body", type=Path)
    command.add_argument("--version")
    command.add_argument("--log", type=Path)
    command.add_argument("--run")
    command.add_argument("--compare", help="address that opens the pull request by hand")
    command.add_argument("--failed", nargs="*", default=[])
    args = parser.parse_args()

    if args.command == "issue":
        log = args.log.read_text(encoding="utf-8", errors="replace") if args.log and args.log.is_file() else ""
        body = issue_body(args.version, args.failed, log, args.run, args.compare)
    else:
        allowed = json.loads((TOOLS / "text_allowed.json").read_text(encoding="utf-8"))["frameworks"]
        try:
            accepted = accept(args.version, args.built, args.requirements, allowed)
        except (BuildError, OSError, ValueError) as error:
            sys.exit(f"Refused the build: {error}")
        body = pr_body(args.version, *accepted, args.run)
    args.body.write_text(body, encoding="utf-8")


if __name__ == "__main__":
    main()
