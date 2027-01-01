# Requirement lists

`requirements/<SCF version>.json` lists every requirement of each framework the SCF covers, in the
framework's own order, including the ones no SCF control maps to. SimpleRisk downloads the file for
its installed SCF version. `requirements/index.json` names the file and its SHA-256.

Numbers, names, text and mappings are the SCF's own ([terms](https://securecontrolsframework.com/terms-conditions/)).
`kind` is ours: `requirement`, `heading`, `withdrawn` or `informational`. Mapped entries are always
requirements. An unmapped entry is a heading if it has sub-items, and withdrawn if the PDF marks it so
or says only something like "Repealed" or "[Reserved]", alone, with a date or after a title. Numbers are
published exactly as printed, so two that differ only in case or an accent are two entries: compare them as
exact strings.

## Automatic builds

`.github/workflows/requirement-lists.yml` looks for a new SCF release every Monday and Thursday. It builds the list
and opens a **draft pull request** that shows the frameworks held, the notes to review and what changed since the
previous list. It never merges. **Merging publishes the list to SimpleRisk users**, so review it first (step 4 below).

- **By hand:** Actions → Requirement lists → Run workflow. Leave the version empty for the latest release.
- **To change a decision:** commit the override to the pull request's branch, then run the workflow *from that
  branch*. It builds again and updates the pull request. A scheduled run never touches an existing branch.
- **To drop a proposal and start over:** close the pull request and delete its branch.

`find_release.py` finds the files. The version is the one in the spreadsheet's file name, as SimpleRisk reads it. The
mapping PDFs are at the addresses in the spreadsheet, and **each SCF release overwrites them**, so only the current
release can be built automatically.

If a run stops, it opens or updates one issue with the output:

| Stop | What to do |
|---|---|
| PDFs "not marked as SCF" the version | The SCF may still be publishing them. Try again in a few days. If one PDF stays behind, build locally |
| PDFs "not at" their address, or HTTP 403 | They moved, or the site refuses GitHub's servers. Build locally, and fix `PDF_FOLDER` if they moved |
| An override's number or framework is gone | Check the PDF, then update or remove the override on `main`. Run it again |
| "Refused the build" | The build wrote something a list can't have. Look at the files attached to the run |
| The pull request could not be opened | Use the link in the issue, and check that the repository lets GitHub Actions create pull requests |

GitHub turns off schedules in public repositories after 60 days without activity. A job in the workflow re-enables it
on every scheduled run, which is meant to prevent that. If no run appears for a week, enable the workflow on the Actions page.

## Build a release by hand

1. Install and test (Python 3.11 or later):

   ```bash
   python3 -m venv /tmp/scf && /tmp/scf/bin/pip install -r tools/requirements.txt
   /tmp/scf/bin/python -m pytest tools/tests
   ```

2. Download the release's spreadsheet and its mapping PDFs. Don't commit them:

   ```bash
   gh api "repos/securecontrolsframework/securecontrolsframework/releases?per_page=100" > /tmp/releases.json
   /tmp/scf/bin/python tools/find_release.py fetch 2026.4 /tmp/releases.json /tmp/scf-2026.4
   ```

   If this stops, download the files yourself into the same folders.
3. Build. This takes 25 to 45 minutes with the default six workers:

   ```bash
   /tmp/scf/bin/python tools/build_requirements.py 2026.4 /tmp/scf-2026.4/scf.xlsx /tmp/scf-2026.4/pdfs
   ```

4. Review the frameworks held and the notes. Spot-check some requirements against their PDFs, then commit.

## Held frameworks

The spreadsheet decides what is mapped. A framework is held, and left out of the file, when its PDF
has no rows, lacks a requirement the spreadsheet maps, says "No Relationship" for one it maps, or
can't be read reliably. Being held is a safe result. Don't add an override to get a framework
published unless you have confirmed the facts in the PDF.

A name or text that looks cut off in the PDF is published as `null`, and the build lists those names, and
those texts where text is published. A cut that leaves no trace can't be detected.

## Notes to review

The notes of an automatic build are public, so they don't quote text that `text_allowed.json` doesn't list.

- **"heading that may state an obligation"**: an unmapped entry with sub-items whose own wording seems to set
  a duty, checked even where the text isn't published. Read it. It is a `requirement` if it is a ban or duty
  on the organization that makes sense without its list, whatever punctuation it ends with: the sub-items only
  give exceptions, conditions, deadlines, examples or contents ("may not share a report unless:", "must give a
  clear notice that includes:"). Add it to `kinds`. It stays a heading if it can't be understood without its
  list ("must:", "the plan shall include:"), if its sub-items repeat it, or if it is a title, a definition, a
  permission, an exception or a duty of a regulator. Record why in `headings`, and the note goes away. If the
  framework's text isn't published, don't quote it in the reason. The note looks for usual duty words and
  endings, and for items under a parent that ends in a ban ("are prohibited:", "may not:") when another of its
  items is mapped. It can miss an unusual sentence, or an item that is only a duty because its parent says
  "must:", so also skim the unmapped headings of a new framework.
- **"the name may be cut off"**: the name ends in a comma or a word like "of". Look at the PDF. Add a
  `names` entry: `null` if the PDF cuts it off, or the same name if it is whole.

## Overrides

`tools/overrides/<Focal Document Identifier>.json`. Every entry needs a `reason`. A `kinds`,
`headings` or `names` entry whose number is gone stops the build, as does a
`kinds` or `headings` entry for a number that is now mapped.

| Setting | Use |
|---|---|
| `framework` | The spreadsheet's column header, on one line. Required |
| `pdf_file` | `file`, when the spreadsheet's URL names the wrong one |
| `supplement` | The PDF is cut short and an earlier release has the rest. `missing` lists the mapped numbers absent from this release's PDF, and `last_read` names the release whose PDF last had them. Held if the two differ in numbers or order. See below |
| `incomplete` | As `supplement`, with no PDF to fill the gap. The `missing` numbers come from the spreadsheet, without names, and the list is marked `"complete": false` |
| `kinds` | `{number: {kind, reason}}` for unmapped entries, such as definitions (`informational`) or a parent with its own duty (`requirement`) |
| `headings` | `{number: reason}` for reviewed entries that stay headings |
| `parents` | `{kind, reason}` for every unmapped entry with sub-items, when a framework has no headings |
| `names` | `{number: {name, reason}}` where the PDF cuts off the SCF's name. `null` publishes no name |

`supplement` and `incomplete` apply only while `missing` matches exactly, so a new gap is held again.

### Filling a PDF that is cut short

A `supplement` is filled from the newest list in `requirements/` before the release being built (`--earlier-list` names
another). To use PDFs instead, save an earlier release's in a folder and pass `--earlier-pdfs`.

- From a list, only entries after the end of this release's PDF are carried over. Names and text stay as we published
  them, and text only where it may still be published. Mappings always come from the new spreadsheet.
- An unmapped entry keeps its published kind, unless `kinds` changes it.
- The pull request lists every carried entry, the list it came from and its `last_read` release, **every time**. An old
  `last_read` means nobody has seen those entries in a PDF since then, so check them against the publisher's own document.
- If the readable part of the PDF gains, loses or reorders a number, or the gap's mapped numbers change, the framework is
  held. Check the change, then update `missing`, or build by hand with an earlier PDF.
- Only the newest earlier list is used. If a framework is missing from it because it was held, name an older list that
  has it with `--earlier-list` and build by hand.
- When a PDF is whole again, a note says so. Remove the override then. If you reviewed the entries in a newer PDF, update
  `last_read`.

`tools/text_allowed.json` lists the frameworks whose requirement text may be published.
