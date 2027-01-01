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

## Build a release

1. Download the release's spreadsheet and its mapping PDFs (`scf-strm-*.pdf`). Don't commit them.
2. Install and test (Python 3.11 or later):

   ```bash
   python3 -m venv /tmp/scf && /tmp/scf/bin/pip install -r tools/requirements.txt
   /tmp/scf/bin/python -m pytest tools/tests
   ```

3. Build. This takes 25 to 45 minutes with the default six workers:

   ```bash
   /tmp/scf/bin/python tools/build_requirements.py 2026.4 "path/to/scf.xlsx" path/to/pdfs \
       --earlier-pdfs path/to/2026.3/pdfs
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
| `supplement` | The PDF is cut short and an earlier release's PDF has the rest. `missing` lists the mapped numbers absent from this release's PDF. Held if the two PDFs differ in numbers or order |
| `incomplete` | As `supplement`, with no PDF to fill the gap. The `missing` numbers come from the spreadsheet, without names, and the list is marked `"complete": false` |
| `kinds` | `{number: {kind, reason}}` for unmapped entries, such as definitions (`informational`) or a parent with its own duty (`requirement`) |
| `headings` | `{number: reason}` for reviewed entries that stay headings |
| `parents` | `{kind, reason}` for every unmapped entry with sub-items, when a framework has no headings |
| `names` | `{number: {name, reason}}` where the PDF cuts off the SCF's name. `null` publishes no name |

`supplement` and `incomplete` apply only while `missing` matches exactly, so a new gap is held again.

`tools/text_allowed.json` lists the frameworks whose requirement text may be published.
