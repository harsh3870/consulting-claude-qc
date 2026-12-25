# deck-qc-audit

A Claude skill that audits a consulting presentation deck for QC errors and delivers the findings as an Excel issue tracker.

Give it a deck as a PDF or PowerPoint file. It reviews every slide as a critical pre-send reviewer would, cross-checks slides against one another, and returns one Excel workbook with a live Summary dashboard and an Issue Log.

## What it checks

1. Direct inconsistencies: the same number, date or fact stated differently across slides
2. Indirect inconsistencies: totals, shares, increments and rankings that do not reconcile
3. Math: sums, percentages, ratios, averages and year-on-year growth, recalculated
4. CAGR and growth rates: start and end values, period count, recalculated rate
5. Headline, message and exhibit alignment
6. Missing, vague or placeholder sources
7. Footnote and superscript integrity, in both directions
8. Text errors: grammar, spelling, incomplete sentences, leftover placeholders
9. Section flow and structure against the agenda
10. Chart and table sanity: axes, units, legends, totals, rounding
11. Messaging and terminology consistency
12. Selective external fact checks on suspicious, high-materiality claims

## What you get

One `.xlsx` file with exactly two sheets.

**Summary**

- A status banner: `ALL ISSUES RESOLVED`, `ALL ISSUES ARE NOT YET RESOLVED` or `NO ISSUES FOUND`
- Issue counts by severity with % Resolved, % Won't Resolve, % Not Resolved and % Addressed
- Data checks that flag blank or invalid statuses, invalid severities and duplicate IDs
- The top 10 unresolved issues to fix first, ranked by severity then Issue ID

**Issue Log**

- One row per issue: Issue ID, Slide number(s), Issue category, Severity, What is wrong, Why it is a problem, Conflicting slide / evidence, Suggested fix, Issue status, Owner
- Severity levels: Critical, Major, Minor, Likely QC issue (color coded)
- A status dropdown: Not Resolved, Resolved, Won't Resolve (color coded)

The Summary is driven entirely by formulas on the Issue Log, so it updates as you change statuses or add issues. Formulas, dropdowns and formatting cover up to 1,000 issue rows.

## Repository contents

```
deck-qc-audit/
  SKILL.md                  Instructions Claude follows when the skill runs
  scripts/
    qc_workbook.py          Extracts the deck and builds the Excel workbook
README.md
```

## Installation

**Claude desktop or web app**

1. Download this repository and zip the `deck-qc-audit` folder, so the zip contains `deck-qc-audit/SKILL.md` at its top level.
2. In Claude, open Settings, go to the skills section, and upload the zip.
3. Make sure code execution and file creation are enabled, since the skill runs a Python script.

**Claude Code**

Copy the `deck-qc-audit` folder into `~/.claude/skills/` (personal) or `.claude/skills/` inside a project.

Menu names change between Claude versions. If these steps do not match what you see, check the current skills documentation at https://support.claude.com.

## Usage

Attach a deck and ask, for example:

- "QC this deck into an Excel issue log"
- "Run the deck QC audit on this PDF"
- "Pre-send deck audit"
- "Find every inconsistency in this pack"

To assign owners, name them in the request. Otherwise the Owner column is left blank.

## Requirements

The script runs in the environment where Claude executes code and needs:

- Python 3 with `openpyxl`, and `python-pptx` for PowerPoint input
- LibreOffice (`soffice`) to convert PowerPoint to PDF and to recalculate the workbook for the formula check
- Poppler (`pdftotext`, `pdftoppm`) to extract page text and page images

Claude's standard code execution environment includes all of these. Without LibreOffice, PDF input still works, but the formula check is skipped and PowerPoint input cannot be converted.

## Running the script directly

The script can also be used on its own.

```
python3 deck-qc-audit/scripts/qc_workbook.py extract <deck.pdf|.pptx|.ppt> <out_dir>
python3 deck-qc-audit/scripts/qc_workbook.py build <findings.json> <out.xlsx>
```

`extract` writes per-page text, per-page images and, for `.pptx`, the underlying chart and table data. `build` validates a findings file and produces the workbook. The findings format is documented at the top of the script and in `SKILL.md`.

## Limitations

- The audit is performed by an AI model. It will miss some errors and raise some false positives. Treat the log as a first-pass review, not a sign-off.
- Findings marked "Likely QC issue" are suspected, not confirmed, and need manual verification.
- External fact checks are selective, not exhaustive.
- Slides that are images only (scanned pages, pasted screenshots) can be checked visually but not by text extraction.
- Do not upload confidential decks to any environment that is not approved for that material.
