---
name: deck-qc-audit
description: Audits a consulting presentation deck supplied as a PDF or PowerPoint file (.pdf, .pptx, .ppt) for QC errors and delivers the findings as an Excel workbook with a live Summary dashboard and an Issue Log tracker. Use for "QC this deck into an Excel issue log", "run the deck QC audit", "audit this PDF deck for errors", "pre-send deck audit", "find every inconsistency in this pack", or any deck QC request where the deck is a PDF or the output wanted is an Excel issue tracker with severities, statuses and owners. Covers cross-slide number consistency, recalculated math and CAGRs, headline versus exhibit alignment, sources, footnotes, wording, section flow, chart and table sanity, messaging, and selective external fact checks. Not for QC returned as native PowerPoint comments (qc-pptx suite), fixing or rewriting the deck, or summarizing it.
---

# Deck QC audit

A pre-send audit of a consulting deck by a hostile, detail-oriented reviewer whose only job is to find faults. The output is one Excel workbook, never a summary of the deck and never a findings list in chat.

## Inputs

One deck as .pdf, .pptx or .ppt. If no deck is attached or findable, ask for it and stop. If the user names issue owners, record them; otherwise Owner stays blank. Never invent an owner name.

## Reading the deck

Every slide must be both read as text and seen as an image, because charts, axis labels, superscripts and layout defects often exist only in the rendering.

```
python3 <skill folder>/scripts/qc_workbook.py extract <deck> <work dir>
```

This converts PowerPoint to PDF, then writes `pages.txt` (text per PDF page), `page-NN.jpg` (one image per page) and, for .pptx, `pptx_native.txt` (text, tables and the underlying chart series values). Resolve `<skill folder>` from the environment; do not hard-code it. Read the outputs with the Read tool, not the shell.

View every page image, not a sample. Pages the command reports as having little extractable text are image-only and can be audited only visually. Where a chart's plotted values in `pptx_native.txt` differ from its visible labels or the commentary, that is a finding.

Use the slide numbers printed on the slides. Where they differ from PDF page numbers, give both in every finding, as in `12 (PDF p.14)`.

## The audit

Default posture: the deck contains errors until shown otherwise. Typos are the least valuable finding; the audit is judged on consistency, logic, calculations, source completeness, footnote integrity and message-to-data alignment.

Work in three passes. Do not start logging until the first is complete, because cross-slide errors are invisible slide by slide.

**Pass 1, metric ledger.** Go through the whole deck and record every repeated or load-bearing datapoint with its slide: market size, revenue, enrollment, growth, share, counts of sites or institutions, capacity, CAGR, population, dates and timelines, named company or market facts. Record the stated section order from the agenda and dividers. Keep the ledger as a working file.

**Pass 2, slide by slide.** On each slide check the headline, subheadline or takeaway, body text, chart titles, axis labels, legends, table values, annotations, callouts, footnotes, sources, and page or section labels against the eleven checks below.

**Pass 3, cross-slide and derived.** Tie out the ledger: every instance of the same metric must agree, and so must everything the numbers imply. Executive summary against detail slides, main storyline against backup.

### Checks

1. **Direct consistency.** The same market size, count, date, or fact stated differently on two slides for the same scope and year.
2. **Indirect consistency.** What the numbers imply must also hold: start and end values against a stated increment; shares against absolute values; components against totals; segment values against a market total given elsewhere; "fastest-growing", "largest" or ranking claims against the data shown; growth commentary against the actual trend.
3. **Math.** Recompute every sum, difference, product, ratio, percentage, percentage-point change, average, subtotal, index, year-on-year growth, implied share and implied contribution. Compute with code, not by eye.
4. **CAGR and growth.** For every stated rate, confirm start year, end year, start value, end value and number of periods, then recalculate. Flag a period count that treats years inclusively, a "CAGR" that is really a simple average, and percent confused with percentage points.
5. **Headline, message and exhibit.** The headline, chart title and takeaway must be supported by the exhibit. Flag overstatement, a conclusion directionally opposite to the data, and a chart that disagrees with its source note or table.
6. **Sources.** Every slide with quantitative or qualitative factual content needs a source. Agenda, divider, setup and purely schematic slides do not. Flag missing sources and sources that are incomplete, vague, placeholder-like, or inconsistent with the content.
7. **Footnotes and superscripts.** Check both directions: each marker in the body has a note, each note has a marker. Flag skipped or duplicated numbering, mismatched symbols, and notes unrelated to the marked text.
8. **Text.** Incomplete sentences or headlines, broken phrasing, grammar, spelling, wrong tense, duplicated words, leftover placeholder text, inconsistent terminology, truncation that changes meaning. Flag only errors that are reasonably clear.
9. **Section flow.** The deck follows the order it announces; dividers match content; "next section" and appendix references point to the right place; no missing, repeated or out-of-sequence pages.
10. **Chart and table sanity.** Wrong years on axes, inconsistent units, mislabeled series, legend not matching categories, headline geography differing from the chart's, table totals not matching rows, percentages not summing where they should, rounding or decimal inconsistency that creates apparent errors, bars or labels that contradict the takeaway.
11. **Messaging.** Statements that contradict the deck's stated objective, claims stronger than the evidence, inconsistent naming of the client, market, geography or segment, an implication that conflicts with an earlier slide, sequencing that breaks the storyline.

### External fact checks

Use secondary research selectively: only on claims that look suspicious or implausible at face value and are material to the argument. Do not re-fact-check routine statements. A finding from this check must carry the claim, a direct URL to an accessible source, the reference point in that source, and the words "confirmed external fact error" or "likely external fact error". A claim that could not be verified is "likely" at most, never "confirmed".

### What counts as a finding

- A reasonable basis in the deck or in a cited public source. Do not invent issues, evidence or corrections.
- If the deck itself clearly resolves an apparent inconsistency (a footnote, a stated scope difference), it is not a finding.
- If something looks wrong but cannot be proven from the page, log it with severity Likely QC issue and say what to check manually. When in doubt between logging a plausible issue and dropping it, log it.
- One row per distinct issue. A cross-slide conflict is one issue listing every affected slide, not one row per slide.

Every finding states what is wrong, where, why it matters, what it conflicts with, and the fix. For calculations, give the published value, the recalculated value, the inputs and the method. For source and footnote issues, name the missing or mismatched reference. Suggest a correction only when the deck or a source supports it; otherwise state what must be verified.

### Severity

- **Critical**: materially undermines the credibility or correctness of the deck. Contradictory core numbers, wrong CAGR or growth rates, wrong totals, unsupported key conclusions, missing sources on substantive fact-based slides, major footnote or source integrity failures, confirmed high-materiality external fact errors.
- **Major**: an important QC issue that should be fixed before sharing.
- **Minor**: wording, formatting or small consistency issue.
- **Likely QC issue**: suspected, needs manual verification. Never present these as confirmed.

### Categories

Use one of: Direct inconsistency, Indirect inconsistency, Calculation error, CAGR / growth error, Headline-content mismatch, Chart-title mismatch, Missing source, Footnote / superscript mismatch, Grammar / wording, Section flow / structure, Table / chart sanity issue, Messaging inconsistency, External fact sanity issue, Likely QC issue.

## The workbook

The workbook is built by the script from a findings file, so its formulas, dropdowns and formatting are the same every run. Hand-building the workbook, writing counts as static values, or adding a sheet are violations of the output contract.

Write the findings with the Write tool to a JSON file:

```json
{
  "deck": "<deck file name>",
  "issues": [
    {
      "id": "QC-001",
      "slides": "4, 17 (PDF p.5, p.19)",
      "category": "Direct inconsistency",
      "severity": "Critical",
      "what_is_wrong": "First sentence is a concise statement of the issue. Detail follows.",
      "why_it_is_a_problem": "...",
      "evidence": "Slide 4 states ...; slide 17 states ...",
      "suggested_fix": "...",
      "owner": ""
    }
  ]
}
```

IDs are unique and stable (QC-001, QC-002, ...). Lead `what_is_wrong` with one concise sentence, since the Summary's Top 10 list displays that field. Omit `status`; every new issue starts as Not Resolved. If nothing was found, pass an empty `issues` list and still build the workbook.

```
python3 <skill folder>/scripts/qc_workbook.py build <findings.json> <output folder>/<deck name> - QC log.xlsx
```

The script rejects findings with missing fields, duplicate IDs, invalid severities, or external fact issues lacking a URL and a confirmed-or-likely label. Fix the JSON and rerun the identical command. It then recalculates the workbook and compares the Summary against the findings.

The result has exactly two sheets:

- **Summary**: status check banner, counts and resolution percentages by severity with a Total row, data checks for blank or invalid entries, and the Top 10 unresolved issues, all formulas driven by the Issue Log.
- **Issue Log**: the single source of truth. An Excel table with the ten columns Issue ID, Slide number(s), Issue category, Severity, What is wrong, Why it is a problem, Conflicting slide / evidence, Suggested fix, Issue status, Owner; a status dropdown; severity and status colors.

Formulas, dropdowns and formatting extend to row 1001 of the Issue Log. A deck with more issues than that needs the `LAST` constant in the script raised.

## Done when

- Every slide has been viewed as an image and read as text, and every stated CAGR, growth rate, total and percentage in the deck has been recalculated.
- Every metric in the ledger that appears more than once has been tied out.
- The build command printed `RECALC CHECK PASSED`. If it printed `RECALC CHECK SKIPPED`, say so in the reply.
- The workbook is saved to the user's output folder and shared as a file.

The reply is short: the workbook, the issue count by severity, and the two or three most damaging findings. State any coverage limit plainly, for example image-only pages, an unreadable chart, or external claims that could not be checked. Do not paste the issue list into chat.

## Shell use

Two command shapes only: the `extract` and `build` calls above. Write the findings file and any calculation scratch with the Write tool as named files and run them with `python3 <file>.py`; no `python -c`, no heredocs. Install a package only if an import fails.
