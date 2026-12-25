#!/usr/bin/env python3
"""Runner for the deck-qc-audit skill. Run this, do not read it into context.

Verbs:
  extract <deck.pdf|.pptx|.ppt> <out_dir>   Convert the deck to PDF if needed, write per-page
                                            text, per-page images and (pptx) native chart and
                                            table data, so every slide can be read and seen.
  build <findings.json> <out.xlsx>          Validate the findings, build the two-sheet QC
                                            workbook with live formulas, then recalculate it
                                            and check for formula errors.

Findings JSON:
  {"deck": "<deck file name>",
   "issues": [{"id": "QC-001", "slides": "12 (PDF p.14)", "category": "...",
               "severity": "Critical|Major|Minor|Likely QC issue",
               "what_is_wrong": "...", "why_it_is_a_problem": "...",
               "evidence": "...", "suggested_fix": "...",
               "owner": "", "status": "Not Resolved"}]}
  owner and status are optional (blank and Not Resolved by default).
"""
import json
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SEVERITIES = ["Critical", "Major", "Minor", "Likely QC issue"]
STATUSES = ["Not Resolved", "Resolved", "Won't Resolve"]
CATEGORIES = [
    "Direct inconsistency", "Indirect inconsistency", "Calculation error",
    "CAGR / growth error", "Headline-content mismatch", "Chart-title mismatch",
    "Missing source", "Footnote / superscript mismatch", "Grammar / wording",
    "Section flow / structure", "Table / chart sanity issue",
    "Messaging inconsistency", "External fact sanity issue", "Likely QC issue",
]
HEADERS = ["Issue ID", "Slide number(s)", "Issue category", "Severity", "What is wrong",
           "Why it is a problem", "Conflicting slide / evidence", "Suggested fix",
           "Issue status", "Owner"]
FIELDS = ["id", "slides", "category", "severity", "what_is_wrong",
          "why_it_is_a_problem", "evidence", "suggested_fix", "status", "owner"]
WIDTHS = [11, 16, 24, 16, 48, 44, 48, 48, 16, 16]
LAST = 1001  # formulas, validation and formatting cover Issue Log rows 2..LAST
ERRORS = ("#DIV/0!", "#N/A", "#NAME?", "#REF!", "#VALUE!", "#NUM!", "#NULL!", "Err:")

SEV_STYLE = {  # fill, font
    "Critical": ("C00000", "FFFFFF"),
    "Major": ("ED7D31", "000000"),
    "Minor": ("FFE699", "000000"),
    "Likely QC issue": ("BDD7EE", "000000"),
}
STATUS_STYLE = {
    "Not Resolved": ("D9D9D9", "000000"),
    "Resolved": ("C6EFCE", "006100"),
    "Won't Resolve": ("FFEB9C", "7F6000"),
}


def die(msg):
    print("ERROR: " + msg)
    sys.exit(1)


def soffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


# ----------------------------------------------------------------------------- extract
def extract(deck, out_dir):
    deck, out = Path(deck), Path(out_dir)
    if not deck.exists():
        die(f"deck not found: {deck}")
    out.mkdir(parents=True, exist_ok=True)
    ext = deck.suffix.lower()
    pdf = deck
    if ext in (".pptx", ".ppt"):
        exe = soffice()
        if not exe:
            die("LibreOffice not found; cannot render the deck. Ask for a PDF export.")
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(deck)],
                       check=True, capture_output=True, timeout=600)
        pdf = out / (deck.stem + ".pdf")
        if not pdf.exists():
            die("PDF conversion produced no file")
    elif ext != ".pdf":
        die("deck must be .pdf, .pptx or .ppt")

    pages = []
    if shutil.which("pdftotext"):
        raw = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True,
                             text=True, errors="replace").stdout
        pages = raw.split("\f")
        if pages and not pages[-1].strip():
            pages.pop()
    else:
        try:
            import pdfplumber
            with pdfplumber.open(str(pdf)) as doc:
                pages = [p.extract_text() or "" for p in doc.pages]
        except ImportError:
            print("WARNING: no PDF text extractor available; read the PDF pages directly")
    with open(out / "pages.txt", "w", encoding="utf-8") as f:
        for i, t in enumerate(pages, 1):
            f.write(f"\n===== PDF page {i} =====\n{t}\n")

    images = 0
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", "90", "-jpeg", str(pdf), str(out / "page")],
                       check=True, capture_output=True)
        images = len(list(out.glob("page-*.jpg")))
    else:
        print("WARNING: pdftoppm not available; view the PDF pages directly instead")

    if ext == ".pptx":
        dump_pptx(deck, out / "pptx_native.txt")
        print(f"native pptx text, tables and chart data: {out / 'pptx_native.txt'}")
    empty = [i for i, t in enumerate(pages, 1) if len(t.strip()) < 20]
    print(f"pdf: {pdf}\npages: {len(pages)}\ntext: {out / 'pages.txt'}\n"
          f"images: {images} (page-NN.jpg in {out})")
    if empty:
        print(f"pages with little or no extractable text (image-only, must be read visually): {empty}")


def dump_pptx(deck, dest):
    from pptx import Presentation
    prs = Presentation(str(deck))
    lines = []

    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == 6:  # group
                walk(sh.shapes)
                continue
            if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                lines.append(f"[text:{sh.name}] {sh.text_frame.text.strip()}")
            if getattr(sh, "has_table", False):
                for row in sh.table.rows:
                    lines.append("[table] " + " | ".join(c.text.strip() for c in row.cells))
            if getattr(sh, "has_chart", False):
                ch = sh.chart
                try:
                    title = ch.chart_title.text_frame.text if ch.has_title else ""
                    lines.append(f"[chart:{sh.name}] type={ch.chart_type} title={title}")
                    for plot in ch.plots:
                        cats = [str(c) for c in plot.categories]
                        lines.append("  categories: " + " | ".join(cats))
                        for s in plot.series:
                            lines.append(f"  series {s.name}: " + " | ".join(str(v) for v in s.values))
                except Exception as e:  # unusual chart types
                    lines.append(f"[chart:{sh.name}] data not readable ({e})")

    for n, slide in enumerate(prs.slides, 1):
        hidden = slide._element.get("show") == "0"
        lines.append(f"\n===== Slide {n}{' (HIDDEN)' if hidden else ''} =====")
        walk(slide.shapes)
    Path(dest).write_text("\n".join(lines), encoding="utf-8")


# ------------------------------------------------------------------------------- build
def load_findings(path):
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception as e:
        die(f"cannot read findings JSON: {e}")
    issues = data.get("issues")
    if not isinstance(issues, list):
        die('findings JSON needs an "issues" list (empty if nothing was found)')
    problems, warnings, seen = [], [], set()
    for n, it in enumerate(issues, 1):
        it.setdefault("status", "Not Resolved")
        it.setdefault("owner", "")
        tag = it.get("id") or f"issue #{n}"
        for f in FIELDS[:8]:
            if not str(it.get(f, "")).strip():
                problems.append(f"{tag}: missing '{f}'")
        if it.get("id") in seen:
            problems.append(f"{tag}: duplicate Issue ID")
        seen.add(it.get("id"))
        if it.get("severity") not in SEVERITIES:
            problems.append(f"{tag}: severity must be one of {SEVERITIES}")
        if it.get("status") not in STATUSES:
            problems.append(f"{tag}: status must be one of {STATUSES}")
        if it.get("category") not in CATEGORIES:
            warnings.append(f"{tag}: non-standard category '{it.get('category')}'")
        if it.get("category") == "External fact sanity issue":
            blob = " ".join(str(it.get(f, "")) for f in ("what_is_wrong", "evidence")).lower()
            if "http" not in str(it.get("evidence", "")).lower():
                problems.append(f"{tag}: external fact issue needs a direct source URL in 'evidence'")
            if "confirmed external fact error" not in blob and "likely external fact error" not in blob:
                problems.append(f"{tag}: state 'confirmed external fact error' or 'likely external fact error'")
    for w in warnings:
        print("WARNING: " + w)
    if problems:
        die("findings failed validation:\n  " + "\n  ".join(problems))
    return data, issues


def build(findings_path, out_path):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule, FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.worksheet.table import Table, TableStyleInfo

    data, issues = load_findings(findings_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    log = wb.create_sheet("Issue Log")

    def fill(hex_):
        return PatternFill("solid", start_color=hex_, end_color=hex_)

    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="top")
    head_font, head_fill = Font(bold=True, color="FFFFFF"), fill("1F3864")

    # ---- Issue Log
    log.append(HEADERS)
    for it in issues:
        log.append([str(it.get(f, "") or "") for f in FIELDS])
    n_rows = max(len(issues), 1)  # an Excel table needs at least one data row
    for c, w in enumerate(WIDTHS, 1):
        log.column_dimensions[get_column_letter(c)].width = w
        cell = log.cell(row=1, column=c)
        cell.font, cell.fill = head_font, head_fill
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    log.row_dimensions[1].height = 30
    for r in range(2, n_rows + 2):
        lines = 1
        for c, w in enumerate(WIDTHS, 1):
            cell = log.cell(row=r, column=c)
            cell.alignment = wrap
            text = str(cell.value or "")
            need = sum(max(1, math.ceil(len(seg) / (w * 1.05))) for seg in text.split("\n"))
            lines = max(lines, need)
        log.row_dimensions[r].height = min(409, max(30, 15 * lines))
    for r in range(n_rows + 2, LAST + 1):  # pre-format rows that later issues will use
        for c in range(1, 11):
            log.cell(row=r, column=c).alignment = wrap
    log.freeze_panes = "A2"
    table = Table(displayName="IssueLog", ref=f"A1:J{n_rows + 1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
    log.add_table(table)

    dv_status = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"',
                               allow_blank=True, showErrorMessage=True,
                               errorTitle="Issue status",
                               error="Choose Not Resolved, Resolved or Won't Resolve")
    dv_sev = DataValidation(type="list", formula1='"' + ",".join(SEVERITIES) + '"',
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="Severity", error="Choose a listed severity")
    log.add_data_validation(dv_status)
    log.add_data_validation(dv_sev)
    dv_status.add(f"I2:I{LAST}")
    dv_sev.add(f"D2:D{LAST}")

    def sev_rules(sheet, rng):
        for name, (bg, fg) in SEV_STYLE.items():
            sheet.conditional_formatting.add(rng, CellIsRule(
                operator="equal", formula=[f'"{name}"'], fill=fill(bg),
                font=Font(bold=True, color=fg)))

    sev_rules(log, f"D2:D{LAST}")
    for name, (bg, fg) in STATUS_STYLE.items():
        log.conditional_formatting.add(f"I2:I{LAST}", CellIsRule(
            operator="equal", formula=[f'"{name}"'], fill=fill(bg), font=Font(color=fg)))
    flag = fill("FF0000")
    log.conditional_formatting.add(f"I2:I{LAST}", FormulaRule(formula=[
        'AND($A2<>"",$I2<>"Not Resolved",$I2<>"Resolved",$I2<>"Won\'t Resolve")'], fill=flag))
    log.conditional_formatting.add(f"D2:D{LAST}", FormulaRule(formula=[
        'AND($A2<>"",$D2<>"Critical",$D2<>"Major",$D2<>"Minor",$D2<>"Likely QC issue")'], fill=flag))

    # ---- Summary
    def rng(col):
        return f"'Issue Log'!${col}$2:${col}${LAST}"

    ID, SLD, SEV, WHAT, FIX, STA = (rng(c) for c in "ABDEHI")
    for col, w in zip("ABCDEF", [26, 14, 18, 18, 58, 58]):
        ws.column_dimensions[col].width = w
    ws["A1"] = "Deck QC summary"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A2"] = "Deck"
    ws["B2"] = str(data.get("deck", ""))
    ws["A2"].font = Font(bold=True)

    ws["A4"] = "Status check"
    ws["A4"].font = Font(bold=True, size=12)
    ws.merge_cells("B4:F4")
    ws["B4"] = ('=IF(B11=0,"NO ISSUES FOUND",IF(COUNTIFS({i},"?*",{s},"Resolved")+'
                'COUNTIFS({i},"?*",{s},"Won\'t Resolve")=B11,"ALL ISSUES RESOLVED",'
                '"ALL ISSUES ARE NOT YET RESOLVED"))').format(i=ID, s=STA)
    ws["B4"].font = Font(bold=True, size=14)
    ws["B4"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B4"].fill = fill("E7E6E6")
    ws.row_dimensions[4].height = 30
    ws.conditional_formatting.add("B4", CellIsRule(
        operator="equal", formula=['"ALL ISSUES RESOLVED"'], fill=fill("00B050"),
        font=Font(bold=True, size=14, color="FFFFFF")))
    ws.conditional_formatting.add("B4", CellIsRule(
        operator="equal", formula=['"ALL ISSUES ARE NOT YET RESOLVED"'], fill=fill("C00000"),
        font=Font(bold=True, size=14, color="FFFFFF")))

    heads = ["Severity", "Issue count", "% Resolved", "% Won't Resolve", "% Not Resolved",
             "% Addressed (Resolved or Won't Resolve)"]
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=6, column=c, value=h)
        cell.font, cell.fill, cell.border = head_font, head_fill, box
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[6].height = 32
    for r, sev in enumerate(SEVERITIES + ["Total"], 7):
        crit = "" if sev == "Total" else f',{SEV},"{sev}"'
        cnt = f'COUNTIFS({ID},"?*"{crit}'
        ws.cell(row=r, column=1, value=sev)
        ws.cell(row=r, column=2, value=f"={cnt})")
        res = f'{cnt},{STA},"Resolved")'
        wont = f'{cnt},{STA},"Won\'t Resolve")'
        ws.cell(row=r, column=3, value=f'=IF(B{r}=0,"N/A",{res}/B{r})')
        ws.cell(row=r, column=4, value=f'=IF(B{r}=0,"N/A",{wont}/B{r})')
        ws.cell(row=r, column=5, value=f'=IF(B{r}=0,"N/A",(B{r}-{res}-{wont})/B{r})')
        ws.cell(row=r, column=6, value=f'=IF(B{r}=0,"N/A",({res}+{wont})/B{r})')
        for c in range(1, 7):
            cell = ws.cell(row=r, column=c)
            cell.border = box
            if c >= 3:
                cell.number_format = "0.0%"
            if c >= 2:
                cell.alignment = Alignment(horizontal="right")
            if sev == "Total":
                cell.font = Font(bold=True)
                cell.fill = fill("E7E6E6")
    sev_rules(ws, "A7:A10")

    ws["A13"] = "Data checks (each should be 0)"
    ws["A13"].font = Font(bold=True)
    checks = [
        ("Blank or invalid status", f'=B11-COUNTIFS({ID},"?*",{STA},"Not Resolved")'
         f'-COUNTIFS({ID},"?*",{STA},"Resolved")-COUNTIFS({ID},"?*",{STA},"Won\'t Resolve")'),
        ("Blank or invalid severity", "=B11-SUM(B7:B10)"),
        ("Duplicate Issue IDs", f'=SUMPRODUCT(({ID}<>"")*(COUNTIF({ID},{ID}&"")>1))'),
    ]
    for r, (label, formula) in enumerate(checks, 14):
        ws.cell(row=r, column=1, value=label).border = box
        ws.cell(row=r, column=2, value=formula).border = box
    ws["C14"] = "Counted as Not Resolved until corrected; flagged red in the Issue Log"
    ws["C15"] = "Counted in Total only; flagged red in the Issue Log"
    ws.conditional_formatting.add("B14:B16", CellIsRule(
        operator="greaterThan", formula=["0"], fill=flag, font=Font(bold=True, color="FFFFFF")))

    ws["A18"] = "Top 10 issues to fix first"
    ws["A18"].font = Font(bold=True, size=12)
    ws["C18"] = "Not Resolved issues only, ranked Critical, Major, Minor, Likely QC issue, then Issue ID"
    ws["C18"].font = Font(italic=True, color="595959")
    for c, h in enumerate(["Rank", "Issue ID", "Slide number(s)", "Severity", "Issue",
                           "Suggested fix"], 1):
        cell = ws.cell(row=19, column=c, value=h)
        cell.font, cell.fill, cell.border = head_font, head_fill, box
    sev_rank = (f'(5-4*({SEV}="Critical")-3*({SEV}="Major")-2*({SEV}="Minor")'
                f'-({SEV}="Likely QC issue"))')
    for k in range(1, 11):
        r = 19 + k
        # hidden sort key: severity rank, then Issue ID order, then row position
        ws[f"H{r}"] = ArrayFormula(f"H{r}", (
            f'=IFERROR(SMALL(IF(({STA}="Not Resolved")*({ID}<>""),{sev_rank}*10^8'
            f'+COUNTIF({ID},"<"&{ID})*10^4+ROW({ID})-1),{k}),"")'))
        none = '"No unresolved issues"' if k == 1 else '""'
        ws[f"A{r}"] = f'=IF(H{r}="","",{k})'
        ws[f"B{r}"] = f'=IF(H{r}="",{none},INDEX({ID},MOD(H{r},10^4)))'
        for col, src in zip("CDEF", [SLD, SEV, WHAT, FIX]):
            ws[f"{col}{r}"] = f'=IF(H{r}="","",INDEX({src},MOD(H{r},10^4))&"")'
        for col in "ABCDEF":
            ws[f"{col}{r}"].alignment = wrap
            ws[f"{col}{r}"].border = box
        ws.row_dimensions[r].height = 75
    sev_rules(ws, "D20:D29")
    ws.column_dimensions["H"].hidden = True
    ws.sheet_view.showGridLines = False

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    print(f"built {out} with {len(issues)} issue(s)")
    verify(out, issues)


def verify(path, issues):
    from openpyxl import load_workbook
    wb = load_workbook(str(path))
    if wb.sheetnames != ["Summary", "Issue Log"]:
        die(f"sheets are {wb.sheetnames}, expected ['Summary', 'Issue Log']")
    got = [c.value for c in wb["Issue Log"][1]]
    if got != HEADERS:
        die(f"Issue Log headers are {got}")
    exe = soffice()
    if not exe:
        print("RECALC CHECK SKIPPED: LibreOffice not available. Open the workbook and confirm "
              "the Summary shows no formula errors before delivering.")
        return
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
                       check=True, capture_output=True, timeout=300)
        calc = load_workbook(str(Path(tmp) / Path(path).name), data_only=True)
    s = calc["Summary"]
    bad = [f"{c.coordinate}={c.value}" for row in s.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith(ERRORS)]
    if bad:
        die("formula errors in Summary: " + ", ".join(bad))
    n = len(issues)
    addressed = sum(1 for i in issues if i["status"] != "Not Resolved")
    want = ("NO ISSUES FOUND" if n == 0 else
            "ALL ISSUES RESOLVED" if addressed == n else "ALL ISSUES ARE NOT YET RESOLVED")
    order = sorted((i for i in issues if i["status"] == "Not Resolved"),
                   key=lambda i: (SEVERITIES.index(i["severity"]), i["id"]))[:10]
    want_top = [i["id"] for i in order] or ["No unresolved issues"]
    got_top = [s[f"B{r}"].value for r in range(20, 30) if s[f"B{r}"].value]
    fails = []
    if s["B11"].value != n:
        fails.append(f"Total count {s['B11'].value} != {n}")
    if s["B4"].value != want:
        fails.append(f"status check '{s['B4'].value}' != '{want}'")
    if got_top != want_top:
        fails.append(f"Top 10 {got_top} != {want_top}")
    for r, sev in enumerate(SEVERITIES, 7):
        exp = sum(1 for i in issues if i["severity"] == sev)
        if s[f"B{r}"].value != exp:
            fails.append(f"{sev} count {s[f'B{r}'].value} != {exp}")
    if fails:
        die("recalculated Summary does not match the findings: " + "; ".join(fails))
    print(f"RECALC CHECK PASSED: no formula errors; counts, status check ('{want}') and "
          f"Top 10 order match the findings")


def main():
    a = sys.argv[1:]
    if len(a) == 3 and a[0] == "extract":
        extract(a[1], a[2])
    elif len(a) == 3 and a[0] == "build":
        build(a[1], a[2])
    else:
        print(__doc__)
        sys.exit(2)


if __name__ == "__main__":
    main()
