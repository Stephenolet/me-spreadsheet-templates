"""Build the four M&E spreadsheet templates in templates/.

    python build-templates.py

Sites, indicators, targets and roles are fictional examples to be replaced. Totals,
cumulative figures, percentages and checks are Excel formulas, so they update as figures
are typed in.
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path("templates")
TEAL, PALE, GREY, AMBER, RED = "176B67", "E7F3F1", "F2F4F4", "FFF1D6", "FDE2E1"
THIN = Side(style="thin", color="C9D3D2")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GROUPS = [("W", "Women (18+)"), ("G", "Girls (<18)"), ("M", "Men (18+)"), ("B", "Boys (<18)")]

INDICATORS = [
    ("Child protection", "CP-1", "Children receiving case management", "Unique children", "wgmb"),
    ("Child protection", "CP-2", "Caregivers completing parenting sessions", "Unique people", "wgmb"),
    ("Protection", "PR-1", "People reached with protection information", "Contacts", "wgmb"),
    ("Protection", "PR-2", "People referred to specialised services", "Unique people", "wgmb"),
    ("GBV prevention and response", "GB-1", "Survivors receiving psychosocial support", "Unique people", "wgmb"),
    ("GBV prevention and response", "GB-2", "Community members reached with prevention sessions", "Contacts", "wgmb"),
    ("Shelter and NFI", "SH-1", "Households receiving shelter repair kits", "Households", "count"),
    ("Cash", "CA-1", "Households receiving multipurpose cash", "Households", "count"),
]
TARGETS = {"CP-1": (0, 120, 0, 110), "CP-2": (180, 0, 90, 0), "PR-1": (600, 300, 450, 250), "PR-2": (90, 30, 40, 20),
           "GB-1": (90, 20, 8, 2), "GB-2": (400, 200, 350, 150), "SH-1": 160, "CA-1": 420}
SITES = ["Site A", "Site B", "Site C"]


def print_setup(wb):
    """Landscape, one page wide, header rows repeated, so sheets print legibly."""
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_options.gridLines = False
        ws.page_margins.left = ws.page_margins.right = 0.4


def head(ws, row, col, text, width=None, fill=TEAL, color="FFFFFF"):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=True, color=color)
    c.fill = PatternFill("solid", fgColor=fill)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BOX
    if width:
        ws.column_dimensions[L(col)].width = width
    return c


def box(ws, row, col, value=None, fill=None, bold=False, fmt=None, wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.border = BOX
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if bold:
        c.font = Font(bold=True)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(vertical="top", wrap_text=wrap)
    return c


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color=TEAL)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(italic=True, color="687684")


def project_block(ws, start_row=3):
    labels = ["Project name", "Donor", "Project period", "Locations", "Prepared by", "Date"]
    examples = ["Example humanitarian response project", "Example donor", "Month 1 to Month 6", ", ".join(SITES),
                "MEAL officer", "YYYY-MM-DD"]
    for i, (lab, ex) in enumerate(zip(labels, examples)):
        box(ws, start_row + i, 1, lab, fill=GREY, bold=True)
        box(ws, start_row + i, 2, ex)
        ws.merge_cells(start_row=start_row + i, start_column=2, end_row=start_row + i, end_column=6)
    return start_row + len(labels) + 1


# ---------------------------------------------------------------- IPTT
def iptt():
    wb = Workbook()
    ws = wb.active
    ws.title = "IPTT"
    title(ws, "Indicator Performance Tracking Table", "Type figures in the white cells. Grey cells are calculated.")
    r0 = project_block(ws)
    periods = ["Month 1", "Month 2", "Month 3", "Quarter 1", "Month 4", "Month 5", "Month 6", "Quarter 2", "End of project"]
    fixed = ["Sector", "Code", "Indicator", "Unit", "Row"]
    widths = [20, 8, 40, 14, 10]
    for i, (h, w) in enumerate(zip(fixed, widths), start=1):
        head(ws, r0, i, h, w)
        ws.merge_cells(start_row=r0, start_column=i, end_row=r0 + 1, end_column=i)
    col = len(fixed) + 1
    starts = {}
    for p in periods:
        starts[p] = col
        head(ws, r0, col, p, fill="0F4C49" if p.startswith(("Quarter", "End")) else TEAL)
        ws.merge_cells(start_row=r0, start_column=col, end_row=r0, end_column=col + 4)
        for j, (g, lab) in enumerate(GROUPS + [("T", "Total")]):
            head(ws, r0 + 1, col + j, lab, 9, fill=PALE, color="1F2933")
        col += 5
    head(ws, r0, col, "% of target", 11)
    ws.merge_cells(start_row=r0, start_column=col, end_row=r0 + 1, end_column=col)
    pct_col = col
    ws.freeze_panes = ws.cell(row=r0 + 2, column=len(fixed) + 1)

    r = r0 + 2
    for sector, code, label, unit, kind in INDICATORS:
        for k, rowtype in enumerate(["Target", "Achieved"]):
            box(ws, r + k, 1, sector if k == 0 else None)
            box(ws, r + k, 2, code if k == 0 else None, bold=True)
            box(ws, r + k, 3, label if k == 0 else None, wrap=True)
            box(ws, r + k, 4, unit if k == 0 else None)
            box(ws, r + k, 5, rowtype, fill=GREY)
        for p, c in starts.items():
            for j in range(4):
                for k in range(2):
                    cell = ws.cell(row=r + k, column=c + j)
                    cell.border = BOX
                    if kind == "count":
                        cell.fill = PatternFill("solid", fgColor=GREY)
                        continue
                    if p.startswith("Quarter"):
                        months = periods[periods.index(p) - 3: periods.index(p)]
                        cell.value = "=" + "+".join(f"{L(starts[m] + j)}{r + k}" for m in months)
                        cell.fill = PatternFill("solid", fgColor=GREY)
                    elif p == "End of project":
                        cell.value = f"={L(starts['Quarter 1'] + j)}{r + k}+{L(starts['Quarter 2'] + j)}{r + k}"
                        cell.fill = PatternFill("solid", fgColor=GREY)
            for k in range(2):
                t = ws.cell(row=r + k, column=c + 4)
                t.border = BOX
                if kind == "wgmb":
                    t.value = f"=SUM({L(c)}{r + k}:{L(c + 3)}{r + k})"
                    t.fill = PatternFill("solid", fgColor=GREY)
                elif p.startswith("Quarter"):
                    months = periods[periods.index(p) - 3: periods.index(p)]
                    t.value = "=" + "+".join(f"{L(starts[m] + 4)}{r + k}" for m in months)
                    t.fill = PatternFill("solid", fgColor=GREY)
                elif p == "End of project":
                    t.value = f"={L(starts['Quarter 1'] + 4)}{r + k}+{L(starts['Quarter 2'] + 4)}{r + k}"
                    t.fill = PatternFill("solid", fgColor=GREY)
        # Example end-of-project targets, spread over the months for illustration.
        tgt = TARGETS[code]
        months6 = ["Month 1", "Month 2", "Month 3", "Month 4", "Month 5", "Month 6"]

        def spread(total):  # whole numbers that add up exactly to the total
            base, extra = divmod(total, 6)
            return [base + (1 if i >= 6 - extra else 0) for i in range(6)]

        if kind == "wgmb":
            for j, v in enumerate(tgt):
                for m, x in zip(months6, spread(v)):
                    ws.cell(row=r, column=starts[m] + j, value=x)
        else:
            for m, x in zip(months6, spread(tgt)):
                ws.cell(row=r, column=starts[m] + 4, value=x)
        eop = starts["End of project"] + 4
        pc = ws.cell(row=r + 1, column=pct_col, value=f'=IF({L(eop)}{r}=0,"",{L(eop)}{r + 1}/{L(eop)}{r})')
        pc.number_format = "0%"
        pc.border = BOX
        pc.fill = PatternFill("solid", fgColor=GREY)
        ws.cell(row=r, column=pct_col).border = BOX
        r += 2
    last = r - 1
    rng = f"{L(pct_col)}{r0 + 2}:{L(pct_col)}{last}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.5"], fill=PatternFill("solid", fgColor=RED)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["1.2"], fill=PatternFill("solid", fgColor=AMBER)))

    notes = wb.create_sheet("How to use")
    title(notes, "How to use the IPTT")
    rows = [
        ("Targets", "Enter monthly targets on the Target row. Quarter and end-of-project targets add up the months."),
        ("Achievements", "Enter monthly achievements on the Achieved row, by women, girls, men and boys, or as one total for household indicators."),
        ("Unique people", "For indicators counted in unique people, the months must not count the same person twice. Enter new people each month only, or overwrite the end-of-project cells with a de-duplicated figure from the case records."),
        ("% of target", "End-of-project achieved divided by end-of-project target. Red below 50%, amber above 120% (check for double counting)."),
        ("Adding indicators", "Copy a pair of Target and Achieved rows and change the code and label. Formulas copy with the rows."),
    ]
    for i, (a, b) in enumerate(rows, start=3):
        box(notes, i, 1, a, fill=GREY, bold=True)
        box(notes, i, 2, b, wrap=True)
    notes.column_dimensions["A"].width = 20
    notes.column_dimensions["B"].width = 100
    print_setup(wb)
    wb.save(OUT / "indicator-performance-tracking-table.xlsx")


# ---------------------------------------------------------------- Target setting and tracking
def target_tool():
    wb = Workbook()
    wb.remove(wb.active)
    sectors = []
    for s, *_ in INDICATORS:
        if s not in sectors:
            sectors.append(s)
    for sector in sectors:
        ws = wb.create_sheet(sector[:31])
        title(ws, f"Target setting and tracking: {sector}", "Site: Site A (copy the workbook for each site)")
        r0 = 4
        head(ws, r0, 1, "Indicator", 44)
        ws.merge_cells(start_row=r0, start_column=1, end_row=r0 + 1, end_column=1)
        blocks = ["Target", "Validation target"] + [f"Month {i}" for i in range(1, 7)] + ["Cumulative", "Balance"]
        col = 2
        pos = {}
        for b in blocks:
            pos[b] = col
            head(ws, r0, col, b, fill="0F4C49" if b in ("Cumulative", "Balance") else TEAL)
            ws.merge_cells(start_row=r0, start_column=col, end_row=r0, end_column=col + 3)
            for j, (g, lab) in enumerate(GROUPS):
                head(ws, r0 + 1, col + j, g, 7, fill=PALE, color="1F2933")
            col += 4
        head(ws, r0, col, "Check", 26)
        ws.merge_cells(start_row=r0, start_column=col, end_row=r0 + 1, end_column=col)
        check_col = col
        r = r0 + 2
        for sec, code, label, unit, kind in INDICATORS:
            if sec != sector:
                continue
            box(ws, r, 1, f"{code} {label} ({unit.lower()})", wrap=True)
            tgt = TARGETS[code] if kind == "wgmb" else (0, 0, 0, 0)
            for j in range(4):
                box(ws, r, pos["Target"] + j, tgt[j] if kind == "wgmb" else None)
                box(ws, r, pos["Validation target"] + j, None)
                for m in range(1, 7):
                    box(ws, r, pos[f"Month {m}"] + j, None)
                months = ",".join(f"{L(pos[f'Month {m}'] + j)}{r}" for m in range(1, 7))
                box(ws, r, pos["Cumulative"] + j, f"=SUM({months})", fill=GREY)
                box(ws, r, pos["Balance"] + j, f"={L(pos['Target'] + j)}{r}-{L(pos['Cumulative'] + j)}{r}", fill=GREY)
            t, v, cum = (f"{L(pos[k])}{r}:{L(pos[k] + 3)}{r}" for k in ("Target", "Validation target", "Cumulative"))
            box(ws, r, check_col,
                f'=IF(SUM({v})=0,"Validation target missing",IF(SUM({v})<>SUM({t}),"Targets do not agree",'
                f'IF(SUMPRODUCT(--({L(pos["Cumulative"])}{r}:{L(pos["Cumulative"] + 3)}{r}>{L(pos["Target"])}{r}:{L(pos["Target"] + 3)}{r}))>0,'
                f'"Above target in a group","OK")))', fill=GREY)
            r += 1
        ws.conditional_formatting.add(f"{L(check_col)}{r0 + 2}:{L(check_col)}{r}",
                                      FormulaRule(formula=[f'AND({L(check_col)}{r0 + 2}<>"OK",{L(check_col)}{r0 + 2}<>"")'],
                                                  fill=PatternFill("solid", fgColor=AMBER)))
        ws.conditional_formatting.add(f"{L(pos['Balance'])}{r0 + 2}:{L(pos['Balance'] + 3)}{r}",
                                      CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=RED)))
        ws.freeze_panes = ws.cell(row=r0 + 2, column=2)
        ws.cell(row=r + 1, column=1, value="The validation target is typed in a second time by another person and must agree "
                                           "with the target. Group letters: W women, G girls, M men, B boys.").font = Font(italic=True, color="687684")
    print_setup(wb)
    wb.save(OUT / "target-setting-and-tracking-tool.xlsx")


# ---------------------------------------------------------------- DQA toolkit
def dqa():
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    scores = DataValidation(type="list", formula1='"3,2,1,0"', allow_blank=True)
    yesno = DataValidation(type="list", formula1='"Yes,No,Partly"', allow_blank=True)
    status = DataValidation(type="list", formula1='"Not started,In progress,Done"', allow_blank=True)

    ins = wb.create_sheet("Instructions")
    title(ins, "Data quality assessment: instructions")
    steps = [("1", "Agree the site schedule and the sample of indicators and records", "Work plan"),
             ("2", "Request the source documents for the review period before travel", "Document checklist"),
             ("3", "Trace reported figures back to source records for the sample", "Record verification"),
             ("4", "Check cash transfer lists, payments and replacements", "Cash transfer checks"),
             ("5", "Check how records are filed, stored and protected", "Storage and filing"),
             ("6", "Score each area, agree actions with the site team and set dates", "Dashboard and action plan")]
    for j, h in enumerate(["Step", "What the team does", "Sheet"], start=1):
        head(ins, 3, j, h, [6, 70, 24][j - 1])
    for i, s in enumerate(steps, start=4):
        for j, v in enumerate(s, start=1):
            box(ins, i, j, v, wrap=True)
    for j, h in enumerate(["Score", "Meaning", "Use"], start=1):
        head(ins, 12, j, h)
    for i, s in enumerate([(3, "Meets the standard", "Evidence complete, accurate and on time"),
                           (2, "Minor issue", "Small gaps with low risk to reported figures"),
                           (1, "Major issue", "Missing or inconsistent evidence that affects figures"),
                           (0, "Not available", "No evidence could be found")], start=13):
        for j, v in enumerate(s, start=1):
            box(ins, i, j, v)

    plan = wb.create_sheet("Work plan")
    title(plan, "DQA work plan")
    cols = ["Day", "Location", "Main activity", "Indicators", "Lead (role)", "Support (role)", "Expected output", "Status"]
    for j, h in enumerate(cols, start=1):
        head(plan, 3, j, h, [8, 14, 40, 22, 18, 18, 30, 14][j - 1])
    rows = [("Day 1", "Site A", "Opening meeting, document review, sample tracing", "All in sample", "MEAL manager", "MEAL officer", "Site A findings"),
            ("Day 2", "Site B", "Document review, sample tracing, storage check", "All in sample", "MEAL manager", "MEAL officer", "Site B findings"),
            ("Day 3", "Site C", "Document review, cash list checks", "All in sample", "MEAL officer", "Cash officer", "Site C findings"),
            ("Day 4", "All", "Compile scores, agree actions with site leads", "All", "MEAL manager", "Sector leads", "Action plan"),
            ("Day 5", "Office", "Debrief and report", "All", "MEAL manager", "Programme manager", "DQA report")]
    for i, rw in enumerate(rows, start=4):
        for j, v in enumerate(rw, start=1):
            box(plan, i, j, v, wrap=True)
        box(plan, i, 8, "Not started")
    plan.add_data_validation(status)
    status.add("H4:H40")

    mat = wb.create_sheet("Indicator matrix")
    title(mat, "Indicator matrix: what to verify")
    cols = ["Sector", "Code", "Indicator", "Primary source", "Accuracy check", "Completeness check", "Timeliness check",
            "Integrity check", "Sample guidance"]
    for j, h in enumerate(cols, start=1):
        head(mat, 3, j, h, [18, 8, 34, 24, 30, 30, 26, 30, 26][j - 1])
    src = {"Child protection": "Case files and case management database extract", "Protection": "Activity registers and referral forms",
           "GBV prevention and response": "Service registers (anonymised codes only)", "Shelter and NFI": "Distribution lists and signed receipts",
           "Cash": "Payment lists and verification log"}
    for i, (sector, code, label, unit, _k) in enumerate(INDICATORS, start=4):
        values = [sector, code, label, src[sector],
                  "Figures in the report match the count in the source for the same period",
                  "Required fields, signatures and forms are present",
                  "Service dates fall inside the reporting period",
                  "No duplicate IDs; people counted once if the unit is unique people",
                  "10 records or 10%, whichever is larger"]
        for j, v in enumerate(values, start=1):
            box(mat, i, j, v, wrap=True)

    doc = wb.create_sheet("Document checklist")
    title(doc, "Source document availability")
    cols = ["Site", "Month", "Code", "Document or source", "Expected", "Available", "Complete", "Signed or approved",
            "Dates consistent", "Score", "Comment"]
    for j, h in enumerate(cols, start=1):
        head(doc, 3, j, h, [10, 10, 8, 34, 10, 10, 10, 12, 12, 8, 30][j - 1])
    r = 4
    for site in SITES:
        for month in ["Month 1", "Month 2", "Month 3"]:
            for _s, code, *_ in INDICATORS[:4]:
                for j, v in enumerate([site, month, code, "Primary source (see Indicator matrix)", "Yes"], start=1):
                    box(doc, r, j, v)
                for j in range(6, 12):
                    box(doc, r, j)
                r += 1
    doc.add_data_validation(yesno)
    yesno.add(f"F4:I{r}")
    doc.add_data_validation(scores)
    scores.add(f"J4:J{r}")
    doc_last = r - 1

    rec = wb.create_sheet("Record verification")
    title(rec, "Record-level verification", "Reported value is the figure in the report; source value is the recount from records.")
    cols = ["Site", "Month", "Code", "Record or register reference", "Reported value", "Source value", "Difference",
            "Match", "Variance %", "Comment"]
    for j, h in enumerate(cols, start=1):
        head(rec, 3, j, h, [10, 10, 8, 30, 12, 12, 11, 9, 11, 30][j - 1])
    for i in range(4, 64):
        for j in range(1, 11):
            box(rec, i, j)
        rec.cell(row=i, column=7, value=f'=IF(OR(E{i}="",F{i}=""),"",F{i}-E{i})').fill = PatternFill("solid", fgColor=GREY)
        rec.cell(row=i, column=8, value=f'=IF(OR(E{i}="",F{i}=""),"",IF(E{i}=F{i},"Yes","No"))').fill = PatternFill("solid", fgColor=GREY)
        v = rec.cell(row=i, column=9, value=f'=IF(OR(E{i}="",F{i}="",E{i}=0),"",(E{i}-F{i})/E{i})')
        v.fill, v.number_format = PatternFill("solid", fgColor=GREY), "0%"
    rec.conditional_formatting.add("H4:H63", CellIsRule(operator="equal", formula=['"No"'], fill=PatternFill("solid", fgColor=RED)))
    rec.conditional_formatting.add("I4:I63", FormulaRule(formula=['AND(I4<>"",ABS(I4)>0.05)'], fill=PatternFill("solid", fgColor=AMBER)))

    cash = wb.create_sheet("Cash transfer checks")
    title(cash, "Cash transfer checks", "Use household IDs only. Do not copy names or phone numbers into this sheet.")
    cols = ["Site", "Tranche", "Household ID", "Size on assessment list", "Size on selected list", "Selected for cash",
            "On payment list", "Paid", "Replacement", "Replacement documented", "Issue found"]
    for j, h in enumerate(cols, start=1):
        head(cash, 3, j, h, [10, 10, 14, 13, 13, 12, 12, 10, 12, 14, 34][j - 1])
    for i in range(4, 44):
        for j in range(1, 12):
            box(cash, i, j)
        cash.cell(row=i, column=11, value=(
            f'=IF(C{i}="","",IF(AND(D{i}<>"",E{i}<>"",D{i}<>E{i}),"Household size differs; ","")'
            f'&IF(AND(F{i}="Yes",G{i}="No"),"Selected but not on payment list; ","")'
            f'&IF(AND(G{i}="Yes",H{i}="No"),"On payment list but not paid; ","")'
            f'&IF(AND(I{i}="Yes",J{i}<>"Yes"),"Replacement without documentation",""))')).fill = PatternFill("solid", fgColor=GREY)
    yn2 = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    cash.add_data_validation(yn2)
    yn2.add("F4:J43")

    sto = wb.create_sheet("Storage and filing")
    title(sto, "Data storage, filing and confidentiality")
    cols = ["Site", "Document type or location", "Files indexed", "Stored securely", "Access controlled",
            "Backed up or scanned", "Version clear", "Score", "Comment"]
    for j, h in enumerate(cols, start=1):
        head(sto, 3, j, h, [10, 34, 12, 12, 12, 14, 12, 8, 30][j - 1])
    r = 4
    for site in SITES:
        for d in ["Case files", "Case management database exports", "Activity registers", "Distribution and payment lists"]:
            box(sto, r, 1, site)
            box(sto, r, 2, d)
            for j in range(3, 10):
                box(sto, r, j)
            r += 1
    sto.add_data_validation(yesno2 := DataValidation(type="list", formula1='"Yes,No,Partly"', allow_blank=True))
    yesno2.add(f"C4:G{r}")
    sto.add_data_validation(scores2 := DataValidation(type="list", formula1='"3,2,1,0"', allow_blank=True))
    scores2.add(f"H4:H{r}")
    sto_last = r - 1

    title(dash, "Data quality assessment dashboard", "Calculated from the other sheets.")
    for j, h in enumerate(["Measure", "Value"], start=1):
        head(dash, 3, j, h, [52, 16][j - 1])
    measures = [
        ("Documents checked", f"=COUNTA('Document checklist'!D4:D{doc_last})", None),
        ("Documents available", f"=COUNTIF('Document checklist'!F4:F{doc_last},\"Yes\")", None),
        ("Average document score (0 to 3)", f"=IFERROR(AVERAGE('Document checklist'!J4:J{doc_last}),\"\")", "0.0"),
        ("Records traced", "=COUNT('Record verification'!E4:E63)", None),
        ("Records matching source", "=COUNTIF('Record verification'!H4:H63,\"Yes\")", None),
        ("Records matching source, %", "=IFERROR(B8/B7,\"\")", "0%"),
        ("Records with variance above 5%", "=COUNTIF('Record verification'!I4:I63,\">0.05\")+COUNTIF('Record verification'!I4:I63,\"<-0.05\")", None),
        ("Cash records with an issue", "=SUMPRODUCT(--(LEN('Cash transfer checks'!K4:K43)>0))", None),
        ("Average storage score (0 to 3)", f"=IFERROR(AVERAGE('Storage and filing'!H4:H{sto_last}),\"\")", "0.0"),
    ]
    for i, (m, f, fmt) in enumerate(measures, start=4):
        box(dash, i, 1, m)
        c = box(dash, i, 2, f, fill=GREY, fmt=fmt)

    act = wb.create_sheet("Action plan")
    title(act, "Action plan")
    for j, h in enumerate(["Site", "Finding", "Action", "Responsible (role)", "Due date", "Status"], start=1):
        head(act, 3, j, h, [10, 40, 40, 20, 12, 14][j - 1])
    for i in range(4, 30):
        for j in range(1, 7):
            box(act, i, j)
    act.add_data_validation(status2 := DataValidation(type="list", formula1='"Not started,In progress,Done"', allow_blank=True))
    status2.add("F4:F29")
    wb.move_sheet("Instructions", offset=-wb.sheetnames.index("Instructions"))
    print_setup(wb)
    wb.save(OUT / "data-quality-assessment-toolkit.xlsx")


# ---------------------------------------------------------------- Monitoring plan
def monitoring_plan():
    wb = Workbook()
    ws = wb.active
    ws.title = "Monitoring plan"
    title(ws, "Project monitoring plan")
    r0 = project_block(ws)
    cols = ["Level", "Result statement", "Code", "Indicator", "Means of verification", "Tool", "Collected by (role)",
            "Frequency", "Sampling", "Disaggregation", "Baseline", "Target"]
    for j, h in enumerate(cols, start=1):
        head(ws, r0, j, h, [12, 34, 8, 36, 28, 22, 18, 12, 22, 22, 10, 10][j - 1])
    rows = [("Outcome", "Children and adults at risk are safer and can reach protection services", "OC-1",
             "Share of people surveyed who know how to reach a protection service", "Household survey", "Survey questionnaire",
             "MEAL officer", "Baseline and end", "Random sample of households", "Sex, age, disability", "", "70%")]
    for sector, code, label, unit, kind in INDICATORS:
        tgt = TARGETS[code]
        rows.append(("Output", f"{sector} services delivered", code, label,
                     {"Unique children": "Case management records", "Unique people": "Service registers",
                      "Contacts": "Activity attendance registers", "Households": "Distribution or payment lists"}[unit],
                     "Register or database extract", "Sector officer", "Weekly", "All records",
                     "Sex, age" if kind == "wgmb" else "Sex of household head", 0, sum(tgt) if kind == "wgmb" else tgt))
    for i, rw in enumerate(rows, start=r0 + 1):
        for j, v in enumerate(rw, start=1):
            box(ws, i, j, v, wrap=True)
    ws.freeze_panes = ws.cell(row=r0 + 1, column=1)

    d = wb.create_sheet("Indicator definitions")
    title(d, "Indicator definitions")
    cols = ["Code", "Indicator", "Definition", "Unit and counting rule", "Numerator", "Denominator", "Calculation",
            "Data source", "Reporting frequency"]
    for j, h in enumerate(cols, start=1):
        head(d, 3, j, h, [8, 34, 40, 34, 24, 18, 22, 26, 14][j - 1])
    rule = {"Unique children": "Unique children; count each child once for the whole project",
            "Unique people": "Unique people; count each person once for the whole project",
            "Contacts": "Contacts; a person attending twice counts twice",
            "Households": "Households; count each household once per distribution round"}
    for i, (sector, code, label, unit, kind) in enumerate(INDICATORS, start=4):
        vals = [code, label, f"{label} during the reporting period, as recorded in the source.", rule[unit],
                f"Number of {unit.lower()} meeting the definition", "Not applicable", "Count", "See monitoring plan", "Monthly"]
        for j, v in enumerate(vals, start=1):
            box(d, i, j, v, wrap=True)

    a = wb.create_sheet("Activity tracker")
    title(a, "Activity tracker: targets and achievements by site")
    head(a, 3, 1, "Code", 8)
    head(a, 3, 2, "Indicator", 40)
    col = 3
    for site in SITES + ["Total"]:
        head(a, 3, col, site)
        a.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 2)
        for j, h in enumerate(["Target", "Achieved", "%"]):
            head(a, 4, col + j, h, 10, fill=PALE, color="1F2933")
        col += 3
    for i, (sector, code, label, unit, kind) in enumerate(INDICATORS, start=5):
        box(a, i, 1, code, bold=True)
        box(a, i, 2, label, wrap=True)
        tgt = sum(TARGETS[code]) if kind == "wgmb" else TARGETS[code]
        for s in range(len(SITES)):
            c = 3 + 3 * s
            box(a, i, c, round(tgt / len(SITES)))
            box(a, i, c + 1)
            box(a, i, c + 2, f'=IF({L(c)}{i}=0,"",{L(c + 1)}{i}/{L(c)}{i})', fill=GREY, fmt="0%")
        c = 3 + 3 * len(SITES)
        box(a, i, c, "=" + "+".join(f"{L(3 + 3 * s)}{i}" for s in range(len(SITES))), fill=GREY)
        box(a, i, c + 1, "=" + "+".join(f"{L(4 + 3 * s)}{i}" for s in range(len(SITES))), fill=GREY)
        box(a, i, c + 2, f'=IF({L(c)}{i}=0,"",{L(c + 1)}{i}/{L(c)}{i})', fill=GREY, fmt="0%")

    f = wb.create_sheet("Feedback channels")
    title(f, "Feedback and complaints channels")
    cols = ["Channel", "Where", "Who can use it", "Feedback themes", "Frequency", "How responses are given", "Responsible (role)"]
    for j, h in enumerate(cols, start=1):
        head(f, 3, j, h, [24, 20, 24, 28, 14, 34, 18][j - 1])
    rows = [("Help desk at distributions", "Distribution points", "All participants", "Eligibility, amounts, conduct", "Each distribution", "On the spot where possible; logged and followed up within 7 days", "MEAL assistant"),
            ("Free phone line", "All sites", "Participants and community", "Any", "Continuous", "Call back within 3 working days", "Feedback officer"),
            ("Suggestion boxes", "Community centres", "Anyone, including children", "Any", "Opened weekly", "Responses shared at community meetings", "MEAL assistant"),
            ("Community meetings", "Each site", "Community leaders and groups", "Programme quality", "Monthly", "Minutes and agreed actions shared", "Site lead")]
    for i, rw in enumerate(rows, start=4):
        for j, v in enumerate(rw, start=1):
            box(f, i, j, v, wrap=True)
    print_setup(wb)
    wb.save(OUT / "monitoring-plan.xlsx")


if __name__ == "__main__":
    OUT.mkdir(exist_ok=True)
    iptt()
    target_tool()
    dqa()
    monitoring_plan()
    print("Templates written to templates/:", ", ".join(sorted(p.name for p in OUT.glob("*.xlsx"))))
