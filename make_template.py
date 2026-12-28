"""
Builds heat_traceability_register.xlsx - a free Excel template for tracking
heat numbers from the raw-material certificate to the final Mill Test Certificate
and dispatch.

All data in the template is SAMPLE data (DEMO-...) - replace it with your own.
Formulas work in Excel 2010 and later (INDEX/MATCH, COUNTIFS, SUMIFS).

    python make_template.py        (needs: pip install openpyxl)

Author: Manuar Hosen Khan - https://manuarhosen.com - MIT licence
"""
import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

NAVY, GOLD, GREY = "0B2D5B", "C9A43A", "F4F6FA"
HEAD = Font(bold=True, color="FFFFFF")
FILL = PatternFill("solid", fgColor=NAVY)
THIN = Border(*(Side(style="thin", color="DFE4EE"),) * 4)
TODAY = dt.date.today()          # sample dates are built around this day

GRADES = ["304", "304L", "316", "316L", "2205"]
STATUS = ["In stock", "In production", "Certified", "Dispatched", "On hold"]

# sample weights = 6 m pieces, pi x (OD - t) x t x density / 1000 (7.93, duplex 7.80 g/cm3)
ROWS = [  # heat, grade, supplier, supplier cert, size, qty, kg, received, MTC no, MTC date, dispatch date, status
    ("DEMO-H001", "316L", "Sample Mill A", "SAMPLE-CERT-001", "60.3 x 3.91", 50, 1647.9, -60, "DEMO-MTC-001", -20, -15, "Dispatched"),
    ("DEMO-H002", "304L", "Sample Mill A", "SAMPLE-CERT-002", "33.40 x 2.77", 80, 1014.6, -45, "DEMO-MTC-002", -10, None, "Certified"),
    ("DEMO-H003", "316L", "Sample Mill B", "SAMPLE-CERT-003", "114.3 x 6.02", 20, 1948.7, -30, None, None, None, "In production"),
    ("DEMO-H004", "304", "Sample Mill B", "SAMPLE-CERT-004", "21.34 x 2.11", 100, 606.5, -12, None, None, None, "In stock"),
    ("DEMO-H005", "2205", "Sample Mill C", "SAMPLE-CERT-005", "48.30 x 3.68", 30, 724.3, -8, None, None, None, "On hold"),
    ("DEMO-H006", "304L", "Sample Mill C", "SAMPLE-CERT-006", "26.67 x 2.87", 60, 612.6, -5, None, None, None, "In stock"),
]
INSTRUMENTS = [("Vernier caliper", "DEMO-VC-01", 120), ("Micrometer", "DEMO-MC-01", 20), ("Pressure gauge", "DEMO-PG-01", -3),
               ("Hardness tester", "DEMO-HT-01", 45), ("Measuring tape", "DEMO-MT-01", 8)]


def header(ws, row, titles, widths):
    for i, (t, w) in enumerate(zip(titles, widths), start=1):
        c = ws.cell(row=row, column=i, value=t)
        c.font, c.fill, c.border = HEAD, FILL, THIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w


def build(path="heat_traceability_register.xlsx"):
    wb = Workbook()

    # ---------- README ----------
    rd = wb.active
    rd.title = "README"
    rd.column_dimensions["A"].width = 110
    lines = [
        ("Heat Traceability Register - free Excel template", Font(bold=True, size=16, color=NAVY)),
        ("Track each heat from the raw-material certificate to the final Mill Test Certificate (MTC) and dispatch.", None),
        ("", None),
        ("SHEETS", Font(bold=True, color=NAVY)),
        ("REGISTER - one row per heat and size. Grade and Status are drop-down lists.", None),
        ("LOOKUP - type a heat number in the yellow cell to see everything about it.", None),
        ("CALIBRATION - instrument due dates; overdue = red, due within 30 days = amber.", None),
        ("DASHBOARD - counts and kg by status and grade, updated automatically.", None),
        ("", None),
        ("ALL DATA IN THIS FILE IS SAMPLE DATA (DEMO-...). Clear sample inputs only. Preserve formulas and IDs.", Font(bold=True, color="B91C1C")),
        ("Formulas use INDEX/MATCH, COUNTIFS and SUMIFS - they work in Excel 2010 and later.", None),
        ("", None),
        ("Made by Manuar Hosen Khan - QA/QC & QHSE Documentation - manuarhosen.com - MIT licence", Font(italic=True, color="5B6678")),
    ]
    for r, (t, f) in enumerate(lines, start=1):
        c = rd.cell(row=r, column=1, value=t)
        if f:
            c.font = f

    # ---------- REGISTER ----------
    rg = wb.create_sheet("REGISTER")
    titles = ["Heat No.", "Grade", "Supplier", "Supplier cert. no.", "Size (OD x wall, mm)", "Qty (pcs)", "Weight (kg)",
              "Received", "MTC no.", "MTC date", "Dispatch date", "Status", "Days since received"]
    header(rg, 1, titles, [14, 8, 15, 18, 18, 9, 11, 12, 15, 12, 13, 14, 11])
    rg.row_dimensions[1].height = 32
    for r, row in enumerate(ROWS, start=2):
        heat, grade, sup, cert, size, qty, kg, rec, mtc, mtcd, disp, st = row
        vals = [heat, grade, sup, cert, size, qty, kg, TODAY + dt.timedelta(days=rec), mtc,
                TODAY + dt.timedelta(days=mtcd) if mtcd is not None else None,
                TODAY + dt.timedelta(days=disp) if disp is not None else None, st]
        for c, v in enumerate(vals, start=1):
            cell = rg.cell(row=r, column=c, value=v)
            cell.border = THIN
            if isinstance(v, dt.date):
                cell.number_format = "dd-mmm-yyyy"
        rg.cell(row=r, column=7).number_format = "#,##0.0"
        rg.cell(row=r, column=13, value=f'=IF(H{r}="","",TODAY()-H{r})').border = THIN
    last = 1 + len(ROWS)
    tab = Table(displayName="Register", ref=f"A1:M{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    rg.add_table(tab)
    rg.freeze_panes = "B2"
    dv_g = DataValidation(type="list", formula1='"' + ",".join(GRADES) + '"', allow_blank=True)
    dv_s = DataValidation(type="list", formula1='"' + ",".join(STATUS) + '"', allow_blank=True)
    rg.add_data_validation(dv_g); rg.add_data_validation(dv_s)
    dv_g.add("B2:B1000"); dv_s.add("L2:L1000")
    rg.conditional_formatting.add("L2:L1000", CellIsRule(operator="equal", formula=['"On hold"'],
                                  fill=PatternFill("solid", bgColor="FDE2E1"), font=Font(color="B91C1C", bold=True)))
    rg.conditional_formatting.add("A2:A1000", FormulaRule(formula=['AND(A2<>"",COUNTIF($A$2:$A$1000,A2)>1)'],
                                  fill=PatternFill("solid", bgColor="FFF4CC")))   # duplicate heat warning

    # ---------- LOOKUP ----------
    lk = wb.create_sheet("LOOKUP")
    lk.column_dimensions["A"].width = 24; lk.column_dimensions["B"].width = 30
    lk["A1"] = "Find a heat"; lk["A1"].font = Font(bold=True, size=14, color=NAVY)
    lk["A3"] = "Heat No. (type here)"; lk["A3"].font = Font(bold=True)
    lk["B3"] = "DEMO-H002"
    lk["B3"].fill = PatternFill("solid", fgColor="FFF4CC"); lk["B3"].border = THIN
    for i, t in enumerate(titles[1:12], start=5):
        col = i - 3          # REGISTER column number (B=2 ... L=12)
        lk.cell(row=i, column=1, value=t).font = Font(color="5B6678")
        ref = f'INDEX(REGISTER!${chr(64 + col)}:${chr(64 + col)},MATCH($B$3,REGISTER!$A:$A,0))'
        c = lk.cell(row=i, column=2, value=f'=IFERROR(IF({ref}="","",{ref}),"Not found")')   # blank stays blank (no 00-Jan-1900)
        c.border = THIN
        if titles[col - 1] in ("Received", "MTC date", "Dispatch date"):
            c.number_format = "dd-mmm-yyyy"
    lk["A17"] = "Excel 365 / 2021 users can also use: =XLOOKUP(B3, REGISTER!A:A, REGISTER!B:B, \"Not found\")"
    lk["A17"].font = Font(italic=True, color="5B6678")

    # ---------- CALIBRATION ----------
    cl = wb.create_sheet("CALIBRATION")
    header(cl, 1, ["Instrument", "ID", "Next calibration due", "Days left", "Status"], [20, 14, 20, 10, 16])
    for r, (name, iid, days) in enumerate(INSTRUMENTS, start=2):
        cl.cell(row=r, column=1, value=name).border = THIN
        cl.cell(row=r, column=2, value=iid).border = THIN
        d = cl.cell(row=r, column=3, value=TODAY + dt.timedelta(days=days)); d.number_format = "dd-mmm-yyyy"; d.border = THIN
        cl.cell(row=r, column=4, value=f"=C{r}-TODAY()").border = THIN
        cl.cell(row=r, column=5, value=f'=IF(D{r}<0,"OVERDUE",IF(D{r}<=30,"Due soon","OK"))').border = THIN
    end = 1 + len(INSTRUMENTS)
    rng = f"A2:E{end + 50}"
    cl.conditional_formatting.add(rng, FormulaRule(formula=["AND(ISNUMBER($D2),$C2<>\"\",$D2<0)"], fill=PatternFill("solid", bgColor="FDE2E1")))
    cl.conditional_formatting.add(rng, FormulaRule(formula=["AND(ISNUMBER($D2),$C2<>\"\",$D2>=0,$D2<=30)"], fill=PatternFill("solid", bgColor="FFF4CC")))
    cl.conditional_formatting.add(rng, FormulaRule(formula=["AND(ISNUMBER($D2),$C2<>\"\",$D2>30)"], fill=PatternFill("solid", bgColor="E3F4E8")))

    # ---------- DASHBOARD ----------
    db = wb.create_sheet("DASHBOARD")
    db.column_dimensions["A"].width = 18; db.column_dimensions["B"].width = 12; db.column_dimensions["C"].width = 14
    db["A1"] = "Register dashboard"; db["A1"].font = Font(bold=True, size=14, color=NAVY)
    db["A3"] = "Total heats"; db["B3"] = "=COUNTA(REGISTER!A2:A1000)"
    db["A4"] = "Total weight (kg)"; db["B4"] = "=SUM(REGISTER!G2:G1000)"; db["B4"].number_format = "#,##0.0"
    db["A5"] = "Instruments overdue"; db["B5"] = '=COUNTIF(CALIBRATION!E2:E1000,"OVERDUE")'
    for c in ("A3", "A4", "A5"):
        db[c].font = Font(bold=True)
    header_row = 7
    for i, t in enumerate(["Status", "Heats", "Weight (kg)"], start=1):
        c = db.cell(row=header_row, column=i, value=t); c.font, c.fill, c.border = HEAD, FILL, THIN
    for r, st in enumerate(STATUS, start=header_row + 1):
        db.cell(row=r, column=1, value=st).border = THIN
        db.cell(row=r, column=2, value=f'=COUNTIFS(REGISTER!$L$2:$L$1000,A{r})').border = THIN
        k = db.cell(row=r, column=3, value=f'=SUMIFS(REGISTER!$G$2:$G$1000,REGISTER!$L$2:$L$1000,A{r})'); k.border = THIN; k.number_format = "#,##0.0"
    g0 = header_row + len(STATUS) + 2
    for i, t in enumerate(["Grade", "Heats", "Weight (kg)"], start=1):
        c = db.cell(row=g0, column=i, value=t); c.font, c.fill, c.border = HEAD, FILL, THIN
    for r, g in enumerate(GRADES, start=g0 + 1):
        db.cell(row=r, column=1, value=g).border = THIN
        db.cell(row=r, column=2, value=f'=COUNTIFS(REGISTER!$B$2:$B$1000,A{r})').border = THIN
        k = db.cell(row=r, column=3, value=f'=SUMIFS(REGISTER!$G$2:$G$1000,REGISTER!$B$2:$B$1000,A{r})'); k.border = THIN; k.number_format = "#,##0.0"

    # Keep preassigned IDs fixed through sorting and edits. Never re-use a retired row.
    from openpyxl.utils import get_column_letter
    names = ["Record ID","Coil / raw lot","Work order","Finished lot","Instrument ID","NCR ref","NCR state","Heat check","Certificate check","Calibration","Release review"]
    for j, label in enumerate(names,14):
        col=get_column_letter(j)
        rg.column_dimensions[col].width=23
        cell=rg.cell(1,j,label)
        cell.font,cell.fill=HEAD,FILL
        lk.cell(j+5,1,label)
        lk.cell(j+5,2,f'=IF(COUNTIF(REGISTER!A2:A1000,B3)<>1,"Check heat",IFERROR(INDEX(REGISTER!{col}2:{col}1000,MATCH(B3,REGISTER!A2:A1000,0))&"",""))')
    tab.ref="A1:X1000"
    for j in range(5,16):
        cell=lk.cell(j,2)
        cell.value=f'=IF(COUNTIF(REGISTER!A2:A1000,B3)>1,"Multiple rows - filter register",{cell.value[1:]})'
    ncr=DataValidation(type="list",formula1='"Open,Closed"',allow_blank=True)
    rg.add_data_validation(ncr)
    ncr.add("T2:T1000")
    for r in range(2,1001):
        rg[f'N{r}']=f"HTR-{r-1:05d}"
        if r<=last:
            for col, value in zip('OPQR',[f'DEMO-COIL-{r}',f'DEMO-WO-{r}',f'DEMO-FG-{r}' if r<4 else None,INSTRUMENTS[(r-2)%len(INSTRUMENTS)][1]]):
                rg[f'{col}{r}']=value
        rg[f'M{r}']=f'=IF(H{r}="","",TODAY()-H{r})'
        rg[f'U{r}']=f'=IF(A{r}="","",IF(COUNTIF(A$2:A$1000,A{r})>1,"DUPLICATE","Unique"))'
        rg[f'V{r}']=f'=IF(A{r}="","",IF(TRIM(D{r})="","Missing supplier",IF(TRIM(I{r})="","Missing MTC","Complete")))'
        rg[f'W{r}']=f'=IF(A{r}="","",IF(OR(R{r}="",COUNTIF(CALIBRATION!B$2:B$1000,R{r})<>1),"Check ID",IFERROR(VLOOKUP(R{r},CALIBRATION!B$2:E$1000,4,FALSE),"Check ID")))'
        rg[f'X{r}']=f'=IF(A{r}="","",IF(OR(U{r}<>"Unique",V{r}<>"Complete",AND(W{r}<>"OK",W{r}<>"Due soon"),TRIM(O{r})="",TRIM(P{r})="",TRIM(Q{r})="",AND(S{r}<>"",T{r}<>"Closed"),AND(S{r}="",T{r}<>""),L{r}="On hold"),"HOLD","Review"))'
        cl[f'C{r}'].number_format="dd-mmm-yyyy"
        cl[f'D{r}']=f'=IF(ISNUMBER(C{r}),C{r}-TODAY(),"")'
        cl[f'E{r}']=f'=IF(B{r}="","",IF(D{r}="","Missing date",IF(D{r}<0,"OVERDUE",IF(D{r}<=30,"Due soon","OK"))))'
    rg['S6']='DEMO-NCR-001'
    rg['T6']='Open'
    for sheet,area,formula in [(rg,'U2:X1000','$X2="HOLD"'),(cl,'A2:E1000','$E2="OVERDUE"')]:
        sheet.conditional_formatting.add(area, FormulaRule(formula=[formula],fill=PatternFill('solid', bgColor='FDE2E1')))
    for j,(label,col,pattern) in enumerate([('Repeated heat rows','U','DUPLICATE'),('Certificate gaps','V','Missing*'),('Open NCR rows','T','Open'),('Held rows','X','HOLD')],23):
        db[f'A{j}']=label
        db[f'B{j}']=f'=COUNTIF(REGISTER!{col}2:{col}1000,"{pattern}")'
    db['B27']='=COUNTIF(CALIBRATION!E2:E1000,"Due soon")'
    db['A27']='Due within 30 days'
    db.column_dimensions['A'].width=26
    db['A3']='Heat records'
    rd['A22']='Use rows 2–1000. Keep M, N and U–X intact. IDs are reserved per row. Do not delete or reuse records.'
    rd['A23']='Enter raw lot, work order, finished lot, instrument and NCR details in O–T. Review flagged rows before release.'
    rd['A24']='Repeated heats can be legitimate splits. Filter REGISTER to see all matches. Review is never release approval.'

    rd['A25']='Sample weights are calculated for 6 m pieces.'

    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = GOLD if ws.title == "README" else NAVY
    wb.properties.creator = "Manuar Hosen Khan"
    wb.properties.title = "Heat Traceability Register (template)"
    wb.active = 1
    wb.save(path)
    return path


if __name__ == "__main__":
    print("written", build())
