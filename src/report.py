"""One CPA working paper and three concise views of the same calculation."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
import tax

names = ["Executive Summary", "Corporate Tax Calculation", "CCA Schedule", "Tax Planning"]
NAVY, TEAL, WHITE = "102A44", "00766E", "FFFFFF"
MINT, PALE, MUTED = "DCF3EF", "EFF4F8", "405D73"
MONEY = '#,##0.00;(#,##0.00);"-"'
NOTICE = "FICTIONAL    /    EDUCATIONAL USE ONLY    /    NOT FOR FILING"


def put(s, r, c, value, end=None, *, bg=WHITE, fg=NAVY, size=11,
        bold=False, fmt=None, align=None, rule=None):
    if end and end > c:
        s.merge_cells(start_row=r, start_column=c, end_row=r, end_column=end)
    cell = s.cell(r, c, value)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=size, color=fg, bold=bold)
    align = align or ("right" if fmt else "left")
    cell.alignment = Alignment(horizontal=align, vertical="center",
                               indent=int(align != "center"), shrink_to_fit=True)
    if fmt:
        cell.number_format = fmt
    if rule:
        cell.border = Border(bottom=Side(style=rule, color=TEAL))
    return cell


def band(s, row, label, color=NAVY, height=24, font=12):
    s.row_dimensions[row].height = height
    put(s, row, 1, label, s.n, bg=color, fg=WHITE, bold=True, size=font)


def headers(s, row, labels):
    s.row_dimensions[row].height = 40 if any("\n" in t for t in labels) else 23
    for j, label in enumerate(labels, 1):
        put(s, row, j, label, bg=TEAL, fg=WHITE, bold=True,
            align="right" if j > (3 if s.title == names[1] else 1) else "left")


def setup(wb, d, index, widths):
    s = wb.create_sheet(names[index])
    s.n = len(widths)
    for j, width in enumerate(widths, 1):
        s.column_dimensions[get_column_letter(j)].width = width
    s.sheet_view.showGridLines = False
    s.sheet_view.zoomScale = [85, 90, 85, 85][index]
    s.sheet_properties.tabColor = TEAL if index in (1, 3) else NAVY
    s.sheet_properties.pageSetUpPr.fitToPage = True
    s.page_setup.paperSize = s.PAPERSIZE_A3 if index == 0 else s.PAPERSIZE_A4
    s.page_setup.orientation = "portrait" if index == 1 else "landscape"
    s.page_setup.fitToWidth = s.page_setup.fitToHeight = 1
    s.page_margins = PageMargins(left=.28, right=.28, top=.3, bottom=.3, header=.1, footer=.1)
    s.print_options.horizontalCentered = True
    for row in range(1, [18, 43, 18, 19][index]):
        s.row_dimensions[row].height = 19 if index == 1 else 28
    if index:
        band(s, 1, names[index], height=35, font=18)
        put(s, 2, 1, d["r"]["company"] + "    /    31 December 2025    /    CAD    /    Simulated Tax Report",
            s.n, fg=MUTED, bg=PALE, bold=True)
        s.row_dimensions[3].height = 8
        s.freeze_panes = "A4"
    return s


def footer(s, r):
    s.row_dimensions[r-1].height = 10
    s.row_dimensions[r].height = 24
    put(s, r, 1, NOTICE, s.n, fg=MUTED, bg=PALE, size=10, bold=True)


def working_paper(wb, d):
    s = setup(wb, d, 1, [13, 39, 35, 17, 19])
    inc, f, o, t = d["inc"], d["f"], d["o"], d["t"]
    headers(s, 4, ["Reference", "Description", "Calculation", "Adjustment", "Amount"])

    def line(r, ref, label, detail, value, adj=False, total=False):
        bg = MINT if total else PALE if r % 2 == 0 else WHITE
        for j, item in enumerate([ref, label, detail], 1):
            put(s, r, j, item, bg=bg, bold=total and j == 2,
                fg=NAVY if j == 2 else MUTED, size=10 if j == 1 else 11)
        for j in (4, 5):
            active = j == (4 if adj else 5)
            put(s, r, j, value if active else None, fmt=MONEY, bg=bg, bold=total,
                fg=TEAL if total else NAVY, rule="double" if total and active else None)

    band(s, 5, "01    Net income for tax purposes")
    line(6, "Books", "Accounting income before tax", "Income statement", d["pre"])
    line(7, "S1  104", "Add   Accounting depreciation", "Book expense", inc["depreciation_addback"], True)
    meals = d["s"]["Meals and entertainment"]
    rate = tax.RULES["meal_disallowed"]
    line(8, "S1  121", "Add   Non-deductible meals & entertainment",
         f"{meals:,.2f} × {rate:.0%}", f"=ROUND({meals}*{rate},2)", True)
    line(9, "S1  128", "Add   Non-deductible fines", "100% of municipal fines", inc["fines_addback"], True)
    line(10, "S1  403", "Less   Capital cost allowance", "Classes 8 and 50", "=-'CCA Schedule'!H8", True)
    line(11, "T2  300", "Net income for tax purposes", "Book income + net adjustments",
         "=ROUND(E6+SUM(D7:D10),2)", total=True)

    band(s, 12, "02    Taxable income")
    line(13, "T2  300", "Net income for tax purposes", "From section 1", "=E11")
    line(14, "T2  331", "Less   Non-capital losses", f'{inc["loss_origin"]} loss applied', -inc["losses_used"], True)
    line(15, "T2  360", "Taxable income", "Net income less losses", "=ROUND(E13+D14,2)", total=True)

    band(s, 16, "03    Small business deduction")
    line(17, "T2  400", "Active business income", "All income earned in Ontario", "=E11")
    line(18, "T2  405", "Adjusted taxable income", "No foreign tax adjustments", "=E15")
    line(19, "T2  428", "Available business limit", "Federal and Ontario each", f["available_limit"])
    line(20, "T2 / S500", "Income eligible for the small business rate", "Least of the three amounts above",
         "=MIN(E17:E19)", total=True)

    def component(row, ref, label, base, rate, deduction=False):
        # Retain precision until the net tax is rounded, matching the engine.
        calc = f'={text(base)}&" × {float(rate)*100:g}%"'
        sign = "-" if deduction else ""
        line(row, ref, label, calc, f"={sign}{base}*{rate}", deduction)

    band(s, 21, "04    Federal Part I tax")
    fed = tax.RULES["federal"]
    component(22, "T2  550", "Basic federal tax", "E15", fed["basic"])
    component(23, "T2  608", "Less   Federal tax abatement", "E15", fed["abatement"], True)
    component(24, "T2  430", "Less   Small business deduction", "E20", fed["sbd"], True)
    if f["general_base"]:
        component(25, "T2  638", "Less   General rate reduction", "(E15-E20)",
                  fed["general_reduction"], True)
    else:
        s.row_dimensions[25].hidden = True
    line(26, "T2  700", "Net federal Part I tax", "Basic tax less reductions",
         "=ROUND(E22+SUM(D23:D25),2)", total=True)

    band(s, 27, "05    Ontario corporate income tax and settlement")
    rate = o["general_rate"]
    component(28, "S500  1C", "Basic Ontario corporate tax", "E15", rate)
    component(29, "S500  2O", "Less   Ontario small business deduction", "E20",
              rate - o["small_rate"], True)
    line(30, "T2  760", "Net Ontario corporate income tax", "Basic tax less deduction",
         "=ROUND(E28+D29,2)", total=True)
    line(31, "T2  770", "Total corporate income tax", "Federal + Ontario", "=ROUND(E26+E30,2)", total=True)
    line(32, "T2  840", "Less   Tax instalments", "Payments on account", -t["instalments"], True)
    line(33, "T2", '=IF(E33<0,"Refund",IF(E33=0,"No balance due","Balance owing"))',
         "Total tax less instalments", "=ROUND(E31+D32,2)", total=True)

    band(s, 34, "06    Accounting adjustment")
    line(35, "Books", "Original accounting tax provision", "Before adjustment", t["book_provision"])
    line(36, "", "Calculated current income tax", "Before instalments", "=E31")
    line(37, "", "Difference", "Calculated tax less provision", "=ROUND(E36-E35,2)", total=True)
    put(s, 38, 1, "Proposed adjusting journal entry", 3, bold=True, fg=TEAL)
    for j, title in [(4, "Debit"), (5, "Credit")]:
        put(s, 38, j, title, align="right", bold=True, fg=TEAL)
    for r, sign, col in [(39, ">", 4), (40, "<", 5)]:
        put(s, r, 1, f'=IF(E37=0,"No posting",IF(E37{sign}0,"Current income tax expense","Income tax payable"))',
            3, bg=PALE)
        put(s, r, col, "=ABS(E37)", fmt=MONEY, bold=True)
    footer(s, 42)


def text(ref):
    return f'TEXT({ref},"#,##0.00")'


def capital(wb, d):
    s = setup(wb, d, 2, [14, 17, 16, 16, 25, 12, 17, 17, 17])
    headers(s, 5, ["CCA class", "Opening UCC", "Additions", "Dispositions",
                   "First-year incentive\nadjustment", "CCA rate", "Maximum CCA", "CCA claimed", "Closing UCC"])
    s["E5"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, indent=1)
    for r, key in enumerate(("8", "50"), 6):
        pool = d["cca"][key]
        vals = [key, pool["opening"], pool["additions"], pool["disposition_credit"],
                pool["extra_first_year_base"], pool["rate"], f"=MIN(B{r}+C{r}-D{r},ROUND((B{r}+C{r}-D{r}+E{r})*F{r},2))",
                f"=G{r}", f"=ROUND(B{r}+C{r}-D{r}-H{r},2)"]
        for j, value in enumerate(vals, 1):
            put(s, r, j, value, bg=PALE if r == 6 else WHITE, bold=j in (1,8),
                fmt=None if j == 1 else "0%" if j == 6 else MONEY)
    for j, c in enumerate("ABCDEFGHI", 1):
        put(s, 8, j, "Total" if j == 1 else None if j == 6 else f"=SUM({c}6:{c}7)",
            fmt=None if j == 1 else MONEY, bg=MINT, fg=TEAL, bold=True, rule="double")
    band(s, 10, "Maximum CCA by class")
    for r, name in [(6,"8    Office furniture"), (7,"50    Computers")]:
        put(s, r+5, 1, name, 2, bold=True, bg=PALE)
        formula = f'="("&{text(f"B{r}")}&" + "&{text(f"C{r}")}&" − "&{text(f"D{r}")}&" + "&{text(f"E{r}")}&") × "&TEXT(F{r},"0%")'
        put(s, r+5, 3, formula, 8)
        put(s, r+5, 9, f"=G{r}", fmt=MONEY, bold=True)
    extra = tax.RULES["cca"]["8"]["riip_extra_base"]
    put(s, 14, 1, f"The first-year incentive adds {extra:.0%} of eligible new furniture to the CCA base only.", 9, fg=MUTED)
    put(s, 15, 1, "Closing UCC = opening undepreciated capital cost + additions − dispositions − CCA claimed.", 9, fg=MUTED)
    footer(s, 17)


def planning(wb, d):
    s = setup(wb, d, 3, [32, 16, 16, 18, 18, 17, 17, 17])
    headers(s, 5, ["Scenario", "CCA claim", "Loss claim", "Taxable income", "Current tax",
                   "Balance due", "Closing UCC", "Losses left"])
    cases = [("Maximum CCA + full loss","max","max"), ("Maximum CCA only","max",0),
             ("Full loss only",0,"max"), ("Neither deduction",0,0)]
    for r, (name, cca, loss) in enumerate(cases, 6):
        case = tax.calculate(d["data"], loss, {k:cca for k in d["cca"]})
        inc, t = case["income"], case["settlement"]
        vals = [name, inc["claimed_cca"], inc["losses_used"], inc["taxable_income"],
                t["total_tax"], t["owing"]-t["refund"], sum(v["closing"] for v in case["CCA"].values()),
                inc["carryforward"]]
        for j, value in enumerate(vals, 1):
            put(s, r, j, value, fmt=MONEY if j > 1 else None, bold=r == 6,
                bg=MINT if r == 6 else PALE if r%2 else WHITE)
    band(s, 11, "Current tax saved")
    for r, name, detail, formula in [(12,"Capital cost allowance","Neither deduction less CCA only","=ROUND(E9-E7,2)"),
            (13,"Non-capital losses","CCA only less both deductions","=ROUND(E7-E6,2)"),
            (14,"Total savings","Both deductions compared with neither","=ROUND(SUM(H12:H13),2)")]:
        put(s,r,1,name,bold=True)
        put(s,r,2,detail,7,fg=MUTED)
        put(s,r,8,formula,fmt=MONEY,bold=True,bg=MINT)
    put(s,16,1,"Claiming more now leaves fewer deductions for future years. Consider expected profits and loss expiry.",8,fg=MUTED)
    footer(s,18)


def dashboard(s, d):
    ref = "'Corporate Tax Calculation'!"
    band(s, 1, d["r"]["company"], height=52, font=25)
    band(s, 2, "CORPORATE TAX    /    ONTARIO    •    31 DECEMBER 2025    /    CAD    •    Simulated Tax Report",
         height=32, font=13)
    for row, cards in [(4,[("Income before tax",6),("Net income for tax",11),("Taxable income",15)]),
                       (7,[("Current income tax",31),("Instalments paid",32),("Balance owing",33)])]:
        s.row_dimensions[row].height=33
        s.row_dimensions[row+1].height=50
        for j,(label,r) in enumerate(cards,1):
            bg = TEAL if r==33 else PALE if row==4 else NAVY
            put(s,row,j,label,bg=bg,fg=MUTED if row==4 else WHITE,size=15,bold=True)
            put(s,row+1,j,"="+ref+"E"+str(r) if r!=32 else "=-"+ref+"D32",
                fmt='"$"#,##0.00',align="left",bold=True,bg=bg,fg=NAVY if row==4 else WHITE,size=25)
    for j, (label, formula) in enumerate([("Federal tax","="+ref+"E26"),("Ontario tax","="+ref+"E30"),
                                         ("Effective tax rate","=IFERROR(A8/A5,0)")],1):
        put(s,10,j,label,fg=MUTED,bold=True,size=15)
        put(s,11,j,formula,fmt="0.00%" if j==3 else '"$"#,##0.00',align="left",bold=True,size=19)
    s.row_dimensions[11].height=36
    band(s,13,"Current tax saved compared with claiming neither deduction",TEAL,34,15)
    for j,label in enumerate(["CCA","Non-capital losses","Total tax saved"],1):
        put(s,14,j,label,fg=MUTED,bg=MINT,size=14,bold=True)
        put(s,15,j,f"='Tax Planning'!H{11+j}",fmt='"$"#,##0.00',align="left",bg=MINT,fg=TEAL,bold=True,size=21)
    s.row_dimensions[15].height=42
    for r in [3,6,9,12]:
        s.row_dimensions[r].height=12
    footer(s,17)


def report(d, path):
    wb = Workbook()
    wb.remove(wb.active)
    summary = setup(wb, d, 0, [48,48,48])
    working_paper(wb, d)
    capital(wb, d)
    planning(wb, d)
    dashboard(summary, d)
    wb.save(path)


