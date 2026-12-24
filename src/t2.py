"""Simulated T2, adjusted statements and schedule reconciliations."""

import json
import sys
from decimal import ROUND_HALF_UP
from decimal import Decimal as D
from pathlib import Path

root = Path(__file__).resolve().parent
sys.path.insert(0, str(root))
import tax as engine
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen.canvas import Canvas

MARK = "SIMULATED — EDUCATIONAL USE ONLY — NOT FOR FILING"
forms = json.loads((root / "cra_forms.json").read_text())


def whole(x):
    return D(x).quantize(D(1), rounding=ROUND_HALF_UP)


def money(v):
    if isinstance(v, str):
        return v
    return f"({-v:,.2f})" if v < 0 else f"{v:,.2f}"


def w(v):
    return f"{whole(v):,}"


def build(path):
    data = engine.read_inputs(path)
    source = path.name
    r = engine.calculate(data)
    inc, f, o, t, cca = [r[k] for k in ("income", "federal", "ontario", "settlement", "CCA")]

    def sheet(name, col=1):
        return {row[0]: row[col] for row in data[name]}

    corp = sheet("Corporation")
    s = sheet("Income statement")
    b = sheet("Balance sheet", 2)
    eq = sheet("Equity movement")
    assets = data["Asset register"]
    owners = data["Shareholders"]
    div = D(eq["Dividends paid"])
    checks = []

    def check(name, x, y):
        if x != y:
            raise ValueError(f"{name}: {x} vs {y}")
        checks.append((name, x, y))

    if len(assets) != 3 or len(owners) != 2 or len(data["CCA pools"]) != 2:
        raise ValueError("The linked report supports the supplied three-lot, two-owner structure only")
    if inc["prior_losses"] != inc["losses_used"] or inc["new_loss"] or r["limit_inputs"]["prior_AAII"]:
        raise ValueError("Report requires full loss use and a zero investment history")
    if engine.calculate(data, 0, {"8": 0, "50": 0})["federal"]["general_base"]:
        raise ValueError("Report assumes all four scenarios qualify for the lower tax rate")
    check("Class scope", sorted(cca), ["50", "8"])
    check(
        "No disposal or unclassified adjustments",
        sum(a[7] + a[8] for a in assets) + abs(inc["other_signed"]),
        0,
    )
    check(
        "Prior-year taxable capital within threshold",
        r["limit_inputs"]["taxable_capital"] <= engine.RULES["capital_range"][0],
        True,
    )
    check("Loan and current tax presentation", t["refund"], 0)
    check("Share ownership", sum(D(str(x[4])) for x in owners), 1)
    check("Issued shares", sum(x[3] for x in owners), corp["Shares outstanding"])
    check("Common stock", sum(x[6] for x in owners), b["Share capital"])
    tax = t["total_tax"]
    delta = t["expense_change"]
    pre = inc["book_pretax"]
    ni = pre - tax
    cash, ar, ap, acc, loan, stock = [
        D(b[k])
        for k in (
            "Cash",
            "Accounts receivable",
            "Accounts payable",
            "Accrued liabilities",
            "Bank loan",
            "Share capital",
        )
    ]
    pay = D(b["Income tax payable"]) + delta
    re = D(eq["Opening retained earnings"]) + ni - div
    check("Adjusted retained earnings", re, D(b["Retained earnings"]) - delta)
    check("Adjusted current tax payable", pay, t["owing"])
    check("Adjusted earnings", ni, t["revised_net_income"])

    def cost(k):
        return sum(a[5] + a[6] for a in assets if a[2] == k)

    def amort(k):
        return -sum(a[9] + a[10] for a in assets if a[2] == k)

    gross = cost(8) + cost(50)
    contra = amort(8) + amort(50)
    check("Gross assets", gross, b["Capital assets at cost"])
    check("Accumulated depreciation", contra, b["Accumulated depreciation"])
    total = cash + ar + gross + contra
    debt = ap + acc + loan + pay
    check("Adjusted assets vs liabilities and equity", total, debt + stock + re)
    sales = s["Consulting revenue"]
    costs = [
        ("8523", "Client meals", s["Meals and entertainment"]),
        ("8670", "Tangible asset amortization", s["Accounting depreciation"]),
        ("8710", "Business interest", s["Interest"]),
        ("8810", "Office costs", s["Office expenses"]),
        ("8860", "Professional services", s["Professional fees"]),
        ("8911", "Office lease", s["Rent"]),
        ("9060", "Payroll and benefits", s["Salaries and benefits"]),
        ("9270", "Other costs including fines", s["Other operating expenses"] + s["Fines"]),
    ]
    expenses = sum(x[-1] for x in costs)
    check("Operating statement", sales - expenses, pre)
    g125 = (
        [
            ("8000", "Consulting sales", sales),
            ("8089", "Sales subtotal", sales),
            ("8299", "Total revenue", sales),
            ("8518", "Cost of sales", 0),
            ("8519", "Gross profit", sales),
        ]
        + costs
        + [
            ("9367", "Operating expenses", expenses),
            ("9368", "Total expenses before tax", expenses),
            ("9369", "Non-farming profit", pre),
            ("9970", "Income before tax", pre),
            ("9990", "Current income taxes", tax),
            ("9999", "Net income after tax", ni),
        ]
    )
    g100 = [
        ("1000", "Bank balance", cash),
        ("1062", "Trade receivables", ar),
        ("1599", "Current assets", cash + ar),
        ("1774", "Computers", cost(50)),
        ("1775", "Computer amortization", amort(50)),
        ("1787", "Furniture", cost(8)),
        ("1788", "Furniture amortization", amort(8)),
        ("2008", "Gross tangible assets", gross),
        ("2009", "Accumulated amortization", contra),
        ("2599", "Assets", total),
        ("2621", "Supplier accounts", ap),
        ("2620", "Mixed accruals only", acc),
        ("2680", "Income tax payable", pay),
        ("2700", "Demand operating loan", loan),
        ("3139", "Current liabilities", debt),
        ("3499", "Liabilities", debt),
        ("3500", "Common share capital", stock),
        ("3600", "Retained earnings", re),
        ("3620", "Equity", stock + re),
        ("3640", "Liabilities and equity", debt + stock + re),
        ("3660", "Opening retained earnings", eq["Opening retained earnings"]),
        ("3680", "Net income", ni),
        ("3700", "Dividends declared and paid", -div),
        ("3849", "Closing retained earnings", re),
    ]
    g = {k: whole(v) for k, label, v in g125 + g100}
    check("GIFI 2599 vs 3640", g["2599"], g["3640"])
    check("GIFI 3499 plus 3620", g["3499"] + g["3620"], g["3640"])
    check("GIFI 9999 vs 3680", g["9999"], g["3680"])
    check("GIFI 9970 less 9990", g["9970"] - g["9990"], g["9999"])
    check("GIFI 3660 + 3680 + 3700", g["3660"] + g["3680"] + g["3700"], g["3600"])
    check("GIFI 3849 vs 3600", g["3849"], g["3600"])
    pools = list(cca.values())
    for k, a in cca.items():
        check(
            "Class " + k + " UCC continuity",
            a["opening"] + a["additions"] - a["disposition_credit"] - a["claimed"],
            a["closing"],
        )
        check("Class " + k + " maximum claim", a["claimed"], a["maximum"])
    claimed = sum(a["claimed"] for a in pools)
    check("Schedule 8 col 21 to S1 403", claimed, inc["claimed_cca"])
    adds = tax + inc["depreciation_addback"] + inc["meals_addback"] + inc["fines_addback"]
    net = ni + adds - claimed
    check("S1 C to T2 300", net, inc["net_for_tax"])

    loss = inc["losses_used"]
    ti = net - loss
    check("S4 130 to T2 331", inc["prior_losses"] - inc["carryforward"], loss)
    check("T2 360 to S500 1A", ti, inc["taxable_income"])
    check("Federal SBD base", min(net, ti, f["available_limit"]), f["small_base"])
    check("Federal Part I to 700", engine.cash(ti * f["small_rate"]), f["tax"])
    check("S500 2N to Ontario small base", min(net, ti, o["available_limit"]), o["small_base"])
    ont = o["tax"]
    check("S5 Ontario tax", engine.cash(ti * o["small_rate"]), ont)
    check("T2 700 and 760 to 770", f["tax"] + ont, tax)
    check("T2 770 less 890 after dividend review", tax - t["instalments"], pay)

    check("Book entry balances", t["book_provision"] - tax, t["book_payable"] - pay)
    hist = data["history"]
    dv = r["dividends"]
    check("S3 460 to S55 100", dv["paid"], div)
    check("S3 470 plus 465", dv["noneligible"] + dv["eligible"], div)
    check("S53 590 small-rate case", dv["grip"], 0)
    check("S55 190 to T2 710", dv["part_iii_1"], 0)
    check("Page 7 JJ to 784", dv["refund"], 0)
    check(
        "Settlement with dividend accounts",
        tax + dv["part_iii_1"] - dv["refund"] - t["instalments"],
        pay,
    )
    return locals()


navy = "#142E45"
teal = "#00685F"
gray = "#455D70"
amber = "#924A15"


class File:
    def __init__(self, name, d):
        self.path = name
        self.c = Canvas(str(self.path), pagesize=(612, 792))
        self.c.setTitle(d["r"]["company"] + " | " + name.stem)
        self.c.setAuthor("Educational tax simulation")
        self.d = d
        self.n = 0

    def line(self, x, y, s, size=10, color=navy, bold=False, right=False):
        font = "Helvetica-Bold" if bold else "Helvetica"
        self.c.setFont(font, size)
        self.c.setFillColor(HexColor(color))
        (self.c.drawRightString if right else self.c.drawString)(x, y, str(s))

    def box(self, x, y, width, height, color):
        self.c.setFillColor(HexColor(color))
        self.c.rect(x, y, width, height, fill=1, stroke=0)

    def page(self, code, title, tag):
        if self.n:
            self.finish()
        self.n += 1
        c = self.c
        c.bookmarkPage(str(self.n))
        c.addOutlineEntry(code + "  " + title, str(self.n))
        self.box(0, 729, 612, 63, navy)
        self.box(0, 725, 612, 4, teal)
        self.line(36, 757, self.d["r"]["company"], 15, "#FFFFFF", True)
        self.line(576, 757, "ONTARIO   /   CCPC     /     31 DEC 2025", 10, "#FFFFFF", True, True)
        self.line(36, 698, code.upper(), 10, teal, True)
        self.line(576, 698, tag.upper(), 9, amber, True, True)
        self.line(36, 665, title, 21, navy, True)
        self.y = 644

    def finish(self):
        if self.y < 64:
            raise ValueError(f"Overflow p{self.n} {self.y}")
        self.box(36, 39, 540, 20, "#F9EEE1")
        self.line(43, 46, MARK, 9, amber, True)
        self.line(568, 46, f"CAD     /     {self.n:02}", 9, navy, True, True)
        self.c.saveState()
        self.c.translate(305, 380)
        self.c.rotate(48)
        self.c.setFillAlpha(0.08)
        self.c.setFont("Helvetica-Bold", 18)
        self.c.drawCentredString(0, 0, MARK)
        self.c.restoreState()
        self.c.showPage()

    def save(self):
        self.finish()
        self.c.save()

    def para(self, s, warning=False):
        for line in simpleSplit(s, "Helvetica", 10, 534):
            self.line(37, self.y - 11, line, 10, amber if warning else gray)
            self.y -= 14
        self.y -= 9

    def head(self, s):
        self.line(36, self.y - 14, s, 12, teal, True)
        self.y -= 23

    def table(self, headers, rows, widths=None, h=20, right=None):
        widths = widths or [76, 326, 138]
        assert sum(widths) == 540
        if right is None:
            right = [len(widths) - 1]
        for idx, row in enumerate([headers] + list(rows)):
            strong = idx == 0 or str(row[0]).startswith("*")
            self.box(
                36,
                self.y - h,
                540,
                h,
                navy if not idx else "#D7EEE9" if strong else "#ECF2F6" if idx % 2 else "#F8FAFB",
            )
            x = 36
            for j, (value, width) in enumerate(zip(row, widths, strict=True)):
                value = str(value).lstrip("*")
                font = "Helvetica-Bold" if strong else "Helvetica"
                size = min(9.5, (width - 12) / max(0.1, self.c.stringWidth(value, font, 1)))
                if size < 7.3:
                    raise ValueError((self.n, value, size))
                align = j in right
                self.line(
                    x + width - 7 if align else x + 7,
                    self.y - h / 2 - 3,
                    value,
                    size,
                    "#FFFFFF" if idx == 0 else teal if strong else navy,
                    strong,
                    align,
                )
                x += width
            self.y -= h
        self.y -= 10

    def amounts(self, rows, h=20):
        self.table(["Reference", "Description", "CAD"], [(k, v, money(z)) for k, v, z in rows], h=h)


def render(d, path):

    r, inc, t, f, o, corp, cca, eq, s, b = [
        d[k] for k in ["r", "inc", "t", "f", "o", "corp", "cca", "eq", "s", "b"]
    ]
    pre, ni, tax, net, loss, ti, pay, div, delta, re, debt, total, stock, adds, claimed, ont = [
        d[k]
        for k in [
            "pre",
            "ni",
            "tax",
            "net",
            "loss",
            "ti",
            "pay",
            "div",
            "delta",
            "re",
            "debt",
            "total",
            "stock",
            "adds",
            "claimed",
            "ont",
        ]
    ]
    dv = d["dv"]
    doc = File(path, d)
    page, H, P, A, T = doc.page, doc.head, doc.para, doc.amounts, doc.table
    page("01   /   T2 E (25)", "Corporation income tax return", "Fictional tax file   /   2025")
    P(
        "This field-based simulation follows the CRA return and supporting schedules. It omits unused fields and barcodes. No return has been signed or transmitted."
    )
    T(
        ["Field", "Identification", "Response"],
        [
            ("001", "Business number", "SIM-MAPLE-ONLY"),
            ("002", "Legal name", r["company"]),
            ("040", "Corporation type", "1  /  CCPC"),
            (
                "060 / 061",
                "Tax year",
                corp["Year start"].strftime("%d %b %Y") + " - " + corp["Year end"].strftime("%d %b %Y"),
            ),
            ("080", "Resident in Canada", "Yes"),
            ("280", "Inactive", "No"),
            (
                "284 / 285",
                "Principal service and revenue share",
                corp["Business activity"] + "  /  100%",
            ),
            ("750", "Permanent establishment", corp["Province"]),
        ],
        [80, 245, 215],
    )
    H("Return summary   /   maximum CCA and full available losses")
    A(
        [
            ("300", "Income for tax", net),
            ("360", "Taxable income", ti),
            ("700", "Federal Part I tax", f["tax"]),
            ("760", "Ontario income tax", ont),
            ("770", "Combined income tax", tax),
            ("840", "Instalments", t["instalments"]),
            ("*Balance", "Simulated balance owing", pay),
        ]
    )
    P(
        "The non-eligible dividend generated no refund. Both refundable accounts were empty and there was no eligible designation. See pages 16 to 18 for the calculations.",
        True,
    )
    P(
        "Sources follow the schedule pages. All identifiers are deliberately invalid. Dollar columns retain cents unless marked as whole dollars."
    )
    page("T2   /   pages 1 to 3", "Filing profile and schedule selection", "Checklist")
    T(
        ["Field", "Disclosure", "Treatment"],
        [
            ("151", "Non-resident holders of voting shares", "No"),
            ("173", "Private company, holders at or above 10%", "Yes   /   S50"),
            ("201", "Book and tax income differ", "Yes   /   S1"),
            ("203", "Dividends for refund purposes", "Yes   /   S3"),
            ("204", "Apply prior losses", "Yes   /   S4"),
            ("205", "Credit or multiple jurisdictions", "No on supplied facts"),
            ("207", "Special income or partnership assignments", "No   /   S7 not triggered"),
            ("208", "Depreciable property", "Yes   /   S8"),
            ("265", "Taxable dividend paid", "Yes   /   S55"),
            ("268", "Eligible dividend or GRIP change", "No   /   worksheet"),
            ("270", "IFRS used", "No   /   internal books"),
            ("278", "EIFEL scope or election", "No   /   excluded CCPC"),
            ("290", "Substantive CCPC", "No, actual CCPC"),
        ],
        [75, 307, 158],
    )
    H("Financial reporting and Ontario")
    P(
        "Include GIFI schedules 100, 125 and 141 with the T2. Schedule 500 is a calculation worksheet. Schedule 5 Part 2 is shown to trace the Ontario deduction. Its Part 1 allocation is unnecessary for a single establishment."
    )
    P(
        "No association, special investment income, separate provincial credit or tax other than regular income tax is reported. There is no prior minimum tax credit or loss. No current minimum tax threshold is met."
    )
    H("Information to obtain")
    P(
        "Confirm registered and mailing addresses, records location, corporate history, ownership changes, prior returns, related transactions and all unanswered yes/no disclosures. The Toronto operating location does not establish a registered office.",
        True,
    )
    page("T2   /   pages 3 to 6", "Taxable income and small business limit", "Federal calculation")
    A(
        [
            ("300", "Schedule 1 amount C", net),
            ("331", "Prior losses used from Schedule 4 line 130", loss),
            ("*360", "Taxable income", ti),
            ("400", "Canadian active business income", inc["active_business_income"]),
            ("405", "Taxable income after foreign tax adjustments", ti),
            ("410", "Annual limit before reductions", f["initial_limit"]),
            ("415", "Taxable capital factor below threshold", 0),
            ("417", "Prior-year adjusted aggregate investment income", r["limit_inputs"]["prior_AAII"]),
            ("E", "Capital reduction", f["capital_reduction"]),
            ("G", "Investment reduction", f["passive_reduction"]),
            ("422 / H", "Larger reduction", max(f["capital_reduction"], f["passive_reduction"])),
            ("426", "Reduced limit", f["available_limit"]),
            ("515", "Limit assigned to other companies", 0),
            ("428", "Limit after assignments", f["available_limit"]),
            ("Base", "Least of 400, 405, 410 and 428", f["small_base"]),
            ("*430", "Federal small business deduction at 19%", f["small_business_deduction"]),
            ("Page 5", "Income eligible for general reduction", f["general_base"]),
            ("638", "General reduction at 13%", f["general_reduction"]),
            ("440", "Current aggregate investment income", 0),
        ]
    )
    P(
        "Prior taxable capital of $"
        + money(r["limit_inputs"]["taxable_capital"])
        + " falls below the $10 million threshold. All business income is earned in Ontario. The prior loss reduces taxable income but does not reduce line 400."
    )
    P(
        "No passive income, foreign income, refundable Part I tax or partnership allocation arises from the operating facts. Both prior refundable balances were zero under the case history."
    )
    page("T2   /   pages 7 to 9", "Part I tax and settlement", "Simulation")
    A(
        [
            ("550", "Base federal tax at 38%", f["basic_tax"]),
            ("608", "Less federal abatement at 10%", f["abatement"]),
            ("430", "Less small business deduction", f["small_business_deduction"]),
            ("638", "Less general reduction", f["general_reduction"]),
            ("*N / 700", "Part I tax", f["tax"]),
            ("710", "Part III.1 tax from Schedule 55", dv["part_iii_1"]),
            ("712", "Part IV tax on dividends received", 0),
            ("750", "Provincial jurisdiction", "ON"),
            ("760", "Ontario tax from S5 line 255", ont),
            ("*770", "Combined tax including Part III.1", tax),
            ("784", "Dividend refund from page 7 amount JJ", dv["refund"]),
            ("840", "Instalments paid", t["instalments"]),
            ("890", "Total credits including dividend refund", t["instalments"]),
            ("*A less B", "Balance owing after dividend review", pay),
        ]
    )
    H("Authorization is outstanding")
    P(
        "896  Confirm the prior-year small business deduction and taxable income before claiming an extended balance due date. Confirm fee-preparer status for 920 and 925."
    )
    P(
        "950, 951, 954 to 959 and 990  Obtain officer name, position, signature, date, telephone, contact and language. No certification has been made.",
        True,
    )
    P(
        "The unnumbered balance field is total tax less credits. The dividend history and refundable accounts follow Schedule 141."
    )
    page("Schedule 1   /   E (25)", "Net income for income tax purposes", "T2 field 201")
    A(
        [
            ("A", "Adjusted after-tax income from GIFI 9999", ni),
            ("101", "Current tax expense from GIFI 9990", tax),
            ("102", "Deferred tax", 0),
            ("104", "Book amortization from GIFI 8670", inc["depreciation_addback"]),
            ("107", "Recapture from Schedule 8", inc["recapture"]),
            ("121", "Disallowed half of client meals", inc["meals_addback"]),
            ("128", "Municipal fines", inc["fines_addback"]),
            ("*500", "Total additions", adds),
            ("B", "Amount A plus line 500", ni + adds),
            ("403", "CCA from Schedule 8 column 21", claimed),
            ("404", "Terminal loss from Schedule 8", inc["terminal_loss"]),
            ("510", "Total deductions", claimed),
            ("*C", "Net income for tax to T2 line 300", net),
        ]
    )
    H("Why the tax entry does not change taxable profit")
    P(
        "Adjusted earnings plus the revised provision restore pretax book income of $"
        + money(pre)
        + ". The original provision is not added again. Only the book amortization, disallowed meals and fines then increase this amount before tax depreciation."
    )
    P(
        "Client meals are ordinary business meals without an exception. Bylaw fines are excluded under section 67.6. The remaining costs are assumed to be reasonable operating expenses. Instalments are payments against tax and cash dividends are equity distributions."
    )
    P(
        "Whole-dollar cross-check     "
        + w(ni)
        + "  +  "
        + w(adds)
        + "  -  "
        + w(claimed)
        + "  =  "
        + w(net)
    )
    page("Schedule 4   /   E (25)", "Corporation loss continuity and application", "T2 field 204")
    H("Part 1   /   non-capital losses")
    A(
        [
            ("1N", "Unused losses at the previous year-end", inc["prior_losses"]),
            ("100", "Expired", inc["expired_unused"]),
            ("102", "Opening amount", inc["prior_losses"]),
            ("110", "Current-year loss", inc["new_loss"]),
            ("1P", "Available before application", inc["prior_losses"]),
            ("130", "Applied to T2 line 331", loss),
            ("135", "Applied against Part IV", 0),
            ("1Q", "Total applications and reductions", loss),
            ("1R", "Before carryback", inc["carryforward"]),
            ("1S", "Requested carrybacks", 0),
            ("*180", "Closing balance", inc["carryforward"]),
        ]
    )
    H("Part 6   /   origin analysis")
    T(
        ["Year", "Opening", "Applied", "Closing"],
        [(inc["loss_origin"], money(inc["prior_losses"]), money(loss), money(inc["carryforward"]))],
        [105, 145, 145, 145],
        right=[1, 2, 3],
    )
    P(
        "The origin table reconciles the opening vintage to the Part 6 ending amount. The maximum election exhausts the available balance. No capital, farm or limited partnership loss is supplied."
    )
    P(
        "Obtain the assessment and prior Schedule 4 to verify loss availability, classification and any control restrictions. The simulation relies on the assumed loss history.",
        True,
    )
    page("Schedule 8   /   E (26)", "Capital cost allowance", "2025 and later   /   T2 field 208")
    rows = []
    for code, label, key in [
        ("2 / 201", "Opening UCC", "opening"),
        ("3 / 203", "Acquisitions", "additions"),
        ("4 / 225", "Earlier AIIP", "zero"),
        ("5 / 226", "Qualifying RIIP", "additions"),
        ("6 to 8", "Other adjustments", "zero"),
        ("9 / 207", "Disposition credit", "disposition_credit"),
        ("10", "UCC before claim", "base"),
        ("11 to 13", "Prior incentive and offsets", "zero"),
        ("14", "Net RIIP additions", "additions"),
        ("15", "Earlier incentive adjustment", "zero"),
        ("16", "RIIP base uplift", "extra_first_year_base"),
        ("17 / 224", "Half-year reduction", "zero"),
        ("18 / 212", "Class rate", "rate"),
        ("19 / 213", "Recapture", "recapture"),
        ("20 / 215", "Terminal loss", "terminal_loss"),
        ("Work", "Maximum available", "maximum"),
        ("*21 / 217", "Claim to S1 line 403", "claimed"),
        ("*22 / 220", "Closing UCC", "closing"),
    ]:

        def val(a, key=key):
            if key == "rate":
                return f"{a['rate']:.0%}"
            if key == "base":
                return money(a["opening"] + a["additions"] - a["disposition_credit"])
            return money(a.get(key, 0))

        rows.append([code, label, val(cca["8"]), val(cca["50"])])
    T(
        ["Col / field", "1 / 200   /   Class", "8   Furniture", "50   Computers"],
        rows,
        [82, 208, 125, 125],
        right=[2, 3],
    )
    P(
        "The new chairs were purchased at arm’s length and ready for use in 2025. The reaccelerated incentive increases the calculation base by half the qualifying net cost. It does not increase closing UCC. The computers are an opening pool only."
    )
    P(
        "Total CCA   $"
        + money(claimed)
        + "     /     Total closing UCC   $"
        + money(sum(a["closing"] for a in cca.values()))
    )
    page(
        "Schedule 500   /   E (23)",
        "Ontario corporation tax calculation",
        "Worksheet   /   retain in file",
    )
    A(
        [
            ("1A", "Taxable income allocated to Ontario", ti),
            ("1B", "Basic rate", f"{o['general_rate']:.1%}"),
            ("*1C", "Basic Ontario tax to S5 line 270", o["basic_tax"]),
            ("2A", "Federal line 400", net),
            ("2B", "Federal line 405", ti),
            ("2C", "Federal line 410", f["initial_limit"]),
            ("2D", "Federal line 415", 0),
            ("2F / 2G", "Capital reduction for the current regime", o["capital_reduction"]),
            ("2H", "Assigned limit", 0),
            ("2I", "Provincial business limit", o["available_limit"]),
            ("2J", "Least of 2A, 2B and 2I", o["small_base"]),
            ("2K", "Ontario domestic factor", "100%"),
            ("2L", "Eligible amount allocated to Ontario", o["small_base"]),
            ("2M", "Ontario taxable income", ti),
            ("2N", "Lower of 2L and 2M", o["small_base"]),
            ("*2O", "Ontario deduction at 8.3% to S5 line 402", o["small_business_deduction"]),
            ("3A", "Adjusted small business income", min(ti, o["small_base"])),
        ]
    )
    P(
        "Ontario follows the capital reduction but does not apply the federal passive-income reduction. The 2025 small business rate is 3.2%. All operations are in Ontario."
    )
    P(
        "This worksheet supports the provincial reconciliation. The Ontario calculation includes no manufacturing credit or other special tax."
    )
    page("Schedule 5   /   E (25)", "Tax calculation supplementary", "Ontario   /   Part 2")
    P(
        "One Ontario permanent establishment. Part 1 is omitted. No separate provincial credits, rebates or additional taxes are identified. The Part 2 bridge below follows the specific Ontario transfer instructions for the small business deduction."
    )
    A(
        [
            ("270", "Ontario basic tax from Schedule 500 amount 1C", o["basic_tax"]),
            ("402", "Ontario deduction from Schedule 500 amount 2O", o["small_business_deduction"]),
            ("*5A", "Ontario tax after small business deduction", ont),
            ("5B", "Additional Ontario amounts", 0),
            ("5C", "Gross Ontario tax", ont),
            ("5D", "Other non-refundable credits", 0),
            ("5E / 5F", "Tax before further credits", ont),
            ("5G", "Ontario corporation income tax payable", ont),
            ("5H", "Additional taxes", 0),
            ("5I", "Before refundable credits", ont),
            ("5J", "Refundable credits", 0),
            ("290", "Net Ontario tax", ont),
            ("*255", "All jurisdictions to T2 line 760", ont),
        ]
    )
    H("Attachment decision")
    P(
        "The general Schedule 5 tests concern multiple establishments, provincial credits or rebates and other taxes. None is separately identified. Schedule 500 expressly directs amount 2O to line 402. Retain this bridge with the simulation and confirm electronic attachment treatment in certified software."
    )
    P(
        "Basic tax and the deduction are shown separately. Only their net is transferred to the T2. Do not add line 270 a second time."
    )
    page("Schedule 50   /   E (19)", "Shareholder information", "T2 field 173")
    P(
        "Both Canadian-resident individuals hold at least 10% of the single voting common class. No preferred shares were issued. No personal account numbers are used."
    )
    T(
        ["100   /   Individual", "300   /   SIN", "400   /   Common", "500   /   Preferred"],
        [(x[0] + " (individual)", "Missing", f"{x[5]:.0%}", "N/A") for x in d["owners"]],
        [202, 100, 124, 114],
        right=[2, 3],
    )
    H("Ownership and cash distribution support")
    T(
        ["Holder", "Shares", "Paid capital", "Cash paid"],
        [(x[0], x[3], money(x[6]), money(div * D(str(x[5])))) for x in d["owners"]]
        + [("*Total", corp["Shares outstanding"], money(stock), money(div))],
        [185, 85, 135, 135],
        right=[1, 2, 3],
    )
    P(
        "The pro rata cash split follows the common share ownership. It is not an eligible dividend designation. No shareholder identification number is supplied. Fields 200 and 350 do not apply to the individuals."
    )
    H("Records to request")
    P(
        "The fictional resolution of 15 December 2025 authorized payment that day. Both individuals received non-eligible taxable dividends. T5 slips are outside this simulation.",
        True,
    )
    page("Working papers   /   AJ-01", "Adjusted income statement", "Unposted entry   /   CAD")
    H("Current tax adjustment")
    debit, credit = (
        ("Income tax payable", "Current tax expense")
        if delta <= 0
        else ("Current tax expense", "Income tax payable")
    )
    T(
        ["Account", "Debit", "Credit"],
        [(debit, money(abs(delta)), "-"), (credit, "-", money(abs(delta)))],
        [260, 140, 140],
        right=[1, 2],
    )
    P(
        "Only the existing current tax estimate changes. The simulation carries the entry into the adjusted statements. The original books remain unchanged."
    )

    def comparison(rows):
        T(
            ["Account", "Original", "Change", "Adjusted"],
            [(k, money(v), money(a - v) if a != v else "-", money(a)) for k, v, a in rows],
            [207, 116, 101, 116],
            h=18,
            right=[1, 2, 3],
        )

    comparison(
        [(k, v, v) for k, v in list(s.items())[:10]]
        + [
            ("*Expenses before tax", d["expenses"], d["expenses"]),
            ("*Income before tax", pre, pre),
            ("Current tax expense", t["book_provision"], tax),
            ("*Net income", pre - t["book_provision"], ni),
        ]
    )
    P(
        "Current-tax-only basis. No deferred tax, dividend refund or excessive designation tax is booked. Any later determination of those amounts requires a fresh provision review."
    )
    page("Working papers   /   AJ-01", "Adjusted balance sheet and equity", "31 December 2025")
    comparison(
        [
            (k, b[k], b[k])
            for k in [
                "Cash",
                "Accounts receivable",
                "Capital assets at cost",
                "Accumulated depreciation",
            ]
        ]
        + [
            ("*Assets", total, total),
            ("Accounts payable", d["ap"], d["ap"]),
            ("Accrued liabilities", d["acc"], d["acc"]),
            ("Bank loan", d["loan"], d["loan"]),
            ("Current tax payable", t["book_payable"], pay),
            ("*Liabilities", debt - delta, debt),
            ("Share capital", stock, stock),
            ("Retained earnings", b["Retained earnings"], re),
            ("*Equity", stock + b["Retained earnings"], stock + re),
            ("*Liabilities and equity", total, debt + stock + re),
        ]
    )
    H("Retained earnings continuity")
    A(
        [
            ("Opening", "Prior closing balance", eq["Opening retained earnings"]),
            ("Add", "Adjusted income", ni),
            ("Less", "Distributions", -div),
            ("*Closing", "Carried to GIFI 3600 and 3849", re),
        ]
    )
    P(
        "The reduction in tax payable increases retained earnings by the same amount. Cash and total assets are unchanged."
    )
    for number, title, items, notes in [
        (
            "100",
            "Balance sheet information",
            d["g100"],
            "The bank facility is due on demand. Accruals exclude trade accounts. The dividend was declared and paid on 15 December 2025. The original statements combine payroll and sales tax accruals.",
        ),
        (
            "125",
            "Income statement information",
            d["g125"],
            "Payroll includes benefits. The other expense line combines $"
            + money(s["Fines"])
            + " in fines and $"
            + money(s["Other operating expenses"])
            + " in mixed costs. Only fines are added back in full. Obtain detailed accounts before refining bundled classifications.",
        ),
    ]:
        page(
            "Schedule " + number + "   /   E (" + ("20" if number == "100" else "23") + ")",
            title,
            "GIFI   /   whole dollars",
        )
        T(
            ["GIFI", "Financial statement item", "Adjusted CAD", "Reported CAD"],
            [
                (
                    "*" + k if k in ("2599", "3640", "3849", "9999", "9970", "9368") else k,
                    label,
                    money(v),
                    w(v),
                )
                for k, label, v in items
            ],
            [62, 228, 125, 125],
            h=18,
            right=[2, 3],
        )
        P(notes, True)
    page("Schedule 141   /   E (23)", "GIFI additional information", "Fictional engagement facts")
    P(
        "The majority shareholder prepared all internal accounts and this simulated return. The preparer has no professional designation. No external practitioner, audit, review, compilation or assurance report was involved."
    )
    T(
        ["Fields", "Matter", "Case response"],
        [
            ("111", "Primary preparer identifiable", "Yes"),
            ("095 / 097", "Professional designation / connected shareholder", "No / Yes"),
            ("303 / 304", "Accounting and bookkeeping services", "Both selected"),
            ("300–302, 305", "Assurance, compilation or other involvement", "None"),
            ("099", "Assurance reservation", "Not applicable"),
            ("101", "Separate financial statement notes prepared", "No"),
            ("104 / 105", "Subsequent events / asset revaluation", "No / No"),
            ("106 / 107", "Contingencies / office lease commitments", "No / Yes"),
            ("108", "Joint ventures or partnership investments", "No"),
            ("200", "Impairment, reversals or fair value changes", "No"),
            ("210 to 236", "Amounts by category", "Not applicable"),
            ("250", "Non-trade financial instrument derecognition", "No"),
            ("255 / 260", "Hedge accounting applied / discontinued", "No / No"),
            ("265", "Opening equity restatement", "No"),
            ("310 to 314", "Different designated preparer", "Not applicable"),
        ],
        [90, 305, 145],
        h=22,
    )
    H("Accounting basis")
    P(
        "Internal accrual statements with current taxes only. The office lease continues in 2026. Notes in a training workbook are not separate financial statement notes. The bank operating facility is repayable on demand."
    )
    P(
        "These answers describe the fictional case only. No engagement, professional opinion or filing authority is represented.",
        True,
    )
    page("Schedule 3   /   E (25)", "Taxable dividends paid", "Part 3   /   T2 field 203")
    P(
        "The fictional board declared and paid a cash dividend on 15 December 2025, pro rata to the two resident individual holders. Neither recipient is a connected corporation. No eligible designation was made."
    )
    A(
        [
            ("450", "Taxable dividends to individuals", dv["paid"]),
            ("455", "Eligible portion", dv["eligible"]),
            ("460", "Taxable dividends qualifying for refund purposes", dv["paid"]),
            ("465", "Eligible taxable dividends", dv["eligible"]),
            ("*470", "Non-eligible taxable dividends", dv["noneligible"]),
            ("3A", "Eligible dividend refund ceiling", 0),
            ("3B", "Non-eligible ceiling at 38 1/3%", dv["ceiling"]),
        ]
    )
    H("Continuity and allocation")
    A(
        [(str(row[3]) + " shares", row[0], div * D(str(row[5]))) for row in d["owners"]]
        + [("*Total", "To S55 line 100 and GIFI 3700 magnitude", div)]
    )
    P(
        "No dividends were received. Parts 1 and 2 generate no Part IV tax. Part 4 is unnecessary because line 460 equals all dividends paid. No capital dividend or T2054 election is assumed."
    )
    P(
        "The ceiling is not a receivable. The refundable accounts determine how much, if anything, can be recovered."
    )
    page(
        "Schedule 55   /   E (19)", "Excess eligible dividend designations", "Part 1   /   T2 field 265"
    )
    A(
        [
            ("100", "Taxable dividends from S3 line 460", dv["paid"]),
            ("150", "Eligible dividends from S3 line 465", dv["eligible"]),
            ("160", "Non-negative ending GRIP", dv["grip"]),
            ("A", "Excess designation", 0),
            ("180", "Election under subsection 185.1(2)", 0),
            ("B", "Remaining excess", 0),
            ("*190", "Part III.1 at 20% to T2 line 710", dv["part_iii_1"]),
        ]
    )
    H("Schedule 53 E (22)    /    GRIP continuity worksheet")
    A(
        [
            ("100", "Previous year-end GRIP", d["hist"]["prior_grip"]),
            ("110", "Taxable income", ti),
            ("130", "Small business base", f["small_base"]),
            ("140", "Investment income component", 0),
            ("150", "General-rate income", ti - f["small_base"]),
            ("190", "General-rate addition at 72%", dv["grip"]),
            ("200–240", "Other additions", 0),
            ("300 / 310", "Previous eligible dividends and excess", 0),
            ("490", "GRIP before subsequent adjustments", dv["grip"]),
            ("560", "Future tax consequence adjustments", 0),
            ("*590", "Closing GRIP to S55 line 160", dv["grip"]),
        ],
        h=18,
    )
    P(
        "S55 applies because taxable dividends were paid. S53 is retained as support only. There were no eligible dividends and no change in GRIP, so T2 field 268 is No."
    )
    page("T2   /   page 7", "Refundable tax accounts", "Dividend refund calculation")
    P(
        "The fictional company earned only small-business-rate income in profitable years. Any prior loss was carried forward. No dividends received, portfolio tax, eligible distributions, transfers or historical refunds created a refundable balance."
    )
    A(
        [
            ("520", "Previous closing ERDTOH", d["hist"]["prior_erdtoh"]),
            ("535", "Previous closing NERDTOH", d["hist"]["prior_nerdtoh"]),
            ("570 / 575", "Prior dividend refunds", 0),
            ("525 / 540", "Transferred accounts", 0),
            ("530", "Closing ERDTOH", dv["erdtoh"]),
            ("545", "Closing NERDTOH", dv["nerdtoh"]),
            ("AA / BB", "Eligible ceiling and eligible account", 0),
            ("CC", "Eligible refund", 0),
            ("DD", "Non-eligible ceiling from S3 amount 3B", dv["ceiling"]),
            ("EE", "Non-eligible pool", dv["nerdtoh"]),
            ("FF", "Refund from NERDTOH", 0),
            ("GG", "Unused ceiling", dv["ceiling"]),
            ("HH", "Remaining ERDTOH", 0),
            ("II", "Additional refund from ERDTOH", 0),
            ("*JJ / 784", "Total dividend refund", dv["refund"]),
        ],
        h=19,
    )
    H("Settlement")
    A(
        [
            ("770", "Total taxes", tax),
            ("890", "Instalments plus refund credits", t["instalments"] + dv["refund"]),
            ("*Balance", "Simulated balance owing", pay),
        ]
    )
    P(
        "No distribution affects the calculation of active business income. No refundable balance exists to reduce the amount owing."
    )
    page("Reference register", "CRA forms and guidance", "Click a row to open the source")
    P(
        "The displayed fields use the CRA editions below. A revision year can differ from the taxation year. Schedule 8 E (26) expressly covers 2025 onward. Schedule 500 E (23) uses the applicable 2025 Ontario rate."
    )
    descriptions = [
        "T2 return, income, federal tax and settlement",
        "Adjustments from book to tax income",
        "Loss continuity and application",
        "Provincial tax bridge",
        "Incentive property, CCA and UCC",
        "Private corporation ownership",
        "Balance sheet and equity",
        "Income statement",
        "Preparer and notes checklist",
        "Ontario tax worksheet",
        "Dividend reporting and refund base",
        "General rate income pool",
        "Excess eligible designations",
        "Active income reporting triggers",
        "GIFI definitions and whole dollars",
        "T2 guide chapter 8, provincial tax",
    ]
    for (key, url), desc in zip(forms.items(), descriptions, strict=True):
        doc.box(36, doc.y - 21, 540, 20, "#EDF3F6")
        doc.line(42, doc.y - 14, url.split("/")[-1] if key.startswith("t2") else key, 9, teal, True)
        doc.line(228, doc.y - 14, desc, 9)
        doc.c.linkURL(url, (36, doc.y - 21, 576, doc.y), relative=0)
        doc.y -= 23
    P(
        "This is a static selection of relevant fields, not a CRA facsimile or certified software output. Line references are specific to these editions. Input source: "
        + str(d["source"])
        + "."
    )
    doc.save()
