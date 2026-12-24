"""Calendar 2025 Ontario CCPC calculations and input checks."""

import json
from datetime import date, datetime
from decimal import ROUND_HALF_UP, InvalidOperation
from decimal import Decimal as D
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
RULES = json.loads((ROOT / "rules_2025.json").read_text(), parse_float=D)
YEAR = RULES["year"]
ZERO = D(0)


def require(ok, message):
    if not ok:
        raise ValueError(message)


def cash(value):
    return D(value).quantize(D("0.01"), rounding=ROUND_HALF_UP)


def amount(value):
    try:
        n = D(str(value))
    except InvalidOperation as exc:
        raise ValueError("Non-numeric amount") from exc
    require(n.is_finite() and n == cash(n), f"Invalid currency amount {value}")
    return n


def read_inputs(path):
    """Read literals only. Derived figures are recomputed, never taken from Excel's cache."""
    wb = load_workbook(path, data_only=False)
    names = ["Corporate Information", "Financial Statements", "Fixed Assets", "Tax Information"]
    require(wb.sheetnames == names, "Restore the four input tabs in their original order.")
    co, fs, fa, tx = wb.worksheets

    def value(sheet, addr):
        c = sheet[addr]
        require(
            c.data_type not in ("e", "f") and c.value is not None,
            f"Enter a value in {sheet.title} {addr}",
        )
        return c.value

    def n(sheet, addr):
        v = amount(value(sheet, addr))
        require(v >= 0, f"Negative amount at {sheet.title} {addr}")
        return v

    def pairs(sheet, start, end):
        return {value(sheet, f"A{i}"): value(sheet, f"B{i}") for i in range(start, end + 1)}

    corp = pairs(co, 6, 9)
    corp.update({value(co, f"C{i}"): value(co, f"D{i}") for i in range(6, 10)})
    shares = [n(co, "C12"), n(co, "C13")]
    require(
        all(x > 0 and x == int(x) for x in shares) and shares[0] > shares[1],
        "First shareholder must hold a majority of whole shares.",
    )
    require(
        int(corp["Full-time employees"]) == corp["Full-time employees"]
        and corp["Full-time employees"] >= 0,
        "Check the employee count.",
    )
    corp["Shares outstanding"] = sum(shares)
    owners = []
    for j, count in enumerate(shares, 12):
        fraction = count / sum(shares)
        owners.append(
            [
                value(co, f"A{j}"),
                value(co, f"B{j}"),
                "Voting common",
                int(count),
                fraction,
                fraction,
                n(co, f"D{j}"),
            ]
        )
    require(len({row[0] for row in owners}) == 2, "Enter two different shareholders.")
    require(
        len(corp["Legal name"]) <= 36 and len(corp["Business activity"]) <= 30,
        "Use short labels for the company and activity.",
    )
    tax = pairs(tx, 6, 9)
    # Fixed scope. Reject values pasted back into retired input fields.
    for col, start in (("B", 10), ("E", 9)):
        for row in range(start, 16):
            require(tx[f"{col}{row}"].value is None, "Use the current Tax Information template.")
    tax.update({
        "Associated corporations": "None", "Prior-year AAII": 0,
        "Business limit assigned out": 0, "Business limit received": 0,
        "Foreign tax credits": 0, "Other tax adjustments": 0,
    })
    require(n(tx, "B6") == int(n(tx, "B6")), "Loss year must be a whole year.")
    div = n(tx, "E6")
    hist = dict(prior_grip=0, prior_erdtoh=0, prior_nerdtoh=0, previous_eligible_paid=0,
                prior_eligible_refund=0, prior_other_refund=0, dividends_received=0)
    hist.update(
        classification=value(tx, "E8"),
        declared_and_paid=value(tx, "E7").date().isoformat(),
        eligible_paid=0,
        capital_paid=0,
        investment_income=0,
    )
    lots = []
    for r in range(6, 9):
        cost, added, sales, dep, charge = [n(fa, f"{col}{r}") for col in "EFGHI"]
        require(
            sales == 0 and cost + added > 0 and dep <= cost and dep + charge <= cost + added,
            f"Check asset cost and depreciation on row {r}. Sales are unsupported.",
        )
        lots.append(
            [
                r,
                value(fa, f"A{r}"),
                value(fa, f"B{r}"),
                value(fa, f"C{r}"),
                value(fa, f"D{r}"),
                cost,
                added,
                0,
                sales,
                dep,
                charge,
            ]
        )
    pools = [
        [value(fa, f"B{r}"), value(fa, f"A{r}"), value(fa, f"D{r}"), n(fa, f"C{r}"), ""]
        for r in (11, 12)
    ]
    require(
        [x[0] for x in pools] == [8, 50] and [x[2] for x in lots] == [8, 50, 8],
        "Keep the supplied asset classes and row order.",
    )

    def total(index):
        return sum(row[index] for row in lots)

    sales = n(fs, "B6")
    require(
        all(fs[f"B{r}"].data_type == "f" for r in (12, 16, 17, 19)),
        "Restore the calculated income cells.",
    )
    require(
        all(fs[f"F{r}"].data_type == "f" for r in (8, 9, 10, 14, 15, 16, 17, 18, 19, 20)),
        "Restore the calculated balance sheet cells.",
    )
    costs = [total(10) if r == 12 else n(fs, f"B{r}") for r in range(7, 16)]
    pretax = sales - sum(costs)
    provision = n(fs, "B18")
    net = pretax - provision
    income = [[value(fs, f"A{r}"), v] for r, v in enumerate([sales] + costs, 6)]
    income.extend(
        [
            ["Total expenses before tax", sum(costs)],
            ["Income before tax", pretax],
            ["Current income tax expense", provision],
            ["Net income", net],
        ]
    )
    opening = n(fs, "E17")
    eq = [["Opening retained earnings", opening], ["Net income", net], ["Dividends paid", div]]
    bs = []
    for r in (6, 7, 8, 9, 11, 12, 13, 14, 16, 17):
        label = value(fs, f"D{r}")
        if r == 8:
            a, b = total(5), total(5) + total(6)
            label = "Capital assets at cost"
        elif r == 9:
            a, b = -total(9), -total(9) - total(10)
            label = "Accumulated depreciation"
        elif r == 14:
            a, b = n(fs, "E14"), provision - n(tx, "B8")
        elif r == 16:
            a = b = sum(row[6] for row in owners)
        elif r == 17:
            a, b = opening, opening + net - div
        else:
            a, b = n(fs, f"E{r}"), n(fs, f"F{r}")
        bs.append([label, a, b])
    for j, col in [(1, "E"), (2, "F")]:
        difference = sum(x[j] for x in bs[:4]) - sum(x[j] for x in bs[4:])
        require(
            difference == 0,
            f"Financial Statements {col}20 is off by {difference:,.2f}. Update both sides of the transaction.",
        )
    wb.close()
    return {
        "Corporation": list(corp.items()),
        "Income statement": income,
        "Balance sheet": bs,
        "Equity movement": eq,
        "Asset register": lots,
        "CCA pools": pools,
        "Shareholders": owners,
        "Tax inputs": list(tax.items()),
        "history": hist,
    }


def claim(request, maximum):
    value = maximum if request == "max" else amount(request)
    require(0 <= value <= maximum, f"Claim must be between 0 and {maximum}")
    return value


def pool(key, opening, lots, requested="max"):
    rule = RULES["cca"][key]
    rate = rule["rate"]
    require(opening <= sum(amount(r[5]) for r in lots), "Opening UCC exceeds opening cost")
    require(opening >= 0 and lots, "Missing assets or negative opening UCC")
    additions = proceeds = cost_left = ZERO
    for row in lots:
        require(
            all(isinstance(x, datetime) for x in row[3:5]),
            "Missing or invalid acquisition or service date",
        )
        acquired, ready = row[3].date(), row[4].date()
        cost, add, sold, received = map(amount, row[5:9])
        require(
            acquired <= ready <= date(YEAR, 12, 31)
            and (acquired.year == YEAR) == bool(add)
            and (ready.year == YEAR) == bool(add)
            and min(cost, add, sold, received) >= 0
            and not (add and cost)
            and sold <= cost
            and received <= sold
            and (sold or not received),
            f"Check dates, cost or disposition for {row[0]}. Gains and same-year sales unsupported.",
        )
        additions += add
        proceeds += min(sold, received)
        cost_left += cost + add - sold
    require(
        not additions or "riip_extra_base" in rule,
        "New assets in this class require separate first-year review",
    )
    balance = opening + additions - proceeds
    recapture = max(ZERO, -balance)
    terminal = max(ZERO, balance) if not cost_left else ZERO
    base = max(ZERO, balance - terminal)
    bonus = max(ZERO, additions - proceeds) * rule.get("riip_extra_base", ZERO)
    maximum = min(base, cash((base + bonus) * rate))
    used = claim(requested, maximum)
    return {
        "opening": opening,
        "additions": additions,
        "disposition_credit": proceeds,
        "rate": rate,
        "extra_first_year_base": bonus,
        "recapture": recapture,
        "terminal_loss": terminal,
        "maximum": maximum,
        "claimed": used,
        "closing": base - used,
    }


def reduction(limit, value, bounds):
    if not bounds:
        return ZERO
    low, high = bounds
    return cash(limit * min(D(1), max(ZERO, (value - low) / (high - low))))


def jurisdiction(region, capital, passive, abi, taxable):
    rule = RULES[region]
    limit = D(rule["limit"])
    size = reduction(limit, capital, RULES["capital_range"])
    investment = reduction(limit, passive, rule["aaii_range"])
    available = limit - max(size, investment)
    small = min(abi, taxable, available)
    general = taxable - small
    if region == "federal":
        basic = taxable * rule["basic"]
        abatement = taxable * rule["abatement"]
        sbd = small * rule["sbd"]
        grr = general * rule["general_reduction"]
        low = rule["basic"] - rule["abatement"] - rule["sbd"]
        high = rule["basic"] - rule["abatement"] - rule["general_reduction"]
    else:
        low, high = rule["small"], rule["general"]
        basic, abatement, grr = taxable * high, ZERO, ZERO
        sbd = small * (high - low)
    return {
        "initial_limit": limit,
        "capital_reduction": size,
        "passive_reduction": investment,
        "available_limit": available,
        "small_base": small,
        "general_base": general,
        "small_rate": low,
        "general_rate": high,
        "basic_tax": cash(basic),
        "abatement": cash(abatement),
        "small_business_deduction": cash(sbd),
        "general_reduction": cash(grr),
        "tax": cash(basic - abatement - sbd - grr),
    }


def dividend_review(data, taxable, small):
    """Non-eligible distribution with an explicitly zero-pool history only."""
    history = data["history"]
    require(history["declared_and_paid"] == "2025-12-15", "Review dividend date")
    require(
        history["classification"] == "non-eligible taxable"
        and all(
            history[k] == 0
            for k in (
                "prior_grip",
                "prior_erdtoh",
                "prior_nerdtoh",
                "previous_eligible_paid",
                "prior_eligible_refund",
                "prior_other_refund",
                "eligible_paid",
                "capital_paid",
                "investment_income",
                "dividends_received",
            )
        ),
        "Unsupported dividend history. Reassess S3, S53, S55 and page 7.",
    )
    paid = amount({r[0]: r[1] for r in data["Equity movement"]}["Dividends paid"])
    require(paid > 0, "Case requires positive taxable dividends")
    require(
        sum(D(str(r[5])) for r in data["Shareholders"]) == 1
        and all(
            r[1] == "Canada"
            and r[2] == "Voting common"
            and r[4] == r[5]
            and D(str(r[5])) * {x[0]: x[1] for x in data["Corporation"]}["Shares outstanding"] == r[3]
            and r[5] >= 0.1
            for r in data["Shareholders"]
        ),
        "Review shareholder data",
    )
    cap = cash(paid * RULES["dividend_numerator"] / RULES["dividend_denominator"])
    grip = cash(max(ZERO, taxable - small) * RULES["grip_factor"])
    refund = min(cap, D(history["prior_nerdtoh"]) + D(history["prior_erdtoh"]))
    part3 = cash(max(ZERO, history["eligible_paid"] - grip) * RULES["excess_rate"])
    require(refund == part3 == 0, "Unsupported dividend tax result")
    return {
        "paid": paid,
        "noneligible": paid,
        "eligible": ZERO,
        "grip": grip,
        "erdtoh": ZERO,
        "nerdtoh": ZERO,
        "ceiling": cap,
        "refund": refund,
        "part_iii_1": part3,
    }


def calculate(data, loss="max", choices=None):
    choices = choices or {}

    def fields(name):
        return {r[0]: r[1] for r in data[name]}

    info = fields("Corporation")
    t = fields("Tax inputs")
    i = fields("Income statement")
    bs = {r[0]: r[1:3] for r in data["Balance sheet"]}
    require(
        all(isinstance(info[key], datetime) for key in ("Year start", "Year end")),
        "Invalid reporting dates",
    )
    require(
        info["Year start"].date() == date(YEAR, 1, 1)
        and info["Year end"].date() == date(YEAR, 12, 31)
        and info["Province"] == "Ontario"
        and info["CCPC throughout year"] == "Yes"
        and info["Active business only"] == "Yes"
        and t["Associated corporations"] == "None"
        and all(
            t[k] == 0
            for k in ("Business limit assigned out", "Business limit received", "Foreign tax credits")
        ),
        "Outside standalone Ontario CCPC scope",
    )
    expenses = [
        "Salaries and benefits",
        "Rent",
        "Office expenses",
        "Professional fees",
        "Meals and entertainment",
        "Accounting depreciation",
        "Fines",
        "Interest",
        "Other operating expenses",
    ]
    require(
        set(i)
        == set(
            expenses
            + [
                "Consulting revenue",
                "Total expenses before tax",
                "Income before tax",
                "Current income tax expense",
                "Net income",
            ]
        ),
        "Unexpected account list",
    )
    require(
        all(amount(i[key]) >= 0 for key in expenses + ["Consulting revenue"]),
        "Negative revenue or expense",
    )
    require(
        amount(fields("Equity movement")["Net income"]) == amount(i["Net income"]),
        "Income and equity disagree",
    )
    pretax = amount(i["Consulting revenue"]) - sum(amount(i[k]) for k in expenses)
    provision = amount(i["Current income tax expense"])
    for name, expected in [("Income before tax", pretax), ("Net income", pretax - provision)]:
        require(i[name] is None or amount(i[name]) == expected, "Stale book total " + name)
    lots = data["Asset register"]
    pools = {}
    for k, desc, rate, opening, note in data["CCA pools"]:
        key = str(k)
        require(
            key in RULES["cca"] and D(str(rate)) == RULES["cca"][key]["rate"],
            "Unsupported class or rate mismatch " + key,
        )
        pools[key] = pool(key, amount(opening), [r for r in lots if r[2] == k], choices.get(key, "max"))
    require(set(choices) <= set(pools) == {str(r[2]) for r in lots}, "Unknown or missing pool")
    dep = amount(i["Accounting depreciation"])
    require(sum(amount(r[10]) for r in lots) == dep, "Book depreciation mismatch")
    require(
        tuple(map(amount, bs["Capital assets at cost"]))
        == (
            sum(amount(r[5]) for r in lots),
            sum(amount(r[5]) + amount(r[6]) - amount(r[7]) for r in lots),
        ),
        "Asset cost mismatch",
    )

    def total(field):
        return sum(p[field] for p in pools.values())

    meals = cash(amount(i["Meals and entertainment"]) * RULES["meal_disallowed"])
    fines = amount(i["Fines"])
    other = amount(t["Other tax adjustments"])
    before = pretax + dep + meals + fines + other + total("recapture") - total("terminal_loss")
    require(other == 0, "Other tax adjustments require classification")
    net = before - total("claimed")
    abi = max(ZERO, net)
    available = amount(t["Non-capital losses available"])
    age = YEAR - int(t["Loss origin year"])
    require(not available or 0 < age <= RULES["loss_years"], "Invalid or expired loss year")
    used = claim(loss, min(available, abi))
    require(not available or int(t["Loss origin year"]) >= 2006, "Older loss vintage requires review")
    expired = ZERO
    taxable = abi - used
    capital, passive, paid = map(
        amount, [t["Prior-year taxable capital"], t["Prior-year AAII"], t["Income tax instalments"]]
    )
    require(min(capital, passive, paid, available, dep, meals, fines) >= 0, "Negative input")
    federal, ontario = [jurisdiction(r, capital, passive, abi, taxable) for r in ("federal", "ontario")]
    tax = federal["tax"] + ontario["tax"]
    opening, book_due = map(amount, bs["Income tax payable"])
    require(opening == 0 and book_due == provision - paid, "Check opening payable or instalments")

    def effective(base):
        return cash(100 * tax / base) if base > 0 else "N/A"

    dividend = dividend_review(data, taxable, federal["small_base"])
    return {
        "dividends": dividend,
        "company": info["Legal name"],
        "year": YEAR,
        "CCA": pools,
        "income": {
            "book_pretax": pretax,
            "depreciation_addback": dep,
            "meals_addback": meals,
            "fines_addback": fines,
            "other_signed": other,
            "recapture": total("recapture"),
            "terminal_loss": total("terminal_loss"),
            "before_cca": before,
            "maximum_cca": total("maximum"),
            "claimed_cca": total("claimed"),
            "net_for_tax": net,
            "active_business_income": abi,
            "loss_origin": t["Loss origin year"],
            "prior_losses": available,
            "losses_used": used,
            "expired_unused": expired,
            "new_loss": max(ZERO, -net),
            "carryforward": available - used - expired + max(ZERO, -net),
            "taxable_income": taxable,
        },
        "limit_inputs": {"taxable_capital": capital, "prior_AAII": passive},
        "federal": federal,
        "ontario": ontario,
        "settlement": {
            "total_tax": tax,
            "percent_of_pretax": effective(pretax),
            "percent_of_taxable": effective(taxable),
            "instalments": paid,
            "owing": max(ZERO, tax - paid),
            "refund": max(ZERO, paid - tax),
            "book_provision": provision,
            "expense_change": tax - provision,
            "book_payable": book_due,
            "revised_net_income": pretax - tax,
        },
    }
