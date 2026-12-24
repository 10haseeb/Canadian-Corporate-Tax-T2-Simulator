"""Refresh the three client-facing files from a single local workbook."""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import os
import re
import subprocess
import tempfile
from zipfile import ZIP_DEFLATED, ZipFile

import pymupdf
import report
import t2
import tax
from openpyxl import load_workbook
from PIL import Image, ImageChops
from tax import require

HOME = Path(__file__).resolve().parents[1]
EXCEL = "Tax Report.xlsx"
PNG = "Dashboard.png"
PDF = "Simulated T2.pdf"


def recalculate(folder):
    # Use a private Excel process for native chart rendering and cached formula results.
    script = r"""
$ErrorActionPreference='Stop'
$excel=New-Object -ComObject Excel.Application
try {
 $excel.Visible=$false
 $excel.DisplayAlerts=$false
 $excel.AutomationSecurity=3
 $device=(Get-ItemProperty 'HKCU:/Software/Microsoft/Windows NT/CurrentVersion/Devices' -ErrorAction SilentlyContinue).'Microsoft Print to PDF'

 $book=$excel.Workbooks.Open((Join-Path $env:REPORT_DIR 'work.xlsx'),0,$false)
 try {  if($device){$excel.ActivePrinter='Microsoft Print to PDF on '+$device.Split(',')[-1]} } catch { Write-Verbose "Using default printer" }
 $excel.CalculateFullRebuild()
 $book.Save()
 $book.ExportAsFixedFormat(0,(Join-Path $env:REPORT_DIR 'proof.pdf'))
} finally {
 if($book){$book.Close($false)}
 $excel.Quit()
}
"""
    proc = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
        env=dict(os.environ, REPORT_DIR=str(folder)),
        capture_output=True,
        text=True,
        timeout=120,
        check=False,
    )
    require(
        proc.returncode == 0,
        "Excel could not recalculate the report. Check your Excel installation and PDF printer. "
        + proc.stderr[:300],
    )


def finish(folder):
    clean_excel(folder / "work.xlsx", folder / EXCEL)
    preview(folder)


def clean_excel(original, final):
    # Strip workbook metadata created by desktop Excel.
    with ZipFile(original) as z, ZipFile(final, "w", ZIP_DEFLATED) as out:
        for k in z.namelist():
            if "printerSettings" in k:
                continue
            raw = z.read(k)
            if k.endswith(".rels"):
                raw = re.sub(rb"<Relationship [^>]*printerSettings[^>]*/>", b"", raw)
            if k.startswith("xl/worksheets/") and k.endswith(".xml"):
                raw = re.sub(rb'(<pageSetup [^>]*?) r:id="[^"]+"', rb"\1", raw)
            if k == "xl/workbook.xml":
                raw = re.sub(rb"<mc:AlternateContent>.*?absPath.*?</mc:AlternateContent>", b"", raw)
            if k == "docProps/core.xml":
                raw = re.sub(rb"<cp:lastModifiedBy>.*?</cp:lastModifiedBy>", b"", raw)
            out.writestr(k, raw)


def preview(folder):
    with pymupdf.open(folder / "proof.pdf") as doc:
        require(
            len(doc) == 4 and all("###" not in p.get_text() for p in doc), "Check Excel print layout."
        )
        pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(2.8, 2.8))
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        im = im.crop((0, 0, im.width, int(im.height * 0.94)))
        im = im.crop(ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox())
        im.save(folder / PNG)


def verify(d, folder):
    wb = load_workbook(folder / EXCEL)
    values = load_workbook(folder / EXCEL, data_only=True)
    require(
        wb.sheetnames == report.names,
        "Unexpected report layout.",
    )
    for ws in wb:
        for row in ws:
            for c in row:
                if c.data_type == "f":
                    cached = values[ws.title][c.coordinate]
                    require(
                        cached.data_type != "e" and cached.value is not None,
                        f"Formula error in {ws.title} {c.coordinate}",
                    )

    def matches(i, cell, expected):
        value = values.worksheets[i][cell].value
        require(tax.cash(str(value)) == tax.cash(expected), f"Unexpected amount in {report.names[i]} {cell}")

    inc, t = d["inc"], d["t"]
    obligations = {
        "A5": d["pre"], "B5": d["net"], "C5": d["ti"], "A8": d["tax"],
        "B8": t["instalments"], "C8": d["pay"], "A11": d["f"]["tax"],
        "B11": d["o"]["tax"], "C11": d["tax"]/d["pre"] if d["pre"] else 0,
    }
    for cell, amount in obligations.items():
        matches(0, cell, amount)
    paper = {
        "E6": d["pre"], "D7": inc["depreciation_addback"], "D8": inc["meals_addback"],
        "D9": inc["fines_addback"], "D10": -inc["claimed_cca"], "E11": d["net"],
        "E13": d["net"], "D14": -inc["losses_used"], "E15": d["ti"],
        "E17": inc["active_business_income"], "E18": d["ti"],
        "E22": d["f"]["basic_tax"], "D23": -d["f"]["abatement"],
        "D24": -d["f"]["small_business_deduction"], "E26": d["f"]["tax"],
        "E28": d["o"]["basic_tax"], "D29": -d["o"]["small_business_deduction"],
        "E30": d["o"]["tax"], "E31": d["tax"], "D32": -t["instalments"],
        "E33": d["pay"], "E35": t["book_provision"], "E36": d["tax"],
        "E37": d["delta"], "D39": abs(d["delta"]), "E40": abs(d["delta"]),
    }
    for cell, amount in paper.items():
        matches(1, cell, amount)
    for jurisdiction in ("f", "o"):
        matches(1, "E19", d[jurisdiction]["available_limit"])
        matches(1, "E20", d[jurisdiction]["small_base"])
    for row, key in enumerate(("8", "50"), 6):
        fields = ("opening", "additions", "disposition_credit", "extra_first_year_base",
                  "rate", "maximum", "claimed", "closing")
        for col, field in zip("BCDEFGHI", fields):
            matches(2, col + str(row), d["cca"][key][field])
    matches(2, "H8", inc["claimed_cca"])
    taxes = []
    for row, (cca, loss) in enumerate([("max", "max"), ("max", 0), (0, "max"), (0, 0)], 6):
        case = tax.calculate(d["data"], loss, {k: cca for k in d["cca"]})
        inc = case["income"]
        t = case["settlement"]
        taxes.append(t["total_tax"])
        results = [
            inc["claimed_cca"],
            inc["losses_used"],
            inc["taxable_income"],
            t["total_tax"],
            t["owing"] - t["refund"],
            sum(x["closing"] for x in case["CCA"].values()),
            inc["carryforward"],
        ]
        for col, v in zip("BCDEFGH", results):
            matches(3, col + str(row), v)
    savings = [taxes[3]-taxes[1], taxes[1]-taxes[0], taxes[3]-taxes[0]]
    for i, amount in enumerate(savings):
        matches(3, "H" + str(12+i), amount)
        matches(0, "ABC"[i] + "15", amount)
    with pymupdf.open(folder / PDF) as doc:
        require(len(doc) == 19 and all(t2.MARK in p.get_text() for p in doc), "Check PDF pages.")
        for k in ["tax", "net", "ti", "pay"]:
            require(t2.money(d[k]) in doc[0].get_text(), "PDF reconciliation failed for " + k)
        inc = d["inc"]
        for page, label, amount in [
            (4, "Book amortization from GIFI 8670", inc["depreciation_addback"]),
            (4, "Disallowed half of client meals", inc["meals_addback"]),
            (4, "Municipal fines", inc["fines_addback"]),
            (4, "CCA from Schedule 8 column 21", inc["claimed_cca"]),
            (5, "Applied to T2 line 331", inc["losses_used"]),
            (10, "Consulting revenue", d["s"]["Consulting revenue"]),
        ]:
            require(label + "\n" + t2.money(amount) + "\n" in doc[page].get_text(),
                    "Check PDF amount for " + label)
        for pool in d["cca"].values():
            require(t2.money(pool["claimed"]) in doc[6].get_text(), "Check Schedule 8.")
    with Image.open(folder / PNG) as im:
        require(im.width > im.height and im.width >= 1800, "Dashboard rendering failed.")


def refresh(home=HOME):
    d = t2.build(home / "Inputs.xlsx")
    destination = home / "reports"
    destination.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=home) as work:
        work = Path(work)
        report.report(d, work / "work.xlsx")
        t2.render(d, work / PDF)
        recalculate(work)
        finish(work)
        verify(d, work)
        # Leave the prior set intact if an output is open in Excel or the PDF reader.
        outputs = (EXCEL, PDF, PNG)
        for f in outputs:
            if (destination / f).exists():
                with (destination / f).open("r+b"):
                    pass
        for f in outputs:
            (work / f).replace(destination / f)
    print(f"{d['r']['company']} | Tax {d['tax']:,.2f} | Owing {d['pay']:,.2f}")
    print("All checks passed. See the reports folder.")


if __name__ == "__main__":
    try:
        refresh()
    except PermissionError:
        sys.exit("Close Inputs.xlsx and all reports, then run again.")
    except (
        OSError,
        ValueError,
        KeyError,
        TypeError,
        AttributeError,
        subprocess.TimeoutExpired,
    ) as error:
        sys.exit(f"Cannot refresh reports. {error}")

