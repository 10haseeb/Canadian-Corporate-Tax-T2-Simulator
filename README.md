# Canadian Corporate Tax Calculator & T2 Simulator

**Maple Consulting Inc. · Ontario · December 31, 2025**  
Fictional sample in Canadian dollars. Educational use only. Not for filing.

This Python and Excel project follows a small consulting company from its financial statements to a simulated corporate tax return.

![Executive summary](reports/Dashboard.png)

## Run the report

1. Open **Inputs.xlsx**. Edit only the blue cells. Keep the sheet names and row order.
2. Check that both balance checks on **Financial Statements** row 20 are zero. Save and close Excel and the PDF.
3. Double-click **Run Report.cmd**. Open **reports** after the checks pass.

For a practice transaction, increase consulting revenue (B6) and closing cash (F6) by $10,000 each. Tax should increase by $1,220. Reverse both changes and rerun to restore the sample.

## Read the results

**Tax Report.xlsx** opens on the executive summary. **Corporate Tax Calculation** reconciles book profit to taxable income and shows the federal and Ontario calculations, instalments and proposed journal entry. **CCA Schedule** explains tax depreciation. **Tax Planning** compares four combinations of CCA and prior losses. Current savings can reduce future deductions.

**Simulated T2.pdf** includes supporting schedules, adjusted statements and CRA references. **Dashboard.png** is the summary image. Each successful run replaces all three outputs. The journal entry is never posted to Inputs.xlsx.

## 2025 example

| Calculation | CAD |
|---|---:|
| Income before tax | 360,000.00 |
| Net income for tax purposes | 371,133.00 |
| Taxable income after $18,000 of losses | 353,133.00 |
| Federal Part I tax | 31,781.97 |
| Ontario income tax | 11,300.26 |
| Total tax | 43,082.23 |
| Less instalments | (40,000.00) |
| **Balance owing** | **3,082.23** |

Federal tax starts at 38% less a 10% abatement and a 19% small business deduction. The 13% general reduction does not apply to income qualifying for the small business rate. Ontario tax starts at 11.5% less an 8.3% deduction. Calculations retain precision until each jurisdiction’s net tax is rounded to cents.

See the [2025 T2](https://www.canada.ca/content/dam/cra-arc/formspubs/pbg/t2/t2-fill-25e.pdf), [CRA abatement guidance](https://www.canada.ca/en/revenue-agency/services/forms-publications/publications/t4012/t2-corporation-income-tax-guide-chapter-7-page-8-t2-return.html), [Schedule 500](https://www.canada.ca/content/dam/cra-arc/formspubs/pbg/t2sch500/t2sch500-23e.pdf) and [Ontario corporate income tax](https://www.ontario.ca/document/corporations-tax/corporate-income-tax).

## Limits

This example supports one standalone Ontario CCPC with active business income, two resident shareholders, internal accounts prepared by the majority owner and one fully usable prior loss. All four scenarios must qualify for the small business rate. The three asset lots are in classes 8 and 50. Only the new furniture qualifies for the first-year incentive.

The dividend is non-eligible and paid proportionately. Opening dividend tax pools, investment income, foreign credits and limit assignments are fixed at zero. The report excludes refunds, asset sales, associated companies, business limit reductions, general-rate cases and changes of control. Never use real taxpayer identifiers.

## Windows setup and tests

The launcher uses the configured Python environment on this PC. For another Windows PC, install desktop Excel with Microsoft Print to PDF and Python 3.12. Run the following in the project folder.

~~~powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
~~~

Run `python -B -m unittest discover -s tests -v` with the configured interpreter and original sample. Tests use temporary copies to change revenue, fines, meals, furniture purchases, instalments and prior losses.
