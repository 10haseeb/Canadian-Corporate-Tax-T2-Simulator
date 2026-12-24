# Canadian Corporate Tax Calculator & T2 Simulator

An automated tool that converts corporate financial statements into tax calculations, professional Excel reports and a simulated Canadian T2 tax return.

Built using Python, Excel and OpenAI Codex.

## Executive Dashboard

![Executive Dashboard](reports/Dashboard.png)

## What It Does

- Calculates taxable income, CCA and corporate income tax.
- Calculates federal and Ontario tax using the small business deduction.
- Compares four tax planning scenarios to evaluate the impact of claiming or deferring CCA and non-capital loss deductions.
- Generates a simulated T2 return and professional tax working papers.

## Sample Results

| Description | Amount |
|---|---:|
| Accounting income | $360,000 |
| Taxable income | $353,133 |
| Federal tax | $31,781.97 |
| Ontario tax | $11,300.26 |
| Total corporate tax | $43,082.23 |
| Tax instalments | $40,000 |
| **Balance owing** | **$3,082.23** |
| **Potential current-year tax savings** | **$4,314.77** |

## Project Files

- [Financial Inputs](Inputs.xlsx)
- [Corporate Tax Report](reports/Tax%20Report.xlsx)
- [Simulated T2 Return](reports/Simulated%20T2.pdf)
- [Executive Dashboard](reports/Dashboard.png)
- [Python Code](src/)

## How It Works

1. Update the financial information in Excel.
2. Run the automated Python program.
3. Review the newly generated tax reports.

One-click execution is available through Run Report.cmd on a configured Windows PC.

## Scope

Designed for a fictional Ontario CCPC earning active business income in 2025. 

Educational purposes only. Not for actual tax filing.

**Haseeb Hussainy | CPA Candidate**

[Professional Portfolio](https://10haseeb.github.io/)
