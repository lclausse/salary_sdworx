# Salary Document Analyzer

## Overview

A Python tool that reads your **payslip PDFs**, whatever the payroll provider, merges
everything by **work month** (even if paid later or corrected by a supplementary
payslip) and shows one continuous salary history in a local web page.

Supported formats today:

| Provider | Document | Parser |
|----------|----------|--------|
| SD Worx  | "Décompte salarial" (French) | `parsers/sdworx.py` |
| Acerta (Doccle) | "Bon de paie" (French) | `parsers/acerta.py` |

Optionally it adds **per diems** and **mission expenses** from an Excel file.

## Features

- Auto-detects the provider of each PDF, so several employers can sit in the same folder.
- **Employers and their periods** are read from the name printed on the payslips: one
  card per employer and a coloured band on the chart.
- Months with several payslips (supplementary, corrections, two employers) are summed.
  Identical payslips (the same document downloaded twice) are counted once.
- **Merged categories**: the lines of the different formats are grouped under one
  name (see below), so the history stays continuous when the payroll provider changes.
- Three views: totals (gross / taxable / net), merged categories, raw payslip lines.
- Month-by-month bars (12 months / 24 months / all) and an average over any period or employer.

## Merged categories

The same Belgian payroll concept has different codes and wording in each format.
`categories.py` maps them to one name, for example:

| Merged name | SD Worx | Acerta |
|-------------|---------|--------|
| Salary (base, leave, public holidays) | 1010 travaillé, 1350 jour férié, 1420 RTT... | 100 prestations ordinaires, 2388 déduction congé... |
| Social security (ONSS 13.07%) | 2500 cotisation de sécurité sociale | 9000 ONSS travailleur |
| Withholding tax | 3500 précompte sur rémunérations | 9200 précompte barémique |
| Special social security contribution | 3650 | 9100 / 9102 |
| Meal vouchers (employee share) | 3970 contribution personnelle chèques-repas | 591 chèques-repas |
| Holiday pay | 1910, 1920, 23xx (simple / double pécule) | 238, 330, 334... |
| Bonuses | 1980 prime de fin d'année, 19A0 | 290 prime de fin d'année, 2167 |
| Benefits in kind (ATN) | 1621, 1622, 1629... | 2805, 2811-2813 |

The page lists the full mapping (accordion under the chart). Signs are the same in both
formats (earnings > 0, deductions < 0), so the categories add up to the net salary.
Lines that only repeat an amount (Acerta 700, 780, 7138) are not counted.
Unknown codes are matched by keywords in their description, otherwise they go to "Other".

**Net salary** = the printed net, minus carry-over lines that only move money between months
(Acerta "retenues diverses", SD Worx "salaire net négatif à récupérer"). Without this, a
reversed and re-issued payslip would show a net of 50 EUR instead of the real salary.

## Folder structure

```
salary_sdworx/
├── run.bat                 # double-click: installs missing libraries, opens the page
├── salary_analysis.py      # app (page + chart)
├── loader.py               # reads PDFs, merges months, employers, per diems
├── categories.py           # common names for the lines of the different formats
├── parsers/                # one file per payroll format
├── assets/style.css        # look of the page
├── organize_payslips.py    # rename + sort new PDFs into payslips/
├── archive/                # old files, duplicate PDFs (git-ignored)
├── payslips/               # your PDFs (git-ignored)
│   ├── sdworx/2025_11_sdworx_2025_12_25.pdf
│   └── acerta/2026_03_acerta_2026_03_25.pdf
└── perdiems.xlsx           # optional, same layout as perdiems_template.xlsx (git-ignored)
```

Any sub-folder layout inside `payslips/` works. With several people, use
`payslips_<name>/` folders and the program asks which one to open.

## How to use

1. Put the payslip PDFs in `payslips/` (see below to get them).
2. Optional: add `perdiems.xlsx` next to `run.bat`.
3. Double-click **`run.bat`** (or `python salary_analysis.py`). The page opens at
   http://127.0.0.1:8050/. Close the console window to stop.

### Adding new documents

Drop the new PDFs anywhere (e.g. the Desktop), then:

```
python organize_payslips.py C:\Users\you\Desktop\new_pdfs          # dry run, shows the plan
python organize_payslips.py --apply C:\Users\you\Desktop\new_pdfs  # moves + renames
```

Files become `payslips/<provider>/YYYY_MM_<provider>[_supplementary]_<calc date>.pdf`
(`YYYY_MM` = work month, so the list is sorted chronologically). Files are moved, never
deleted. A PDF whose content is already there (even under another name) goes to
`archive/duplicates/`; unknown PDFs stay where they are and are listed. The old to new
names are logged in `payslips/rename_log.csv`.

### Getting the PDFs

- **SD Worx**: in your documents choose "Toutes les années" + "Fiche de paie", list view,
  export as **separate files in a compressed folder** (not one merged document).
- **Acerta**: download the "Bon de paie" PDFs from Doccle.

## Supporting another payroll format

1. Copy `parsers/acerta.py` to `parsers/<name>.py`.
2. Change `name`/`label`, `detect(text)` (how to recognise the PDF from page 1) and
   `parse(doc, path)` (return a `Payslip` with period, gross/taxable/net and the list
   of `Item(code, label, amount)`).
3. Add `from . import <name>` in `parsers/__init__.py`.
4. Add the new codes to `categories.py` (optional: keywords already catch most lines).

Nothing else changes: the loader, the organizer and the chart pick it up.

## Notes

- The old `salary_analysis.exe` was removed (it only knew SD Worx). Use `run.bat`.
- A month with two employers (job change) shows the sum of both; the employer bands
  use whole months, the exact entry date is shown when the payslip prints it (Acerta).
- Per diems use the month of the mission date; `perdiems.xlsx` needs the columns
  `Date`, `Perdiem total` and `Spent`.

## Feedback

If you encounter incorrect results or have suggestions for improvement, feel free to contact me.
