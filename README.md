# Summetry

**A free, macro-enabled personal-finance workbook for Microsoft 365 on Windows.**

[![License: CC0 1.0](https://img.shields.io/badge/license-CC0%201.0-lightgrey.svg)](https://creativecommons.org/publicdomain/zero/1.0/)
[![Platform: Microsoft 365 for Windows](https://img.shields.io/badge/platform-Microsoft%20365%20for%20Windows-0078D4.svg)](#system-requirements-and-compatibility)

<!--
  OPTIONAL SCREENSHOT: this note is hidden on GitHub. To show a picture here,
  upload an image to the repository (for example docs/dashboard.png) and
  replace this whole note, from the opening marker to the closing one, with:
  ![The Summetry Dashboard](docs/dashboard.png)
-->

| Version | Author | License |
|---|---|---|
| 2026.001 (October 2026) | Russell Sullivan | Creative Commons Zero v1.0 Universal (CC0 1.0) — public domain |

### [Download the latest release](https://github.com/rsullivan-summetry/Summetry/releases/latest)

This repository is the only official download location — see [Verifying your download](#verifying-your-download).

> [!IMPORTANT]
> Excel blocks the macros in these files until you unblock and enable them. Follow [Getting started](#getting-started) below, and read `MACRO_GUIDE.txt` (included in the download) first.

**Contents:** [What it is](#what-it-is) · [Who it is for](#who-it-is-for) · [What sets it apart](#what-sets-it-apart) · [What is in the download](#what-is-in-the-download) · [System requirements](#system-requirements-and-compatibility) · [Getting started](#getting-started) · [Protecting your data](#protecting-your-data) · [Verifying your download](#verifying-your-download) · [Macros and security](#macros-and-security) · [Disclaimer](#disclaimer) · [Getting help](#getting-help) · [License](#license)

---

## What it is

Summetry is a single Excel workbook that tracks your whole financial picture using proper double-entry bookkeeping, with the bookkeeping handled for you behind the scenes. It is meant as a replacement for Quicken, Microsoft Money, or Tiller for everyday accounts, bills, budgeting, and debt payoff.

There is no account to create and no subscription, and the workbook never uploads anything: your data stays in one file, wherever you save it. (If you keep that file in a cloud-synced folder such as OneDrive, your sync service will copy it to the cloud like any other file.)

### Main features

- **Dashboard overview:** net worth, upcoming bills, account balances, a cash-flow forecast with overdraft and low-balance warnings, income-and-spending summaries, a credit-card debt view, and reminders.
- **Account Manager:** add, edit, close, and delete accounts of every type — checking, savings, credit cards, cash, investments, assets, and loans — including automatic loan amortization schedules and HELOC support.
- **Account Register:** enter charges, credits, and transfers; split one transaction across several categories. Transfers, loan payments (principal, interest, and escrow), and credit-card payments automatically post the matching entries so the books stay balanced.
- **Import Bank Records:** bring in OFX, QFX, or CSV files downloaded from your bank. Rows whose payee the workbook recognizes arrive with the payee and its usual category filled in, ready to post together.
- **Schedule and Pay Bills:** automate recurring bills, paychecks, transfers, and loan or card payments. Due items can post automatically when you open the file, and you can skip or change a single occurrence without affecting the rest.
- **Budgeting:** set monthly amounts by category and track actual spending against plan.
- **Debt Reduction:** choose a payoff strategy, have payments calculated and scheduled automatically, and track progress with a forecasted payoff date for each account.
- **Bank Reconciliation:** balance your register against your statements, and record any statement fees, interest, or credits as you finish.
- **Reports:** net worth over time, spending by category, debt progress, and more, plus an export of all transactions to CSV.
- **Automatic backups** each time you close the file (see [Protecting your data](#protecting-your-data)).

## Who it is for

Summetry is designed and tested for U.S. households, but its core features work in any single currency.

- The tax-form labels on categories, the Social Security payment schedule, and the tax-deadline reminder follow U.S. rules.
- Dates follow your Windows regional date format. Amounts have no hard-coded currency symbol (the Dashboard headline figures use your Windows currency symbol), so the core features should work in any single currency.
- Other regions are untested. Bank-file import reads amounts and dates written either way (`1,234.56` or `1.234,56`; month-day-year or day-month-year): the Import Bank Records sheet starts from your Windows settings, and you can set the file's Decimal Mark and Date Order on its mapping card.
- One currency per workbook; there is no currency conversion.

## What sets it apart

A few features worth knowing about if you're deciding whether to switch from Quicken, MS Money, Tiller, or a plain spreadsheet:

- **Hard to break by accident.** Your data lives in Excel Tables that the workbook manages for you; you work through forms and buttons rather than typing into raw rows, so it's hard to damage a formula by accident. (For Excel fans: the math is done by table formulas built on `LET`, `XLOOKUP` and `SUMIFS`, and the VBA handles the forms and the data updates.)
- **Loan and HELOC automation.** The Loan Wizard builds a full amortization schedule for fixed, adjustable-rate (ARM), interest-only, and HELOC loans, including balloon payments and the automatic switch from a HELOC's interest-only draw period to its principal-and-interest repayment period. Extra principal payments are supported on any scheduled payment. (For comparison, Quicken for Windows' own help notes that it does not support adjustable-rate loans or lines of credit.)
- **Debt payoff planning with the reasoning built in.** Choose Avalanche (highest interest rate first) or Snowball (smallest balance first); the sheet itself explains the trade-offs of each so you can decide with your own habits in mind, not just the math.
- **Tax-aware categories.** Every category can be tagged with a U.S. tax form and line, and a dedicated Tax-Related Transactions report totals everything by form and line for year-end — a head start on taxes, not a replacement for a tax professional.
- **Real double-entry bookkeeping without the manual work.** Transfers, credit-card payments, and loan payments (principal/interest/escrow) post their offsetting entries automatically, so your accounts stay in sync.
- **Importing that remembers your bank.** Save the column mapping the first time you import a CSV for an account, and it's applied automatically the next time (another account at the same bank starts from it). Rows already in your register are passed over, and rows that look like them are flagged for review, so you don't accidentally enter them twice. It remembers your payees too: once a payee has been used, the workbook recognizes it in the bank's description and fills in the category it was last given - in the import grid, where every recognized row can be posted with one click, and in the Account Register and Schedule & Pay Bills forms as you type the payee.
- **Undo for the last deleted transaction** (until you close the workbook) — a rare safety net in a spreadsheet-based tool.
- **Context-sensitive help throughout.** Every sheet has a **?** icon with detailed, sheet-specific instructions, and the Help & About sheet has a full Getting Started walkthrough.

### What it deliberately does not do

- Track investment positions, cost basis, or returns. An investment account can hold an approximate value, but there are no lots, shares, or price quotes — pair it with your brokerage's own tools for that side of your finances.
- Handle more than one currency in a workbook, or convert between currencies.
- Run on anything other than Microsoft 365 for Windows desktop (see [System requirements](#system-requirements-and-compatibility) below).

## What is in the download

Each release is a single ZIP containing:

| File | What it is |
|---|---|
| `Summetry.xlsm` | The workbook, empty and ready for your data. This is the file you will use day to day. |
| `Summetry_SampleData.xlsm` | The same workbook pre-loaded with entirely fictional accounts and transactions, so you can explore every feature before committing your own data. Do not enter real data here — when you are ready, start fresh in `Summetry.xlsm`. |
| `README.txt` | This overview, as plain text. |
| `MACRO_GUIDE.txt` | Step-by-step help for unblocking the files and enabling macros. **Read this first.** |
| `LICENSE.txt` | The full CC0 1.0 legal text. |
| `Summetry_VBA_Source.txt` | A plain-text listing of every line of VBA code in the workbook, so you can review exactly what the macros do without even opening Excel. |

All sample data is fictional. Any resemblance between the sample accounts, payees, or amounts and real persons or accounts is coincidental.

## System requirements and compatibility

| Platform | Supported | Notes |
|---|:---:|---|
| Microsoft 365 on Windows desktop | ✅ | The only supported platform. |
| Perpetual / one-time-purchase Excel versions (Excel 2024, 2021, 2019, 2016 and older) and Excel LTSC | ❌ | The workbook relies on clickable in-cell checkboxes, and a few functions, that are currently available only in Microsoft 365. In perpetual versions the checkboxes appear as TRUE/FALSE text and cannot be clicked, so the workbook will not work correctly. (Excel 2021 and older are also missing required functions.) |
| macOS | ❌ | Not currently supported; the automation code relies on Windows-only components and would need significant rework. |
| Excel for the Web and mobile/tablet apps | ❌ | These cannot run VBA macros, so the automation will not work. Use the full Windows desktop application. |

## Getting started

Because these are macro-enabled files (`.xlsm`) from the internet, Excel blocks their macros until you unblock and enable them. The one-time process:

1. **Download and save** the ZIP to a normal folder.
2. **Unblock** the ZIP before extracting: right-click the ZIP > **Properties** > check **Unblock** > **OK**. Then extract.
3. **Open** the workbook and click **Enable Content** (and **Enable Editing** if prompted).
4. On first open with no accounts yet, a Getting Started reminder appears on the Dashboard pointing you to the Getting Started section of the **Help & About** sheet (use the navigation bar at the top of any sheet to get there). It disappears once you add your first account.

If you skipped step 2 and extracted first, unblock each `.xlsm` individually the same way (right-click > **Properties** > **Unblock**). Full step-by-step instructions, including how to handle the red "SECURITY RISK ... source of this file is untrusted" bar, are in `MACRO_GUIDE.txt`.

### Tips

- **New to Summetry?** Open `Summetry_SampleData.xlsm` first and click around. Nothing you do there matters.
- Every sheet has a **?** icon near its title that opens a help panel for that sheet — start there for any "how do I" question.
- **Importing a full year or more of bank history for the first time?** A file with more than 250 new transactions is loaded 250 at a time, oldest first: post or skip the rows shown, then choose the file again to load the rest. Rows already in your register are passed over automatically.

### Upgrading from an earlier Summetry version

For future releases: open the new file, enable macros, and use the **Import from Previous Version** button in the Upgrading section of Help & About. Summetry reads a temporary copy of your old file, so the old file is never changed and may have the same name as the new one. Close the old file first if it is open in Excel.

## Protecting your data

- **Backups.** A backup copy is saved each time you close the workbook, to a "Backups" folder beside the workbook or to any folder you choose in Settings. If you close with unsaved changes, Summetry first asks whether to save them; if you choose not to, the backup still holds that session and its name ends in `_unsaved`. By default every backup is kept; set a retention number in Settings if you'd rather keep only the most recent ones (saved and unsaved backups are counted separately). Opening the workbook refreshes it (a few Dashboard dates, the reminders, and any AutoPay entries that have come due), so the save question normally appears at every close, even if you only looked around. That is expected.
- **OneDrive.** If your workbook is in a OneDrive-synced folder, backups go to the "Backups" folder beside it as usual, and OneDrive syncs them too (each one is about the size of your workbook). If that folder can't be found on your PC (a synced SharePoint library, for example), backups go to `Summetry\Backups` in your local AppData folder instead, and the first one tells you where. You can choose a different backup folder in Settings at any time; an external drive is a good choice.
- **Password.** Your file holds your financial history. To require a password to open it, use **File > Info > Protect Workbook > Encrypt with Password**. The macros keep working. Keep the password somewhere safe: if it is lost, the file cannot be opened by anyone, including you.
- **Account numbers.** Account Manager has an Account Number field. The last four digits are enough to tell your accounts apart; there is no need to enter full account numbers.

## Verifying your download

*Optional but recommended.*

Because Summetry is public domain, copies may appear elsewhere. The only official download is at [github.com/rsullivan-summetry/Summetry](https://github.com/rsullivan-summetry/Summetry), where the SHA-256 checksum of the ZIP and of each `.xlsm` is published with each release. To check a file on Windows, open Command Prompt and run:

```cmd
certutil -hashfile Summetry.xlsm SHA256
```

or, in PowerShell:

```powershell
Get-FileHash Summetry.xlsm -Algorithm SHA256
```

> [!CAUTION]
> If the value printed does not match the published one, do not use the file — download a fresh copy from the official location.

## Macros and security

This workbook contains VBA code that exists only to automate the spreadsheet's own functions, and you can read every line of it.

- The macros never connect to the internet.
- The only files they create are:
  - a backup copy each time you close the workbook (on by default; older backups beyond your retention setting are deleted), in the folder you choose in Settings, beside the workbook, or (for a workbook in an online library with no folder on your PC) in `Summetry\Backups` in your local AppData folder,
  - the archive copy made by the optional year-end rollover,
  - a CSV export of your transactions, if you request one, and
  - while Import from Previous Version runs, a temporary copy of your old workbook in Windows' temporary folder, deleted when the import ends.

  They read only the files you choose: bank files you import, and your old workbook when you upgrade.
- They do not alter system files, install software, or run hidden code.
- All code is password-free. Press <kbd>Alt</kbd> + <kbd>F11</kbd> in Excel to read it, or review `Summetry_VBA_Source.txt` in the download to read everything without opening the workbook at all.

> [!WARNING]
> Keep the file saved as a macro-enabled workbook — `.xlsm`, or `.xlsb` (Excel Binary Workbook) if you prefer a smaller file. Saving it as `.xlsx` permanently removes all the code.

## Disclaimer

Provided as-is, without warranty of any kind. Summetry is a personal-finance tool, not professional financial, tax, or legal advice. The optional tax-form labels on categories are informational conveniences for the Tax-Related Transactions report only; verify anything tax-related against current IRS guidance.

## Getting help

This is a free community project with no official support, but bug reports and questions are welcome and read:

- **Report bugs/ask questions:** [open an issue](https://github.com/rsullivan-summetry/Summetry/issues) on this repository.
- **General Excel questions:** [r/excel](https://www.reddit.com/r/excel/) or the [MrExcel forum](https://www.mrexcel.com/board/).

When reporting a problem, please include your Summetry version (shown on the Help & About sheet), what you did, what you expected, and what happened instead. **Please don't attach your real workbook** — it contains your financial data.

## License

Dedicated to the public domain under [Creative Commons Zero v1.0 Universal (CC0 1.0)](https://creativecommons.org/publicdomain/zero/1.0/). You may use, modify, and share it freely, for any purpose, with no attribution required. The full legal text is in `LICENSE.txt`.
