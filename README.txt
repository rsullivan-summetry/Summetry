================================================================================
Summetry - User Readme & Overview
================================================================================
A free, macro-enabled personal-finance workbook for Microsoft 365 on Windows.

  Version: 2026.001 (November 2026)
  Author:  Russell Sullivan
  License: Creative Commons Zero v1.0 Universal (CC0 1.0) - public domain
  Home:    https://github.com/rsullivan-summetry/Summetry
           (the only official download location - see VERIFYING YOUR DOWNLOAD)


WHAT IT IS
--------------------------------------------------------------------------------
Summetry is a single Excel workbook that tracks your whole financial picture
using proper double-entry bookkeeping, with the bookkeeping handled for you
behind the scenes. It is meant as a replacement for Quicken, Microsoft Money, or
Tiller for everyday accounts, bills, budgeting, and debt payoff.

There is no account to create and no subscription, and the workbook never
uploads anything: your data stays in one file, wherever you save it. (If you
keep that file in a cloud-synced folder such as OneDrive, your sync service
will copy it to the cloud like any other file.)

Main features:
  - Dashboard overview: net worth, upcoming bills, account balances, a cash-flow
    forecast with overdraft warnings and the lowest projected balance,
    income-and-spending summaries, a credit card debt view, and reminders.
  - Account Manager: add, edit, close, and delete accounts of every type -
    checking, savings, credit cards, cash, investments, real assets and loans -
    including automatic loan amortization schedules and HELOC support.
  - Account Register: enter charges, credits, and transfers; split one
    transaction across several categories. Transfers, loan payments (principal,
    interest, and escrow), and credit card payments automatically post the
    matching entries so the books stay balanced.
  - Import Bank Records: bring in OFX, QFX, or CSV files downloaded from your
    bank. Rows whose payee the workbook recognizes arrive with the payee and
    its usual category filled in, ready to post together.
  - Schedule & Pay Bills: automate recurring bills, paychecks, transfers, and
    loan or card payments. Due items can post automatically when you open the
    file, and you can skip or change a single occurrence without affecting the
    rest.
  - Budgeting: set monthly amounts by category and track actual spending
    against plan.
  - Debt Reduction: choose a payoff strategy, have payments calculated and
    scheduled automatically, and track progress with a forecasted payoff date
    for each account.
  - Bank Reconciliation: balance your register against your statements, and
    record any statement fees, interest, or credits as you finish.
  - Reports: net worth over time, spending by category, debt progress, and
    more, plus an export of all transactions to CSV.
  - Automatic backups each time you close the file (see PROTECTING YOUR DATA).


WHO IT IS FOR
--------------------------------------------------------------------------------
Summetry is designed and tested for U.S. households, but its core features
work in any single currency.

  - The tax-form labels on categories, the Social Security payment schedule,
    and the tax-deadline reminder follow U.S. rules.
  - Dates follow your Windows regional date format. Amounts have no hard-coded
    currency symbol (the Dashboard headline figures use your Windows currency
    symbol), so the core features should work in any single currency.
  - Other regions are untested. Bank-file import reads amounts and dates
    written either way (1,234.56 or 1.234,56; month-day-year or day-month-year):
    the Import Bank Records sheet starts from your Windows settings, and you can
    set the file's Decimal Mark and Date Order on its mapping card.
  - One currency per workbook; there is no currency conversion.


IN DEPTH: WHAT SETS IT APART
--------------------------------------------------------------------------------
A few features worth knowing about if you're deciding whether to switch from
Quicken, Microsoft Money, Tiller, or a plain spreadsheet:

  - Hard to break by accident. Your data lives in Excel Tables that the
    workbook manages for you; you work through forms and buttons rather than
    typing into raw rows, so it's hard to damage a formula by accident. (For
    Excel fans: the math is done by table formulas built on LET, XLOOKUP and
    SUMIFS, and the VBA handles the forms and the data updates.)
  - Loan and HELOC automation. The Loan Wizard builds a full amortization
    schedule for fixed, adjustable-rate (ARM), interest-only, and HELOC loans,
    including balloon payments and the automatic switch from a HELOC's
    interest-only draw period to its principal-and-interest repayment period.
    Extra principal payments are supported on any scheduled payment. (For
    comparison, Quicken for Windows' own help notes that it does not support
    adjustable-rate loans or lines of credit.)
  - Debt payoff planning with the reasoning built in. Choose Avalanche (highest
    interest rate first) or Snowball (smallest balance first); the sheet itself
    explains the trade-offs of each so you can decide with your own habits in
    mind, not just the math.
  - Tax-aware categories. Every category can be tagged with a U.S. tax form and
    line, and a dedicated Tax-Related Transactions report totals everything by
    form and line for year-end: a head start on taxes, not a replacement for
    a tax professional.
  - Real double-entry bookkeeping without the manual work. Transfers,
    credit card payments, and loan payments (principal/interest/escrow) post
    their offsetting entries automatically, so your accounts stay in sync.
  - Importing that remembers your bank. Save the column mapping the first time
    you import a CSV for an account, and it's applied automatically the next
    time (another account at the same bank starts from it). Rows already in
    your register are passed over, and rows that look like them are flagged
    for review, so you don't accidentally enter them twice. It remembers your
    payees too: once a payee has been used, the workbook recognizes it in the
    bank's description and fills in the category it was last given: in the
    import grid, where every recognized row can be posted with one click, and
    in the Account Register and Schedule & Pay Bills forms as you type the
    payee.
  - Undo for the last deleted transaction (until you close the workbook): a
    rare safety net in a spreadsheet-based tool.
  - Context-sensitive help throughout. Every sheet has a "?" icon with detailed,
    sheet-specific instructions, and the Help & About sheet has a full Getting
    Started walkthrough.

What it deliberately does not do:
  - Track investment positions, cost basis, or returns. An investment account
    can hold an approximate value, but there are no lots, shares, or price
    quotes; pair it with your brokerage's own tools for that side of your
    finances.
  - Handle more than one currency in a workbook, or convert between currencies.
  - Run on anything other than Microsoft 365 for Windows desktop (see SYSTEM
    REQUIREMENTS below).


WHAT IS IN THE DOWNLOAD
--------------------------------------------------------------------------------
  Summetry.xlsm               The workbook, empty and ready for your data.
                              This is the file you will use day to day.
  Summetry_SampleData.xlsm    The same workbook pre-loaded with entirely
                              fictional accounts and transactions, so you can
                              explore every feature before committing your own
                              data. Do not enter real data here; when you are
                              ready, start fresh in Summetry.xlsm.
  README.txt                  This file.
  MACRO_GUIDE.txt             Step-by-step help for unblocking the files and
                              enabling macros. Read this first.
  LICENSE.txt                 The full CC0 1.0 legal text.
  Summetry_VBA_Source.txt     A plain-text listing of every line of VBA code in
                              the workbook, so you can review exactly what the
                              macros do without even opening Excel.

All sample data is fictional. Any resemblance between the sample accounts,
payees, or amounts and real persons or accounts is coincidental.


SYSTEM REQUIREMENTS AND COMPATIBILITY
--------------------------------------------------------------------------------
Supported:
  - Microsoft 365 on Windows desktop only.
  - Best on a screen at least 1080 pixels tall. In a window too short to show
    a sheet's input form together with its list, the form will scroll with
    the list instead of staying in place; double-clicking a list row scrolls
    back to the input form.
  - Automatic Calculation: Summetry requires Excel's Automatic calculation mode
    (Formulas > Calculation Options). Because Excel applies this setting across
    all open workbooks, Summetry automatically enables it while open. If Excel
    was set to another mode when you opened Summetry, that mode is restored when
    Summetry is closed.

Not supported:
  - Perpetual / one-time-purchase Excel versions (Excel 2024, 2021, 2019, 2016,
    and older) and Excel LTSC. The workbook relies on clickable in-cell
    checkboxes, and a few functions, that are currently available only in
    Microsoft 365. In perpetual versions the checkboxes appear as TRUE/FALSE
    text and cannot be clicked, so the workbook will not work correctly.
    (Excel 2021 and older are also missing required functions.)
  - macOS. Not currently supported; the automation code relies on Windows-only
    components and would need significant rework.
  - Excel for the Web and mobile/tablet apps. These cannot run VBA macros, so
    the automation will not work. Use the full Windows desktop application.


KNOWN LIMITS
--------------------------------------------------------------------------------
Some lists on the sheets have a fixed number of rows. The workbook keeps every
record; only what a sheet shows at one time is limited.

  - Account Register: when more than 500 entries match, the newest 499 are
    listed with a notification on the last row; change the Account Register
    Display Filters to show any earlier ones. Search results are limited by
    code to 5,000 total matches.
  - Schedule & Pay Bills: the first 100 scheduled transactions, by due date.
  - Bank Reconciliation: up to 1,000 unreconciled transactions, oldest first.
    An account with more says so when it is loaded; each Finish makes room for
    the next ones.
  - A split transaction: up to 8 lines.
  - Dashboard reminders: 10 (when there are more, the last line counts them).
  - Dashboard Credit Card Debt: 25 cards (when there are more, the last line
    counts them, and the total counts them all).
  - Import Bank Records: 250 rows per load (see Tips under GETTING STARTED).
  - Account Manager lists up to 100 accounts (when not every account fits, a
    line beside the Account Listing heading says so), Debt Reduction 100 debt
    accounts, and Categories and Budgeting 200 categories.
  - A CSV bank file whose amounts are all positive, with a separate column
    saying which rows are debits and which are credits, can't be read that
    way: every row comes in as the same type. Download the bank's OFX or QFX
    file instead, or a CSV with signed amounts or separate debit and credit
    columns.
  - The CSV export writes your text (payees, memos, check numbers and reference
    numbers) exactly as you entered it, with commas between columns and a period
    for decimals. Open it in Excel with Data > From Text/CSV, not by
    double-clicking it: a double-click lets Excel treat text that begins with =,
    +, - or @ as a formula, shorten long reference numbers, drop the leading
    zeros of check numbers and, on a computer that uses a decimal comma, misread
    the amounts. In the preview window, Excel still guesses each column's type;
    to keep every value exactly as exported, set Data Type Detection to "Do not
    detect data types" (every column then arrives as text, and the column
    headings arrive as the first row).
  - Social Security Monthly works out every payday from the one Date of Birth
    on Settings, so it fits one person's benefit; a second person's benefit,
    paid on a day set by a different birthday, can't use it.
  - Loan interest is worked out per payment period, not per day, so a late
    payment does not change how a payment splits between interest and
    principal.
  - For fields offering previously used values in a dropdown list that also
    accepts new input values (Payee/Payer, Memo, split Description and a few
    others): as you type, Excel lists any previously used entries that
    contain your typed letters, highlighting the first. Pressing the Enter or
    Tab key defaults to a saved input value. To keep exactly what you typed,
    press the Esc key once, then the Enter key.


GETTING STARTED (download and run first)
--------------------------------------------------------------------------------
Because these are macro-enabled files (.xlsm) from the internet, Excel blocks
their macros until you unblock and enable them. The one-time process:

  1. Download and SAVE the ZIP to a normal folder.
  2. UNBLOCK the ZIP before extracting: right-click the ZIP > Properties >
     check "Unblock" > OK. Then extract.
  3. OPEN the workbook and click "Enable Content" (and "Enable Editing" if
     prompted).
  4. On first open with no accounts yet, a Getting Started reminder appears on
     the Dashboard pointing you to the Getting Started section of the Help &
     About sheet (use the navigation bar at the top of any sheet to get there).
     It disappears once you add your first account.

If you skipped step 2 and extracted first, unblock each .xlsm individually the
same way (right-click > Properties > Unblock). Full step-by-step instructions,
including how to handle the red "SECURITY RISK ... source of this file is
untrusted" bar, are in MACRO_GUIDE.txt.

Tips:
  - New to Summetry? Open Summetry_SampleData.xlsm first and click around.
    Nothing you do there matters.
  - Every sheet has a "?" icon near its title that opens a help panel for that
    sheet; start there for any "how do I" question.
  - Importing a full year or more of bank history for the first time? A file
    with more than 250 new transactions is loaded 250 at a time, oldest first:
    post or skip the rows shown, then choose the file again to load the rest.
    Rows already in your register are passed over automatically.

Upgrading from an earlier Summetry version (for future releases): open the
new file, enable macros, and use the "Import from Previous Version" button in
the Upgrading section of Help & About. Summetry reads a temporary copy of your
old file, so the old file is never changed and may have the same name as the
new one. Close the old file first if it is open in Excel.


PROTECTING YOUR DATA
--------------------------------------------------------------------------------
  - Backups. A backup copy is saved each time you close the workbook, to a
    "Backups" folder beside the workbook or to any folder you choose in
    Settings. If you close with unsaved changes, Summetry first asks whether to
    save them: Yes saves them and makes the backup; No closes without saving and
    makes no backup. By default the newest 30 backups are kept and older ones
    are deleted; change the number in Settings (0 keeps every backup). Two
    workbooks with the same file name need separate backup folders: old backups
    are told apart by file name only, so in a shared folder each would count,
    and delete, the other's backups. Opening the workbook refreshes it (a few
    Dashboard dates, the reminders, and any AutoPay entries that have come due),
    so the save question normally appears at every close, even if you only
    looked around. That is expected.
  - OneDrive. If your workbook is in a OneDrive-synced folder, backups go to the
    "Backups" folder beside it as usual, and OneDrive syncs them too (each one
    is about the size of your workbook). If that folder can't be found on your
    PC (a synced SharePoint library, for example), backups go to
    Summetry\Backups in your local AppData folder instead, and the first one
    tells you where. You can choose a different backup folder in Settings at any
    time; an external drive is a good choice. A workbook kept in OneDrive with
    AutoSave on is saved by Excel itself, so that copy does not show the red
    "Macros are not running" line when it is opened with macros blocked (in a
    browser, on a phone, or on another PC before unblocking), and its figures may
    be out of date. Backups and rollover archive copies do show the line.
  - Password. You can protect your workbook with a password (File > Info >
    Protect Workbook > Encrypt with Password). The macros will work correctly,
    and backup files and the rollover archive files will keep the same
    password; Import from Previous Version (see "Help & About") asks for the
    old file's password when selecting it. If you forget it, the file can't be
    opened, so keep it somewhere safe.

    Don't add a password by using Review > Protect Sheet or Review > Protect
    Workbook: those passwords don't keep anyone out, and they stop the
    workbook's macros from working.
  - Account numbers. Account Manager has an Account Number field. The last four
    digits are enough to tell your accounts apart; there is no need to enter
    full account numbers.


VERIFYING YOUR DOWNLOAD (optional but recommended)
--------------------------------------------------------------------------------
Because Summetry is public domain, copies may appear elsewhere. The only
official download is at https://github.com/rsullivan-summetry/Summetry, where the
SHA-256 checksum of the ZIP and of each .xlsm is published with each release. To
check a file on Windows, open Command Prompt and run:

  certutil -hashfile Summetry.xlsm SHA256

or, in PowerShell:

  Get-FileHash Summetry.xlsm -Algorithm SHA256

If the value printed does not match the published one, do not use the file;
download a fresh copy from the official location.


MACROS AND SECURITY
--------------------------------------------------------------------------------
This workbook contains VBA code that exists only to automate the spreadsheet's
own functions, and you can read every line of it.

  - The macros never connect to the internet.
  - The only files they create are:
      - a backup copy each time you close the workbook (on by default; older
        backups beyond your retention setting are deleted), in the folder you
        choose in Settings, beside the workbook, or (for a workbook in an
        online library with no folder on your PC) in Summetry\Backups in your
        local AppData folder,
      - the archive copy made by the optional year-end rollover,
      - a CSV export of your transactions, if you request one, and
      - while Import from Previous Version runs, a temporary copy of your old
        workbook in Windows' temporary folder, deleted when the import ends.
    They read only the files you choose: bank files you import, and your old
    workbook when you upgrade.
  - They do not alter system files, install software, or run hidden code.
  - All code is password-free. Press Alt + F11 in Excel to read it, or review
    Summetry_VBA_Source.txt in this download to read everything without
    opening the workbook at all.

Keep the file saved as a macro-enabled workbook: .xlsm, or .xlsb (Excel Binary
Workbook) if you prefer a smaller file. Saving it as .xlsx permanently removes
all the code.


DISCLAIMER
--------------------------------------------------------------------------------
Provided as-is, without warranty of any kind. Summetry is a personal finance
tool, not professional financial, tax, or legal advice. The optional tax-form
labels on categories are informational conveniences for the Tax-Related
Transactions report only; verify anything tax-related against current IRS
guidance.


GETTING HELP
--------------------------------------------------------------------------------
This is a free community project with no official support, but bug reports and
questions are welcome and read:

  - Report bugs or ask questions: https://github.com/rsullivan-summetry/Summetry/issues
  - General Excel questions: reddit.com/r/excel or the MrExcel forum.

When reporting a problem, please include your Summetry version (shown on the
Help & About sheet), what you did, what you expected, and what happened
instead. Please don't attach your real workbook; it contains your financial
data.


LICENSE
--------------------------------------------------------------------------------
Dedicated to the public domain under Creative Commons Zero v1.0 Universal
(CC0 1.0). You may use, modify, and share it freely, for any purpose, with no
attribution required. The full legal text is in LICENSE.txt.
