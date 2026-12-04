<div align="center">

# Creditors Ledger

**Know exactly what you owe each supplier, even when Tally can't tell you.**

A small Windows app that sits beside Tally (or any accounting system) and rebuilds a clean,
bill-by-bill creditors position: who you owe, for which invoices, and how old each one is.

![Version](https://img.shields.io/badge/version-1.0.0-2563eb)
![Platform](https://img.shields.io/badge/Windows-10%20%7C%2011-0b1a33)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776ab)
![Licence](https://img.shields.io/badge/licence-MIT-22c55e)

![Overview](docs/screenshots/overview.png)

</div>

---

## The problem it solves

If you keep creditors in Tally you've probably seen this:

- **Old years were never closed**, so opening balances don't match the real unpaid bills.
- **Payments not tied to a bill quietly turn into "advances"**, and the supplier looks overpaid
  while their invoices still look unpaid.

Creditors Ledger fixes both without touching your books. You pick a **cut-off date**, load the
invoices that were still unpaid on that day, then load every payment made after it. Each payment
waits in an **Unallocated** bucket until you say which invoices it settles. Nothing is guessed
behind your back.

## What you get

| | |
|---|---|
| **One-screen overview** | Every supplier with open bills, unallocated payments and net balance. Overpaid suppliers show in amber. |
| **Allocate in one click** | Pick a payment, apply the oldest-invoice-first (FIFO) suggestion, or split it by hand. Partial payments are fine, and *Undo* puts it back. |
| **Supplier statements** | Invoices and payments in date order with a running balance, ready to send or reconcile. |
| **Age analysis at any date** | 0–30, 31–60, 61–90, 91–180, 181–365 and over a year, as at today or any past month-end. Totals stay pinned at the bottom. |
| **Excel in, Excel out** | Reads Tally exports (`.xls` / `.xlsx`) and exports every screen to a formatted Excel file. |
| **Safe imports** | Re-importing the same file skips what's already there. Every skipped row is listed with its Excel row and reason, and a whole import can be undone from *History*. |
| **Your data stays on your PC** | One SQLite file in a `data` folder beside the app. No internet, no account, no cloud. |

<table>
<tr>
<td width="50%"><img src="docs/screenshots/allocate.png" alt="Allocate a payment with the FIFO suggestion"><br><sub><b>Allocate:</b> FIFO suggestion highlighted in green, oldest invoice first.</sub></td>
<td width="50%"><img src="docs/screenshots/statement.png" alt="Creditor statement"><br><sub><b>Statement:</b> running balance, unallocated payments flagged.</sub></td>
</tr>
<tr>
<td colspan="2"><img src="docs/screenshots/ageing.png" alt="Age analysis"><br><sub><b>Age analysis:</b> as at any date, less payments not yet allocated.</sub></td>
</tr>
</table>

<sub>Screenshots use made-up demo suppliers.</sub>

## Get started

### Option 1: the ready-made app

1. Download **CreditorsLedger.exe** from the [latest release](../../releases/latest).
2. Put it in its own folder (for example `C:\Creditors Ledger`) and double-click it.

Your data is saved in a `data` folder next to the `.exe`. Copy the whole folder to move it to another PC.

### Option 2: run from source

You need [Python 3.10 or newer](https://www.python.org/downloads/) on Windows.

```bat
git clone https://github.com/Ordovicianwolf/creditors-ledger.git
cd creditors-ledger
run.bat
```

The first run sets everything up and creates demo Excel files in `samples\` so you can try it straight away.

## Three steps from Tally to a clean ledger

**1. Set the cut-off and load what was unpaid on that day**

In Tally: *Display › Statements of Accounts › Outstandings › Payables* (Bills Payable), export to Excel.
In the app: **Import** → enter the cut-off date → **1a. Import outstanding invoices**.

> No bill-wise detail because the company was split by year? Use **1b. Import opening balances**
> with *Group Summary › Sundry Creditors* instead. A tick-list lets you choose which sub-groups are
> real suppliers, and Tally's *List of Accounts* XML sorts every ledger into its proper group.

**2. Load the payments made after the cut-off**

In Tally: *Display › Account Books › Payment Register*, export to Excel.
In the app: **2. Import payments**. Anything on or before the cut-off, and any duplicate, is skipped and listed.

New purchase bills after the cut-off? Export the Purchases register and use button 1a again. A pop-up
asks what each voucher type is (bill, debit note, cash, skip) and remembers your answer.

**3. Allocate and report**

**Allocate** → pick a payment → **Apply FIFO suggestion**, or use *Auto-allocate all* on the Overview.
Then open **Statement** or **Age analysis** and **Export to Excel**.

## Not on Tally?

Manager.io, QuickBooks, Sage, Oracle or your own spreadsheet all work:

- **Templates** on the Import page saves three ready-to-fill Excel files (bills, opening balances,
  payments), each with an example sheet.
- Or import your system's own export. If the app doesn't know a column, it asks you to match it once
  and remembers the layout.

The full how-to, including every Tally export and the column-matching rules, is in the
**[user guide](docs/USER_GUIDE.md)**.

## For developers

```
core/      reusable parts: theme, data folder, SQLite migrations, Excel import/export, widgets
ledger/    this app's rules (store.py, no UI) and screens (pages.py)
config/    column_map.json: the header names each field accepts
samples/   demo data generator (fake suppliers only)
tests/     python -m pytest tests
```

Built with [CustomTkinter](https://github.com/TomSchimansky/CustomTkinter), pandas and openpyxl.
`build_exe.bat` makes the single-file `.exe` with PyInstaller.

## Licence

[MIT](LICENSE). Free to use, change and share. Made in Tanzania by [Adam Kamulika](https://github.com/Ordovicianwolf).
