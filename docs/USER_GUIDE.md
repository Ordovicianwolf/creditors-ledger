# Creditors Ledger: user guide

A side-ledger next to Tally for managing what we owe suppliers.

**Why it exists.** In Tally the prior years were never closed, so opening balances are wrong, and
bill-wise payments that are not tied to an invoice silently become "advances". Here you rebuild the
position from the outstanding invoices at a cut-off date, and every payment after that date waits in
an **Unallocated** bucket until you tie it to invoices.

## Daily use

1. **Import** → enter the cut-off date → *Import outstanding invoices* (Tally: Outstandings › Payables / Bills Payable, exported to Excel).
2. **Import** → *Import payments* (Tally: Payment Register, exported to Excel). Payments on/before the cut-off and duplicates are skipped and listed with their Excel row.
3. **Allocate** → pick a payment → *Apply FIFO suggestion* (oldest invoice first) or select an invoice and allocate any amount (partial is fine). *Undo* puts the payment back in Unallocated. **Overview** has *Auto-allocate all (FIFO)*.
4. **Statement** and **Age analysis** → *Export to Excel*.

**No bill-wise detail at the cut-off?** (e.g. Tally company split by year that carried only lump
balances): *Opening balances (one per creditor)* takes Group Summary › Sundry Creditors exported to
Excel, period starting at the cut-off. Each creditor gets one "OB <date>" opening line (Cr) or an
advance in Unallocated (Dr); FIFO knocks the opening line off first. A creditor can't have both
bill-wise openings and a lump balance. A Group Summary in Detailed mode opens a pop-up: tick the
sub-groups that are real creditors (patients' deposits, salaries payable are off by default), untick
single parties; choices are remembered. Sub-groups Tally exported as one total (not expanded) are
listed and skipped: in Tally F12 → "Expand all levels in Detailed format" = Yes, then export again.

**New bills after the cut-off:** the same button takes a Tally voucher register (e.g. Purchases ledger
exported to Excel; `.xls` files from Tally are fine). A pop-up lists the voucher types in the file with
counts and totals, and you say what each is: **Bill**, **Debit note** (knocked off the bill with the same
number, or left in Unallocated if there is none), **Cash** (skipped; flagged "CHECK" if posted to a party
instead of cash/bank) or **Skip**, and which parties count. Choices are remembered for the next file.
Bill number = *Supplier Invoice No.* if exported, otherwise *Vch No.* Educational Tally hides most dates
("Educational"), so those rows are skipped until you use a licensed copy.

Re-importing the same file is safe: existing invoices/payments are skipped.

## Not on Tally? (Manager.io, QuickBooks, Oracle, Sage, own Excel)

Two ways in, both from the Import page:

1. **Templates** button saves three blank Excel files (bills, opening balances, payments).
   Paste your data into the first sheet ("Fill this") and import with the matching button.
   Each file also has an *Example* sheet and a *How to fill* sheet; those are never imported.
2. **Your system's own export.** If the app doesn't recognise the headers, a *Match the columns*
   pop-up asks which column is the supplier, invoice number, date and amount, showing the first
   value under each. The answer is added to `config/column_map.json`, so the next file laid out
   the same way imports straight in. Common Manager.io / QuickBooks headers (Reference, Issue date,
   Balance due, Open balance, Num, Vendor) are already known.

## Different Excel layout?

Edit `config/column_map.json` (button *Edit column names* on the Import page). Each field lists the
header texts it accepts; matching ignores case, spaces and punctuation, and title rows above the
header are skipped automatically. Order matters: the first name found wins. Amounts like
`12,500.00 Cr` and dates like `1-Apr-25` are understood.

## Run / build (Windows)

- `run.bat` — first run creates `.venv` and installs `requirements.txt`, then starts the app.
- `build_exe.bat` — makes `dist\CreditorsLedger.exe` (one file). Data goes to `data\` beside the exe; copy the folder to move it.
- `python samples\make_dummy.py` — regenerates the dummy Tally-shaped Excel files in `samples\`.
- `python tests\test_ledger.py` — checks imports, FIFO, partial allocation, statement and ageing totals.

## Sync between PCs

Same routine as ASK HR & Payroll: `sync.bat` → work → `sync.bat`. It commits, pulls with rebase, pushes,
and stops without merging if two PCs changed the same lines. The database (`data\`) never leaves the PC.
It needs a GitHub remote first: create an empty private repo, then
`git remote add origin https://github.com/<you>/creditors-ledger.git`.

## Layout (reusable as a starter template)

```
core/        generic parts, copy into the next tool (debtors recon, morning-report checklist)
  theme.py      navy colours, fonts, money format
  paths.py      portable data folder, bundled vs editable config
  db.py         SQLite + numbered migrations
  excel_io.py   header-detecting Excel import via JSON column map, styled Excel export
  widgets.py    AppShell (sidebar), DataTable, Kpi, toast, buttons
ledger/      this tool's rules (store.py, no UI) and screens (pages.py)
config/      column_map.json
samples/     dummy data generator + files
tests/       logic tests
```

Money is stored as integer cents, so allocations always add up exactly.
