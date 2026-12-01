# Creditors Ledger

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

**New bills after the cut-off:** the same button takes a Tally voucher register (e.g. Purchases ledger,
Vch Type = Tax Invoice, exported to Excel; `.xls` files from Tally are fine). Purchase vouchers load as
bills, and so do Journals to a supplier (journals to imprest/cash/bank/salary are skipped). A Debit
Note goes in as a credit "DN <no>" and is knocked off the bill with the same number; with no such bill
it waits in Unallocated. Cash vouchers are skipped, and flagged "CHECK" if posted to a party instead of
cash/bank. Word lists: `voucher_rules` in `config/column_map.json`. Bill number = *Supplier Invoice No.* if that column is exported, otherwise *Vch No.*
Educational Tally hides most dates ("Educational"), so those rows are skipped until you use a licensed copy.

Re-importing the same file is safe: existing invoices/payments are skipped.

## Different Excel layout?

Edit `config/column_map.json` (button *Edit column names* on the Import page). Each field lists the
header texts it accepts; matching ignores case, spaces and punctuation, and title rows above the
header are skipped automatically. Amounts like `12,500.00 Cr` and dates like `1-Apr-25` are understood.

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
