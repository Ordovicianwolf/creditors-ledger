"""Reusable starter parts for small single-user desktop tools.

Copy this folder into a new tool (debtors recon, morning-report checklist...) and you get:
  theme.py     dark navy look shared with ASK HR & Payroll
  paths.py     where data lives (next to the .exe, or ~/AppData when frozen read-only)
  db.py        SQLite connection + tiny migration runner
  excel_io.py  Excel import with a JSON column map (header-row auto-detect), and export
  widgets.py   DataTable, KPI card, toast, app shell with sidebar navigation
"""
