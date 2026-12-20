TDS DETECTIVE 1.0 - single-PC edition

RUN THE PYTHON FILE
  1. Install Python 3.11 or later from python.org.
  2. pip install -r requirements.txt
  3. python tds_detective.py
  The browser opens. Create the administrator account, then "Load sample data with planted errors".
  Self-check: python tds_detective.py --selftest

MAKE THE .EXE (Windows)
  Double-click build_exe.bat. It installs the libraries in a private folder, runs the tests,
  builds dist\TDSDetective.exe and checks it. This script has not been run on Windows yet.

YOUR DATA
  %LOCALAPPDATA%\TDSDetective holds tds.db, secret.key and session.key. Back up all of them together.
  PAN and salary data are encrypted, but the key sits next to the database, so protect the PC
  (Windows sign-in and disk encryption). The app listens on this PC only.

IMPORT ORDER
  Vendor master, vouchers, challans, filed statement rows, trial balance, employees, salary register.
  Excel (.xlsx) or CSV. A blank template is on the "Setup and import" screen.
  The voucher amount is the value excluding GST.

NOT DONE
  - No official text file export and no FVU run. This waits for the Protean file-format documents.
  - No AI model is connected. Classification uses keyword rules plus your saved corrections.
  - CSI and TRACES files are stored, not read. Form 130/131 are tracked, not downloaded.
  - Tally XML is not read; export registers to Excel.
  - Web stack is Python with a local database, not React and PostgreSQL.
  - Not handled: transporter exemption, surcharge on non-resident payments, nil or zero-rate rows
    in return previews, Form 141 (property), interest on salary shortfall or over-used challans,
    periods before 1 April 2025, automatic data retention schedule (you can delete a company).

LEGAL POINTS NOT VERIFIED (every rule row is marked unverified)
  - Rates, thresholds and codes come from secondary sources, not the gazette.
  - FY 2025-26 rows are copied from the 2025 Act values; check them against 1961 Act law.
  - Rent codes: 1008 plant and machinery, 1009 land and building (secondary sources).
  - Government deductor: March deposit date of 7 April.
  - Interest counted by calendar month or part.
  - Certificate due dates and how the 2-year correction window is counted.
  - Non-resident: 20% plus 4% cess for royalty and technical fees, code 1057.
  - Salary slabs, rebate, surcharge and section references.
  - Penalties are never calculated.
