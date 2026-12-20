#!/usr/bin/env python3
"""TDS Detective - single-PC TDS exception finder for Indian businesses.

It suggests; a person approves. It never files anything.
Run:  python tds_detective.py            (opens the browser)
      python tds_detective.py --selftest
Needs: pip install flask openpyxl reportlab cryptography
"""
import argparse, csv, datetime as dt, hashlib, io, json, os, re, secrets, socket, sqlite3, sys, tempfile, threading, webbrowser
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from cryptography.fernet import Fernet
from flask import Flask, abort, flash, g, redirect, render_template_string, request, send_file, session, url_for
from jinja2 import DictLoader
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import LongTable, Paragraph, SimpleDocTemplate, Spacer, TableStyle
from markupsafe import escape
from werkzeug.security import check_password_hash, generate_password_hash

APP_VERSION = "1.0"
NEW_ACT_FROM = dt.date(2026, 4, 1)
PAN_RE = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")
TAN_RE = re.compile(r"^[A-Z]{4}[0-9]{5}[A-Z]$")
PAN_TYPE = {"P": "individual", "H": "huf", "C": "company", "F": "firm", "A": "aop", "B": "aop",
            "T": "trust", "G": "government", "L": "local", "J": "other"}

# ---------------------------------------------------------------- money and dates
def D(x):
    return Decimal(str(x or 0))

def paise(x):
    """Rupee value (str/number) -> integer paise. Raises ValueError on junk."""
    if x is None or (isinstance(x, str) and not x.strip()):
        return 0
    s = str(x).strip().replace(",", "").replace("₹", "")
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    if s.lower().endswith(" dr"):
        s = s[:-3]
    elif s.lower().endswith(" cr"):
        s = s[:-3]
    try:
        v = int((Decimal(s) * 100).quantize(Decimal("1"), ROUND_HALF_UP))
    except Exception:
        raise ValueError(f"not a number: {x!r}")
    return -v if neg else v

def rupees(p):
    """Paise -> Indian-grouped string."""
    p = int(p or 0)
    sign = "-" if p < 0 else ""
    r, ps = divmod(abs(p), 100)
    s = str(r)
    if len(s) > 3:
        head, tail = s[:-3], s[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        parts.insert(0, head)
        s = ",".join(parts) + "," + tail
    return f"{sign}{s}" + (f".{ps:02d}" if ps else "")

def pct(base_paise, rate):
    """base x rate% rounded half-up to a whole rupee, returned in paise."""
    return int((D(base_paise) * D(rate) / Decimal(10000)).quantize(Decimal("1"), ROUND_HALF_UP)) * 100

def parse_date(v, min_year=2000):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip().split(" ")[0]
    for f in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d-%b-%y", "%d.%m.%Y"):
        try:
            d = dt.datetime.strptime(s, f).date()
        except ValueError:
            continue
        if min_year <= d.year <= 2100:
            return d
    raise ValueError(f"bad date: {v!r}")

def iso(d):
    return d.isoformat() if d else None

def dmy(s):
    return parse_date(s).strftime("%d-%m-%Y") if s else ""

def fy_of(d):
    """Financial / tax year by its starting calendar year."""
    return d.year if d.month >= 4 else d.year - 1

def fy_label(y):
    return f"{y}-{str(y + 1)[2:]}"

def quarter_of(d):
    return {4: 1, 5: 1, 6: 1, 7: 2, 8: 2, 9: 2, 10: 3, 11: 3, 12: 3, 1: 4, 2: 4, 3: 4}[d.month]

def months_or_part(a, b):
    """Calendar months touched from a to b inclusive (part of a month counts as one)."""
    return 0 if b <= a else (b.year - a.year) * 12 + b.month - a.month + 1

# ---------------------------------------------------------------- rule seed (data, loaded into the rules table)
SRC_CODES = "https://taxguru.in/income-tax/section-code-tds-income-tax-act-2025.html"
SRC_218 = "https://www.incometax.gov.in/iec/foportal/help/all-topics/e-filing-services/tax-payments"
SRC_398 = "https://www.incometaxindia.gov.in/w/section-398-6"
SRC_427 = "https://www.incometaxindia.gov.in/w/section-427-6"
SRC_397 = "https://www.incometaxindia.gov.in/documents/d/guest/faqs-on-higher-rate-of-tds-under-section-397"
SRC_FVU = "https://taxguru.in/income-tax/quarterly-tds-tcs-statements-forms-138-140-144-143-rpu-fvu.html"

# nature: label, old section, 2025 table serial, code, rate, single, annual, monthly, extra
TDS_SEED = [
 ("contractor_ind", "Contractor - individual/HUF", "194C", "393(1) Sl.6(i)", "1023", "1", 30000, 100000, 0, {}),
 ("contractor_oth", "Contractor - others", "194C", "393(1) Sl.6(i)", "1024", "2", 30000, 100000, 0, {}),
 ("commission", "Commission or brokerage", "194H", "393(1) Sl.1(ii)", "1006", "2", 0, 20000, 0, {}),
 ("technical", "Technical services", "194J", "393(1) Sl.6(iii)", "1026", "2", 0, 50000, 0, {}),
 ("professional", "Professional services", "194J", "393(1) Sl.6(iii)", "1027", "10", 0, 50000, 0, {}),
 ("director", "Director fees (not salary)", "194J", "393(1) Sl.6(iii)", "1028", "10", 0, 0, 0, {}),
 ("rent_plant", "Rent - plant and machinery", "194I", "393(1) Sl.2(ii)", "1008", "2", 0, 0, 50000, {}),
 ("rent_building", "Rent - land or building", "194I", "393(1) Sl.2(ii)", "1009", "10", 0, 0, 50000, {}),
 ("interest", "Interest (other than securities), non-bank payer", "194A", "393(1) Sl.5(iii)", "1022", "10", 0, 10000, 0, {}),
 ("goods", "Purchase of goods", "194Q", "393(1) Sl.8(ii)", "1031", "0.1", 0, 5000000, 0, {"excess_only": 1, "nopan_rate": "5"}),
 ("benefit", "Benefit or perquisite", "194R", "393(1) Sl.8(iv)", "1033", "10", 0, 20000, 0, {}),
 ("ecommerce", "E-commerce participant", "194-O", "393(1) Sl.8(v)", "1035", "0.1", 0, 500000, 0, {"nopan_rate": "5", "annual_for": ["individual", "huf"]}),
 ("property", "Transfer of immovable property", "194-IA", "393(1) Sl.3(i)", "", "1", 5000000, 0, 0, {"form141": 1}),
 ("nr_royalty_fts", "Non-resident royalty / technical fees", "195", "393(2) Sl.17", "1057", "20", 0, 0, 0, {"cess": "4"}),
 ("nr_other", "Non-resident - other sum", "195", "393(2) Sl.17", "1057", "", 0, 0, 0, {"cess": "4"}),
 ("salary", "Salary", "192", "392", "1002", "", 0, 0, 0, {}),
]
NATURES = {r[0]: r[1] for r in TDS_SEED if r[0] != "salary"}
NATURES.update({"contractor": "Contractor (rate by payee type)", "none": "Not liable to TDS"})

def seed_rows():
    rows = []
    def add(kind, key, frm, to, data, ref, src, note=""):
        rows.append((kind, key, frm, to, json.dumps(data), ref, src, note))
    old, new = ("2025-04-01", "2026-03-31"), ("2026-04-01", None)
    for n, label, osec, nsec, code, rate, single, annual, monthly, extra in TDS_SEED:
        data = dict(label=label, old_section=osec, new_ref=nsec, code=code, rate=rate,
                    single=single, annual=annual, monthly=monthly, **extra)
        add("tds", n, *old, dict(data, code=""), f"Income-tax Act, 1961 s.{osec}", "",
            "Carried back from the 2025 Act table; check against FY 2025-26 law.")
        add("tds", n, *new, data, f"Income-tax Act, 2025 s.{nsec}", SRC_CODES, "Seeded from a secondary source.")
    for frm, to, ded, dep in ((*old, "s.201(1A)", "s.201(1A)"), (*new, "s.398(3)", "s.398(3)")):
        add("interest", "tds", frm, to, {"late_deduct": "1", "late_deposit": "1.5"}, ded, SRC_398,
            "Calendar month or part is counted; confirm the counting method.")
    for frm, to, ref in ((*old, "s.234E"), (*new, "s.427")):
        add("fee", "late_statement", frm, to, {"per_day": 200}, ref, SRC_427)
    for frm, to, ref in ((*old, "Rule 30, 1962"), (*new, "Rule 218, 2026")):
        add("due_deposit", "other", frm, to, {"day": 7, "march_month": 4, "march_day": 30}, ref, SRC_218)
        add("due_deposit", "government", frm, to, {"day": 7, "march_month": 4, "march_day": 7}, ref,
            "https://taxguru.in/?p=1032974", "Book-entry (no challan) deposits are due the same day; not modelled.")
    for frm, to, ref in ((*old, "Rule 31A, 1962"), (*new, "Rule 219, 2026")):
        add("due_statement", "all", frm, to, {"q1": "07-31", "q2": "10-31", "q3": "01-31", "q4": "05-31"}, ref, SRC_FVU)
    add("forms", "all", *old, {"salary": "24Q", "resident": "26Q", "nonresident": "27Q", "cert_salary": "16",
        "cert_other": "16A", "fvu": "9.5"}, "Rules, 1962", SRC_FVU)
    add("forms", "all", *new, {"salary": "138", "resident": "140", "nonresident": "144", "cert_salary": "130",
        "cert_other": "131", "fvu": "1.2"}, "Rules, 2026", SRC_FVU)
    for frm, to in (old, new):
        add("cert_due", "all", frm, to, {"salary": "06-15", "other_days_after_statement": 15}, "Certificate rules", "",
            "Not checked against the rules.")
        add("correction_window", "all", frm, to, {"years": 2}, "s.397(3) / s.200(3) proviso", "",
            "Counted from the end of the tax year in which the statement was due. Not checked.")
        add("nopan", "all", frm, to, {"rate": "20"}, "s.397(2) / s.206AA", SRC_397)
        add("slab", "new", frm, to, {"slabs": [[400000, 0], [800000, 5], [1200000, 10], [1600000, 15], [2000000, 20],
            [2400000, 25], [None, 30]], "std": 75000, "rebate_limit": 1200000, "rebate_max": 60000,
            "rebate_marginal": 1, "surcharge": [[5000000, 10], [10000000, 15], [20000000, 25]], "cess": 4},
            "s.202 / s.115BAC; rebate s.156 / s.87A", "")
        add("slab", "old", frm, to, {"slabs": [[250000, 0], [500000, 5], [1000000, 20], [None, 30]], "std": 50000,
            "senior_exempt": 300000, "super_senior_exempt": 500000, "rebate_limit": 500000, "rebate_max": 12500,
            "rebate_marginal": 0, "surcharge": [[5000000, 10], [10000000, 15], [20000000, 25], [50000000, 37]],
            "cess": 4, "cap_80c": 150000, "cap_house": 200000}, "Old regime rates", "")
    add("review", "classify", "2000-01-01", None, {"min_confidence": 0.75}, "App setting", "")
    return rows

# ---------------------------------------------------------------- database
SCHEMA = """
CREATE TABLE IF NOT EXISTS rules(id INTEGER PRIMARY KEY, kind TEXT, key TEXT, eff_from TEXT, eff_to TEXT, data TEXT,
  legal_ref TEXT, source TEXT, note TEXT, verified_by TEXT, verified_on TEXT);
CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY, name TEXT UNIQUE, pw TEXT, role TEXT);
CREATE TABLE IF NOT EXISTS company(id INTEGER PRIMARY KEY, name TEXT, tan TEXT, pan TEXT, deductor_type TEXT,
  address TEXT, resp_name TEXT, resp_designation TEXT, resp_pan TEXT, email TEXT, goods_applicable INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS access(user_id INTEGER, company_id INTEGER, UNIQUE(user_id, company_id));
CREATE TABLE IF NOT EXISTS party(id INTEGER PRIMARY KEY, company_id INTEGER, code TEXT, name TEXT, pan TEXT,
  party_type TEXT, resident INTEGER DEFAULT 1, pan_inoperative INTEGER DEFAULT 0, ldc_nature TEXT, ldc_rate TEXT,
  ldc_from TEXT, ldc_to TEXT, ldc_limit INTEGER, ldc_cert TEXT, nil_decl INTEGER DEFAULT 0, dtaa_rate TEXT,
  UNIQUE(company_id, code));
CREATE TABLE IF NOT EXISTS txn(id INTEGER PRIMARY KEY, company_id INTEGER, vch_no TEXT, vch_type TEXT, credit_date TEXT,
  paid_date TEXT, party_code TEXT, ledger TEXT, narration TEXT, invoice_no TEXT, amount INTEGER, gst INTEGER,
  nature TEXT, confidence REAL, reason TEXT, alternatives TEXT, tds INTEGER, deducted_date TEXT, code_used TEXT,
  rate_used TEXT, challan_ref TEXT, adjust_ref TEXT);
CREATE TABLE IF NOT EXISTS challan(id INTEGER PRIMARY KEY, company_id INTEGER, ref TEXT, bsr TEXT, serial TEXT,
  paid_date TEXT, code TEXT, tax INTEGER, interest INTEGER, fee INTEGER, UNIQUE(company_id, ref));
CREATE TABLE IF NOT EXISTS statement(id INTEGER PRIMARY KEY, company_id INTEGER, form TEXT, fy INTEGER, quarter INTEGER,
  pan TEXT, code TEXT, date TEXT, amount INTEGER, tds INTEGER);
CREATE TABLE IF NOT EXISTS tb(company_id INTEGER, fy INTEGER, ledger TEXT, amount INTEGER, UNIQUE(company_id, fy, ledger));
CREATE TABLE IF NOT EXISTS employee(id INTEGER PRIMARY KEY, company_id INTEGER, code TEXT, data TEXT, UNIQUE(company_id, code));
CREATE TABLE IF NOT EXISTS salary(id INTEGER PRIMARY KEY, company_id INTEGER, emp_code TEXT, month TEXT, data TEXT,
  UNIQUE(company_id, emp_code, month));
CREATE TABLE IF NOT EXISTS layout(company_id INTEGER, kind TEXT, mapping TEXT, UNIQUE(company_id, kind));
CREATE TABLE IF NOT EXISTS correction(company_id INTEGER, party_code TEXT, ledger TEXT, nature TEXT,
  UNIQUE(company_id, party_code, ledger));
CREATE TABLE IF NOT EXISTS exc(id INTEGER PRIMARY KEY, company_id INTEGER, key TEXT, type TEXT, risk TEXT, txn_id INTEGER,
  subject TEXT, fy INTEGER, exc_date TEXT, section TEXT, expected INTEGER, actual INTEGER, diff INTEGER, interest INTEGER,
  rule_ids TEXT, explanation TEXT, action TEXT, status TEXT DEFAULT 'Open', owner TEXT DEFAULT '', note TEXT DEFAULT '',
  UNIQUE(company_id, key));
CREATE TABLE IF NOT EXISTS ret(id INTEGER PRIMARY KEY, company_id INTEGER, form TEXT, fy INTEGER, quarter INTEGER,
  version INTEGER, status TEXT, snapshot TEXT, sha TEXT, approved_by TEXT, approved_at TEXT, token TEXT,
  filed_date TEXT, ack TEXT);
CREATE TABLE IF NOT EXISTS attachment(id INTEGER PRIMARY KEY, company_id INTEGER, kind TEXT, name TEXT, sha TEXT,
  blob BLOB, added_at TEXT);
CREATE TABLE IF NOT EXISTS cert(company_id INTEGER, form TEXT, fy INTEGER, quarter INTEGER, party TEXT, sent_on TEXT,
  UNIQUE(company_id, form, fy, quarter, party));
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, ts TEXT, user TEXT, action TEXT, detail TEXT, prev TEXT, hash TEXT);
"""

class Store:
    """SQLite database plus the key that encrypts PAN and salary data."""
    def __init__(self, folder):
        self.folder = Path(folder)
        self.folder.mkdir(parents=True, exist_ok=True)
        keyfile = self.folder / "secret.key"
        if not keyfile.exists():
            if (self.folder / "tds.db").exists():
                raise SystemExit(f"secret.key is missing from {self.folder}; restore it from backup. "
                                 "Without it the stored PAN and salary data cannot be read.")
            keyfile.write_bytes(Fernet.generate_key())
            try:
                os.chmod(keyfile, 0o600)
            except OSError:
                pass
        self.fernet = Fernet(keyfile.read_bytes())
        self.db = sqlite3.connect(self.folder / "tds.db", check_same_thread=False, timeout=30)
        self.db.row_factory = sqlite3.Row
        self.lock = threading.RLock()
        self.db.executescript(SCHEMA)
        if not self.one("SELECT 1 FROM rules"):
            for r in seed_rows():
                self.run("INSERT INTO rules(kind,key,eff_from,eff_to,data,legal_ref,source,note) VALUES(?,?,?,?,?,?,?,?)", r)
        self.db.commit()

    def run(self, sql, args=()):
        return self.db.execute(sql, args)

    def all(self, sql, args=()):
        return [dict(r) for r in self.db.execute(sql, args).fetchall()]

    def one(self, sql, args=()):
        r = self.db.execute(sql, args).fetchone()
        return dict(r) if r else None

    def insert(self, table, **kw):
        cols = ",".join(kw)
        cur = self.run(f"INSERT INTO {table}({cols}) VALUES({','.join('?' * len(kw))})", list(kw.values()))
        return cur.lastrowid

    def commit(self):
        self.db.commit()

    def enc(self, value):
        return self.fernet.encrypt(value.encode()).decode() if value else ""

    def dec(self, token):
        return self.fernet.decrypt(token.encode()).decode() if token else ""

    def audit(self, user, action, detail=""):
        prev = (self.one("SELECT hash FROM audit ORDER BY id DESC LIMIT 1") or {}).get("hash", "")
        ts = dt.datetime.now().isoformat(timespec="seconds")
        h = hashlib.sha256(f"{prev}|{ts}|{user}|{action}|{detail}".encode()).hexdigest()
        self.insert("audit", ts=ts, user=user, action=action, detail=detail, prev=prev, hash=h)

    def audit_intact(self):
        prev = ""
        for a in self.all("SELECT * FROM audit ORDER BY id"):
            h = hashlib.sha256(f"{prev}|{a['ts']}|{a['user']}|{a['action']}|{a['detail']}".encode()).hexdigest()
            if h != a["hash"] or a["prev"] != prev:
                return False
            prev = h
        return True

    # -- rules ---------------------------------------------------------------
    def rule(self, kind, key, on):
        """Row in force on date `on`; the latest effective_from wins."""
        r = self.one("SELECT * FROM rules WHERE kind=? AND key=? AND eff_from<=? AND (eff_to IS NULL OR eff_to='' OR eff_to>=?)"
                     " ORDER BY eff_from DESC, id DESC LIMIT 1", (kind, key, iso(on), iso(on)))
        if not r:
            return None
        r.update({"d": json.loads(r["data"])})
        return r

def mask_pan(p):
    return (p[:2] + "XXXXXX" + p[-2:]) if p and len(p) == 10 else ("XXXX" if p else "")

# ---------------------------------------------------------------- import
FIELDS = {
 "parties": [("code", "Party code", 1), ("name", "Name", 1), ("pan", "PAN", 0), ("party_type", "Type (individual/huf/company/firm)", 0),
   ("resident", "Resident (Y/N)", 0), ("pan_inoperative", "PAN inoperative (Y/N)", 0), ("ldc_nature", "Lower cert: nature", 0),
   ("ldc_rate", "Lower cert: rate %", 0), ("ldc_from", "Lower cert: from", 0), ("ldc_to", "Lower cert: to", 0),
   ("ldc_limit", "Lower cert: limit", 0), ("ldc_cert", "Lower cert: number", 0), ("nil_decl", "Nil declaration (Y/N)", 0),
   ("dtaa_rate", "DTAA rate % (with TRC)", 0)],
 "transactions": [("vch_no", "Voucher no", 1), ("vch_type", "Type (invoice/advance/provision/credit_note/payment)", 0),
   ("credit_date", "Credit (booking) date", 0), ("paid_date", "Payment date", 0), ("party_code", "Party code", 0),
   ("ledger", "Ledger head", 0), ("narration", "Narration", 0), ("invoice_no", "Invoice no", 0),
   ("amount", "Amount excl. GST", 1), ("gst", "GST", 0), ("nature", "Nature (if already known)", 0), ("tds", "TDS deducted", 0),
   ("deducted_date", "Deduction date", 0), ("code_used", "Section/code used", 0), ("rate_used", "Rate used %", 0),
   ("challan_ref", "Challan ref", 0), ("adjust_ref", "Adjusts voucher no", 0)],
 "challans": [("ref", "Challan ref", 1), ("bsr", "BSR code", 0), ("serial", "Challan serial", 0), ("paid_date", "Deposit date", 1),
   ("code", "Section/code", 0), ("tax", "Tax amount", 1), ("interest", "Interest", 0), ("fee", "Fee", 0)],
 "statement": [("form", "Form", 1), ("fy", "Year (starting, e.g. 2026)", 1), ("quarter", "Quarter (1-4)", 1), ("pan", "Deductee PAN", 0),
   ("code", "Section/code", 0), ("date", "Deduction date", 0), ("amount", "Amount paid", 1), ("tds", "TDS", 1)],
 "trial_balance": [("fy", "Year (starting)", 1), ("ledger", "Ledger head", 1), ("amount", "Balance", 1)],
 "employees": [("code", "Employee code", 1), ("name", "Name", 1), ("pan", "PAN", 0), ("regime", "Regime (new/old)", 0), ("dob", "Date of birth", 0),
   ("prev_salary", "Previous employer salary", 0), ("prev_tds", "Previous employer TDS", 0), ("other_income", "Other income", 0),
   ("exempt", "Exempt allowances (old regime)", 0), ("ded_80c", "80C deductions", 0), ("ded_other", "Other deductions", 0),
   ("house_interest", "Home loan interest", 0)],
 "salary": [("emp_code", "Employee code", 1), ("month", "Month (date in month)", 1), ("gross", "Gross salary", 1), ("tds", "TDS deducted", 0),
   ("challan_ref", "Challan ref", 0)],
}
TITLES = {"parties": "Vendor master", "transactions": "Expenses and vendor ledger", "challans": "Challans",
          "statement": "Filed statement rows", "trial_balance": "Trial balance", "employees": "Employees and declarations",
          "salary": "Salary register"}
DOC_KINDS = ["CSI file", "TRACES consolidated file", "TRACES justification report", "Other document"]

def read_table(filename, data):
    """Return (headers, rows) from .xlsx or .csv bytes."""
    if filename.lower().endswith((".xlsx", ".xlsm")):
        ws = load_workbook(io.BytesIO(data), read_only=True, data_only=True).active
        ws.reset_dimensions()
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    elif filename.lower().endswith(".csv"):
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("cp1252")
        rows = list(csv.reader(io.StringIO(text)))
    else:
        raise ValueError("Upload an .xlsx or .csv file (export Tally registers to Excel first).")
    rows = [r for r in rows if any(str(c).strip() for c in r if c is not None)]
    if not rows:
        raise ValueError("The file is empty.")
    headers = [str(c).strip() if c is not None else "" for c in rows[0]]
    return headers, [list(r) + [None] * (len(headers) - len(r)) for r in rows[1:]]

def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())

def guess_mapping(kind, headers, saved=None):
    out = {}
    for field, label, _ in FIELDS[kind]:
        if saved and saved.get(field) in headers:
            out[field] = saved[field]
            continue
        for h in headers:
            if norm(h) in (norm(field), norm(label)):
                out[field] = h
                break
    return out

def yes(v):
    return 1 if str(v or "").strip().lower() in ("y", "yes", "true", "1") else 0

def text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()

def rate_text(v):
    s = text(v).replace("%", "").strip()
    if not s:
        return ""
    r = D(s)
    if not 0 <= r <= 100:
        raise ValueError(f"rate out of range: {v}")
    return format(r.normalize(), "f")

def convert(store, company_id, kind, rec):
    """Validate one mapped row. Returns (values, warnings); raises ValueError to reject it."""
    warn = []
    for field, label, required in FIELDS[kind]:
        if required and text(rec.get(field)) == "":
            raise ValueError(f"{label} is blank")
    t = lambda f: text(rec.get(f))
    if kind in ("parties", "employees"):
        pan = t("pan").upper().replace(" ", "")
        if not pan:
            warn.append(f"{t('code')}: PAN missing")
        elif not PAN_RE.match(pan):
            warn.append(f"{t('code')}: PAN format is invalid")
        elif store is not None:
            table = "party" if kind == "parties" else "employee"
            for other in store.all(f"SELECT * FROM {table} WHERE company_id=? AND code<>?", (company_id, t("code"))):
                op = store.dec(other["pan"]) if kind == "parties" else json.loads(store.dec(other["data"]))["pan"]
                if op == pan:
                    warn.append(f"{t('code')}: same PAN as {other['code']}")
    if kind == "parties":
        ptype = t("party_type").lower() or PAN_TYPE.get(pan[3:4] if PAN_RE.match(pan) else "", "other")
        if PAN_RE.match(pan) and PAN_TYPE.get(pan[3]) and ptype != PAN_TYPE[pan[3]]:
            warn.append(f"{t('code')}: type '{ptype}' does not agree with PAN ({PAN_TYPE[pan[3]]})")
        return dict(company_id=company_id, code=t("code"), name=t("name"), pan=store.enc(pan), party_type=ptype,
            resident=0 if t("resident").lower() in ("n", "no", "false", "0") else 1, pan_inoperative=yes(t("pan_inoperative")),
            ldc_nature=t("ldc_nature").lower(), ldc_rate=rate_text(rec.get("ldc_rate")), ldc_from=iso(parse_date(rec.get("ldc_from"))),
            ldc_to=iso(parse_date(rec.get("ldc_to"))), ldc_limit=paise(rec.get("ldc_limit")), ldc_cert=t("ldc_cert"),
            nil_decl=yes(t("nil_decl")), dtaa_rate=rate_text(rec.get("dtaa_rate"))), warn
    if kind == "transactions":
        credit, paid = parse_date(rec.get("credit_date")), parse_date(rec.get("paid_date"))
        if not (credit or paid):
            raise ValueError("needs a credit date or a payment date")
        vtype = norm(t("vch_type")) or ("invoice" if credit else "payment")
        vtype = {"creditnote": "credit_note", "purchase": "invoice", "journal": "invoice", "bill": "invoice"}.get(vtype, vtype)
        if vtype not in ("invoice", "advance", "provision", "credit_note", "payment"):
            raise ValueError(f"unknown voucher type {t('vch_type')!r}")
        amount = paise(rec.get("amount"))
        if vtype == "credit_note":
            amount = -abs(amount)
        elif amount <= 0:
            raise ValueError("amount must be positive (use type credit_note for reversals)")
        nature = t("nature").lower().replace(" ", "_")
        if nature and nature not in NATURES:
            warn.append(f"{t('vch_no')}: unknown nature '{nature}', will be classified")
            nature = ""
        tds = paise(rec.get("tds"))
        ded = parse_date(rec.get("deducted_date"))
        if tds < 0:
            raise ValueError("TDS cannot be negative")
        if tds and not ded:
            ded = min(x for x in (credit, paid) if x)
            warn.append(f"{t('vch_no')}: deduction date blank, assumed {ded:%d-%m-%Y}")
        if t("party_code") and not store.one("SELECT 1 FROM party WHERE company_id=? AND code=?", (company_id, t("party_code"))):
            warn.append(f"{t('vch_no')}: party {t('party_code')} is not in the vendor master")
        if t("invoice_no") and store.one("SELECT 1 FROM txn WHERE company_id=? AND party_code=? AND invoice_no=? AND amount=? AND vch_no<>?",
                                         (company_id, t("party_code"), t("invoice_no"), amount, t("vch_no"))):
            warn.append(f"{t('vch_no')}: possible duplicate of invoice {t('invoice_no')}")
        return dict(company_id=company_id, vch_no=t("vch_no"), vch_type=vtype, credit_date=iso(credit), paid_date=iso(paid),
            party_code=t("party_code"), ledger=t("ledger"), narration=t("narration"), invoice_no=t("invoice_no"), amount=amount,
            gst=paise(rec.get("gst")), nature=nature, confidence=1.0 if nature else 0.0, reason="Given in the import" if nature else "",
            alternatives="", tds=tds, deducted_date=iso(ded) if tds else None, code_used=t("code_used").upper(),
            rate_used=rate_text(rec.get("rate_used")), challan_ref=t("challan_ref"), adjust_ref=t("adjust_ref")), warn
    if kind == "challans":
        tax = paise(rec.get("tax"))
        if tax < 0:
            raise ValueError("tax cannot be negative")
        return dict(company_id=company_id, ref=t("ref"), bsr=t("bsr"), serial=t("serial"), paid_date=iso(parse_date(rec.get("paid_date"))),
            code=t("code").upper(), tax=tax, interest=paise(rec.get("interest")), fee=paise(rec.get("fee"))), warn
    if kind in ("statement", "trial_balance"):
        fy = int(float(t("fy")[:4]))
        if not 2000 <= fy <= 2100:
            raise ValueError("year is out of range")
        if kind == "trial_balance":
            return dict(company_id=company_id, fy=fy, ledger=t("ledger"), amount=paise(rec.get("amount"))), warn
        q = int(float(t("quarter").upper().lstrip("Q")))
        if q not in (1, 2, 3, 4):
            raise ValueError("quarter must be 1 to 4")
        return dict(company_id=company_id, form=t("form").upper().replace("FORM", "").strip(), fy=fy, quarter=q,
            pan=store.enc(t("pan").upper()), code=t("code").upper(), date=iso(parse_date(rec.get("date"))),
            amount=paise(rec.get("amount")), tds=paise(rec.get("tds"))), warn
    if kind == "employees":
        regime = t("regime").lower() or "new"
        if regime not in ("new", "old"):
            raise ValueError("regime must be new or old")
        data = dict(name=t("name"), pan=pan, regime=regime, dob=iso(parse_date(rec.get("dob"), 1900)))
        for f in ("prev_salary", "prev_tds", "other_income", "exempt", "ded_80c", "ded_other", "house_interest"):
            data[f] = paise(rec.get(f))
        return dict(company_id=company_id, code=t("code"), data=store.enc(json.dumps(data))), warn
    if kind == "salary":
        m = parse_date(rec.get("month")).replace(day=1)
        if not store.one("SELECT 1 FROM employee WHERE company_id=? AND code=?", (company_id, t("emp_code"))):
            warn.append(f"{t('emp_code')}: not in the employee list")
        data = dict(gross=paise(rec.get("gross")), tds=paise(rec.get("tds")), challan_ref=t("challan_ref"))
        return dict(company_id=company_id, emp_code=t("emp_code"), month=iso(m), data=store.enc(json.dumps(data))), warn
    raise ValueError("unknown import type")

KEYS = {"parties": ("party", ["code"]), "transactions": ("txn", ["vch_no", "party_code", "ledger"]), "challans": ("challan", ["ref"]),
        "statement": ("statement", None), "trial_balance": ("tb", ["fy", "ledger"]), "employees": ("employee", ["code"]),
        "salary": ("salary", ["emp_code", "month"])}

def import_rows(store, company_id, kind, headers, rows, mapping):
    """Insert or update rows. Re-importing the same file does not duplicate anything."""
    table, keys = KEYS[kind]
    added = updated = 0
    errors, warnings, seen, cleared = [], [], {}, set()
    for i, row in enumerate(rows, start=2):
        rec = {f: row[headers.index(h)] for f, h in mapping.items() if h in headers}
        try:
            vals, warn = convert(store, company_id, kind, rec)
        except (ValueError, ArithmeticError) as e:
            errors.append(f"Row {i}: {e}")
            continue
        warnings += [f"Row {i}: {w}" for w in warn]
        if keys is None:                       # statements: replace the whole form+quarter once per upload
            grp = (vals["form"], vals["fy"], vals["quarter"])
            if grp not in cleared:
                store.run("DELETE FROM statement WHERE company_id=? AND form=? AND fy=? AND quarter=?", (company_id, *grp))
                cleared.add(grp)
            store.insert(table, **vals)
            added += 1
            continue
        k = tuple(vals[c] for c in keys)
        if k in seen:
            errors.append(f"Row {i}: duplicate of row {seen[k]} ({' / '.join(map(str, k))}); not imported")
            continue
        seen[k] = i
        where = " AND ".join(f"{c}=?" for c in keys)
        old = store.one(f"SELECT rowid AS rid FROM {table} WHERE company_id=? AND {where}", (company_id, *k))
        if old:
            if kind == "transactions" and not vals["challan_ref"]:
                del vals["challan_ref"]          # keep an allocation made inside the app
            store.run(f"UPDATE {table} SET {','.join(c + '=?' for c in vals)} WHERE rowid=?", (*vals.values(), old["rid"]))
            updated += 1
        else:
            store.insert(table, **vals)
            added += 1
    if kind == "transactions":
        classify_all(store, company_id)
    return {"added": added, "updated": updated, "errors": errors, "warnings": warnings}

# ---------------------------------------------------------------- agent 1 and 2: classification and section
KEYWORDS = [
 ("director", r"director.{0,15}(fee|sitting|commission)|sitting fee"),
 ("rent_plant", r"(rent|hire|lease).{0,30}(machin|equipment|plant|crane|generator|vehicle)|(machin|equipment|plant|crane|generator).{0,30}(rent|hire|lease)"),
 ("rent_building", r"\brent\b|\blease rent|office premises|godown rent"),
 ("professional", r"professional|legal|audit fee|consult|advocate|architect|chartered account|medical fee|retainer"),
 ("technical", r"technical (service|fee|support)|call cent|amc.{0,10}software|software support"),
 ("contractor", r"contract|job ?work|labour|transport|freight|carriage|advertis|catering|security service|housekeeping|manpower|repair|maintenance|printing"),
 ("commission", r"commission|brokerage"),
 ("interest", r"\binterest\b"),
 ("goods", r"purchase.{0,20}(goods|material|stock)|raw material"),
 ("benefit", r"perquisite|free (gift|trip|sample)|incentive (gift|trip)|dealer (gift|trip)"),
 ("ecommerce", r"e-?commerce|marketplace (sale|participant)"),
 ("property", r"purchase of (land|building|flat|property)|sale deed"),
 ("none", r"electricity|bank charges|insurance premium|gst payment|income tax|postage|petty cash|stationery purchase|salar"),
]

def classify(ledger, narration, party=None):
    """Keyword classifier -> (nature, confidence, reason, alternatives). Never does money maths."""
    hits = []
    for nature, rx in KEYWORDS:
        in_l, in_n = re.search(rx, (ledger or "").lower()), re.search(rx, (narration or "").lower())
        if in_l or in_n:
            conf = 0.93 if in_l and in_n else 0.85 if in_l else 0.7
            hits.append((nature, conf, (in_l or in_n).group(0), "ledger head" if in_l else "narration"))
    if not hits:
        return "none", 0.3, "No keyword matched the ledger or narration", ""
    names = [h[0] for h in hits]
    for specific, generic in (("rent_plant", "rent_building"), ("director", "commission"), ("property", "goods")):
        if specific in names:
            hits = [h for h in hits if h[0] != generic]
    hits.sort(key=lambda h: -h[1])
    nature, conf, word, where = hits[0]
    others = [h[0] for h in hits[1:]]
    if others and (hits[1][1] >= conf - 0.1):
        conf = min(conf, 0.6)
    if party and not party["resident"] and nature != "none":
        nature = "nr_royalty_fts" if nature in ("technical", "professional") else "nr_other"
        conf = min(conf, 0.7)
    return nature, conf, f"Matched '{word}' in the {where}", ", ".join(others)

def classify_all(store, company_id):
    parties = {p["code"]: p for p in store.all("SELECT * FROM party WHERE company_id=?", (company_id,))}
    fixes = {(c["party_code"], c["ledger"].lower()): c["nature"] for c in
             store.all("SELECT * FROM correction WHERE company_id=?", (company_id,))}
    for x in store.all("SELECT * FROM txn WHERE company_id=? AND (nature='' OR nature IS NULL)", (company_id,)):
        saved = fixes.get((x["party_code"], (x["ledger"] or "").lower()))
        if saved:
            res = (saved, 1.0, "Reviewer's earlier correction for this party and ledger", "")
        else:
            res = classify(x["ledger"], x["narration"], parties.get(x["party_code"]))
        store.run("UPDATE txn SET nature=?, confidence=?, reason=?, alternatives=? WHERE id=?", (*res, x["id"]))

def set_nature(store, company_id, txn_id, nature, user):
    """Reviewer decision: apply it, and remember it for this company."""
    x = store.one("SELECT * FROM txn WHERE id=? AND company_id=?", (txn_id, company_id))
    if not x or nature not in NATURES:
        raise ValueError("unknown transaction or nature")
    store.run("UPDATE txn SET nature=?, confidence=1.0, reason=? WHERE id=?", (nature, f"Set by {user}", txn_id))
    store.run("INSERT OR REPLACE INTO correction VALUES(?,?,?,?)", (company_id, x["party_code"], (x["ledger"] or "").lower(), nature))
    store.audit(user, "classify", f"company {company_id} voucher {x['vch_no']} -> {nature}")

# ---------------------------------------------------------------- agent 3: calculation
def trigger_date(x):
    """Earlier of credit and payment - this picks both the law and the rule rows."""
    return min(parse_date(d) for d in (x["credit_date"], x["paid_date"]) if d)

def due_deposit(store, deducted, company):
    r = store.rule("due_deposit", "government" if company["deductor_type"] == "government" else "other", deducted)
    d = r["d"] if r else {"day": 7, "march_month": 4, "march_day": 30}
    if deducted.month == 3:
        return dt.date(deducted.year, d["march_month"], d["march_day"])
    y, m = (deducted.year + 1, 1) if deducted.month == 12 else (deducted.year, deducted.month + 1)
    return dt.date(y, m, d["day"])

def statement_due(store, fy, quarter):
    r = store.rule("due_statement", "all", dt.date(fy, 4, 1) if fy >= 2025 else dt.date(2025, 4, 1))
    m, d = map(int, r["d"][f"q{quarter}"].split("-"))
    return dt.date(fy if quarter < 3 else fy + 1, m, d)

def forms_for(store, fy):
    return store.rule("forms", "all", dt.date(max(fy, 2025), 4, 1))["d"]

def late_fee(store, due, filed_or_today, tds_paise):
    days = max((filed_or_today - due).days, 0)
    r = store.rule("fee", "late_statement", due)
    return min(days * (r["d"]["per_day"] if r else 200) * 100, max(tds_paise, 0))

def resolve_nature(x, party):
    n = x["nature"]
    if n == "contractor":
        return "contractor_ind" if party and party["party_type"] in ("individual", "huf") else "contractor_oth"
    return n

def liabilities(store, company, txns, parties):
    """Apply thresholds, advances, credit notes, PAN, certificates and treaty rates.

    Returns obligations: dicts with txn, base, rate, expected, deductible date, rule and notes,
    plus a list of problems that block calculation."""
    obligations, problems = [], []
    by_vch = {}
    for x in txns:
        by_vch.setdefault((x["party_code"], x["vch_no"]), x)
    base = {x["id"]: x["amount"] for x in txns}
    # advances / provisions already counted: the later invoice only brings in the excess
    used = {}
    for x in sorted(txns, key=lambda x: (trigger_date(x), x["id"])):
        ref = x["adjust_ref"] and by_vch.get((x["party_code"], x["adjust_ref"]))
        if not ref or ref is x:
            if x["vch_type"] == "credit_note" and not x["adjust_ref"]:
                problems.append(("CREDIT_NOTE_UNLINKED", x, "Credit note does not say which voucher it reverses, so the liability "
                                 "on the original amount is unchanged. Fill in 'Adjusts voucher no'."))
            if x["adjust_ref"]:
                problems.append(("BAD_REFERENCE", x, f"Voucher {x['vch_no']} adjusts {x['adjust_ref']}, which was not found for this party."))
            continue
        if x["vch_type"] == "credit_note":
            if ref["tds"]:
                problems.append(("CREDIT_NOTE_AFTER_TDS", x, f"Credit note against {ref['vch_no']}, on which TDS was already deducted. "
                                 "Review whether the excess can be adjusted."))
                base[x["id"]] = 0
            else:
                base[ref["id"]] = max(base[ref["id"]] + x["amount"], 0)
                base[x["id"]] = 0
        else:
            available = ref["amount"] - used.get(ref["id"], 0)
            take = min(max(available, 0), x["amount"])
            used[ref["id"]] = used.get(ref["id"], 0) + take
            base[x["id"]] = x["amount"] - take
    groups = {}
    for x in txns:
        party = parties.get(x["party_code"])
        nature = resolve_nature(x, party)
        if nature in ("none", "", None):
            continue
        on = trigger_date(x)
        if not party:
            problems.append(("NO_PARTY", x, f"{NATURES.get(x['nature'], x['nature'])} booked without a party in the vendor master "
                             "(for example a year-end provision). TDS cannot be worked out until the payee is identified."))
            continue
        groups.setdefault((x["party_code"], nature, fy_of(on)), []).append(x)
    for (pcode, nature, fy), items in groups.items():
        party = parties[pcode]
        items.sort(key=lambda x: (trigger_date(x), x["id"]))
        if nature == "goods" and not company["goods_applicable"]:
            continue
        running, month_total, pending, ldc_used = 0, {}, [], 0
        for x in items:
            on = trigger_date(x)
            rule = store.rule("tds", nature, on)
            if not rule:
                problems.append(("NO_RULE", x, f"No rule row for '{nature}' on {on:%d-%m-%Y}. Add one in the rule table."))
                continue
            r, amt = rule["d"], base[x["id"]]
            prev = running
            running += amt
            single, annual, monthly = (r.get(k, 0) * 100 for k in ("single", "annual", "monthly"))
            if r.get("annual_for") and (party["party_type"] not in r["annual_for"] or not party["pan_plain"]):
                annual = 0
            newly = []
            if r.get("excess_only"):
                taxable = max(running - max(prev, annual), 0) if running >= prev else 0
                if taxable:
                    newly = [(x, taxable, on, False)]
            elif monthly:
                key = (on.year, on.month)
                bucket = month_total.setdefault(key, {"total": 0, "pending": [], "open": False})
                bucket["total"] += amt
                if amt > 0:
                    bucket["pending"].append((x, amt))
                if bucket["total"] > monthly:
                    newly = [(y, a, on, y is not x) for y, a in bucket["pending"]]
                    bucket["pending"] = []
            else:
                if amt > 0:
                    pending.append((x, amt))
                over_annual = annual and running > annual
                if not single and not annual:
                    newly, pending = [(y, a, on, False) for y, a in pending], []
                elif over_annual:
                    newly, pending = [(y, a, on, y is not x) for y, a in pending], []
                elif single and amt > single:
                    newly = [(x, amt, on, False)]
                    pending = [p for p in pending if p[0] is not x]
            crossed = any(n[3] for n in newly)
            for y, a, when, caught_up in newly:
                if a <= 0:
                    continue
                ob = dict(txn=y, party=party, nature=nature, fy=fy, base=a, date=when if caught_up else trigger_date(y),
                          caught_up=caught_up, crossed=crossed, rule=rule, notes=[], rule_ids=[rule["id"]])
                if caught_up:
                    ob["notes"].append(f"Threshold crossed on {when:%d-%m-%Y} (voucher {x['vch_no']}), so this earlier amount became liable.")
                ldc_used = price(store, ob, ldc_used)
                if ob["rate"] is None:
                    problems.append(("RATE_NEEDED", y, f"{r['label']}: no rate on file. Record the treaty rate for the party, or decide the rate."))
                    continue
                obligations.append(ob)
    return obligations, problems

def price(store, ob, ldc_used):
    """Choose the rate and compute expected TDS. Returns the updated certificate utilisation."""
    r, p, y = ob["rule"]["d"], ob["party"], ob["txn"]
    on = trigger_date(y)
    rate = D(r["rate"]) if r["rate"] != "" else None
    bad_pan = None
    if not p["pan_plain"]:
        bad_pan = "PAN_MISSING"
    elif not PAN_RE.match(p["pan_plain"]):
        bad_pan = "PAN_INVALID"
    elif p["pan_inoperative"]:
        bad_pan = "PAN_INOPERATIVE"
    ob["pan_issue"] = bad_pan
    if ob["nature"].startswith("nr_"):
        cess = D(r.get("cess", 0))
        gross = None if rate is None else rate * (100 + cess) / 100
        treaty = D(p["dtaa_rate"]) if p["dtaa_rate"] else None
        if treaty is not None and (gross is None or treaty <= gross):
            rate = treaty
            ob["notes"].append(f"Treaty rate {treaty}% used (keep the TRC and Form 10F on file).")
        elif gross is not None:
            rate = gross
            ob["notes"].append(f"Act rate with {cess}% cess; surcharge is not computed - review.")
    if bad_pan and rate is not None:
        row = store.rule("nopan", "all", on)
        floor = D(r.get("nopan_rate") or (row["d"]["rate"] if row else 20))
        if row:
            ob["rule_ids"].append(row["id"])
        if floor > rate:
            rate = floor
        ob["notes"].append(f"{bad_pan.replace('_', ' ').title()}: higher rate applies.")
    elif p["nil_decl"] and ob["nature"] in ("interest", "rent_building", "rent_plant", "commission", "contractor_ind"):
        rate = D(0)
        ob["notes"].append("Nil-deduction declaration on file; confirm the payee is eligible to give it for this payment.")
    ldc_ok = (not bad_pan and p["ldc_rate"] != "" and p["ldc_rate"] is not None and rate is not None
              and p["ldc_nature"] in (ob["nature"], y["nature"], "")
              and (not p["ldc_from"] or parse_date(p["ldc_from"]) <= on) and (not p["ldc_to"] or on <= parse_date(p["ldc_to"])))
    amt = ob["base"]
    if ldc_ok:
        room = amt if not p["ldc_limit"] else max(p["ldc_limit"] - ldc_used, 0)
        at_cert = min(amt, room)
        ob["expected"] = pct(at_cert, D(p["ldc_rate"])) + pct(amt - at_cert, rate)
        ob["rate"] = D(p["ldc_rate"]) if at_cert == amt else rate if at_cert == 0 else None
        ob["notes"].append(f"Lower deduction certificate {p['ldc_cert']} at {p['ldc_rate']}% applied to Rs {rupees(at_cert)}"
                           + (f"; Rs {rupees(amt - at_cert)} is beyond its limit." if at_cert < amt else "."))
        if ob["rate"] is None:
            ob["rate"], ob["mixed"] = D(ob["expected"]) * 100 / D(amt), True
        return ldc_used + at_cert
    ob["rate"] = rate
    ob["expected"] = pct(amt, rate) if rate is not None else 0
    return ldc_used

def allocate_deductions(obligations, txns):
    """Match deductions in the books to obligations: own voucher first, then spare amounts of the same group, oldest first."""
    left = {x["id"]: x["tds"] or 0 for x in txns}
    for ob in obligations:
        ob["cover"] = []
    def take(ob, x):
        need = ob["expected"] - sum(a for a, _ in ob["cover"])
        amt = min(need, left[x["id"]])
        if amt > 0:
            ob["cover"].append((amt, x))
            left[x["id"]] -= amt
    for ob in obligations:
        take(ob, ob["txn"])
    spare = {}
    for x in sorted((x for x in txns if left[x["id"]] > 0), key=lambda x: (x["deducted_date"] or "", x["id"])):
        spare.setdefault((x["party_code"], fy_of(trigger_date(x))), []).append(x)
    for ob in sorted(obligations, key=lambda o: (o["date"], o["txn"]["id"])):
        for x in spare.get((ob["txn"]["party_code"], ob["fy"]), []):
            if x["nature"] == ob["txn"]["nature"] or x["nature"] == "none":
                take(ob, x)
    return left

# ---------------------------------------------------------------- salary (deterministic)
def income_tax(slab, taxable_paise, age=30):
    """Annual tax with rebate, surcharge with marginal relief, and cess. Returns paise."""
    d = slab["d"]
    slabs = [list(s) for s in d["slabs"]]
    exempt = d.get("super_senior_exempt") if age >= 80 else d.get("senior_exempt") if age >= 60 else None
    if exempt:
        slabs[0][0] = exempt
        slabs = [slabs[0]] + [s for s in slabs[1:] if s[0] is None or s[0] > exempt]
    taxable = D(taxable_paise) / 100
    taxable = (taxable / 10).quantize(Decimal(1), ROUND_HALF_UP) * 10
    def on_slabs(income):
        tax, low = D(0), D(0)
        for top, rate in slabs:
            top = income if top is None else min(D(top), income)
            if top > low:
                tax += (top - low) * D(rate) / 100
                low = top
        return tax
    tax = on_slabs(taxable)
    if taxable <= d["rebate_limit"]:
        tax = max(tax - d["rebate_max"], D(0))
    elif d.get("rebate_marginal"):
        tax = min(tax, taxable - d["rebate_limit"])
    applied = [s for s in d["surcharge"] if taxable > s[0]]
    if applied:
        threshold, rate = applied[-1]
        prev_rate = applied[-2][1] if len(applied) > 1 else 0
        with_sc = tax * (100 + rate) / 100
        cap = on_slabs(D(threshold)) * (100 + prev_rate) / 100 + (taxable - threshold)
        tax = min(with_sc, cap)
    tax = tax * (100 + d["cess"]) / 100
    return int(tax.quantize(Decimal(1), ROUND_HALF_UP)) * 100

def salary_computation(store, emp, rows, fy, as_of):
    """Project annual salary tax and compare with TDS to date. rows: salary register rows of one employee in one year."""
    e, rows = emp, sorted(rows, key=lambda r: r["month"])
    on = dt.date(max(fy, 2025), 4, 1)
    slab = store.rule("slab", e["regime"], on)
    d = slab["d"]
    first, last = parse_date(rows[0]["month"]), parse_date(rows[-1]["month"])
    idx = lambda m: (m.month - 4) % 12          # April = 0
    remaining = 11 - idx(last)
    paid_gross = sum(r["gross"] for r in rows)
    projected = paid_gross + rows[-1]["gross"] * remaining
    total = projected + e["prev_salary"]
    exempt = e["exempt"] if e["regime"] == "old" else 0
    std = min(d["std"] * 100, max(total - exempt, 0))
    income = total - exempt - std + e["other_income"]
    deductions = 0
    if e["regime"] == "old":
        deductions = (min(e["ded_80c"], d["cap_80c"] * 100) + e["ded_other"] + min(e["house_interest"], d["cap_house"] * 100))
    taxable = max(income - deductions, 0)
    age = 30
    if e.get("dob"):
        b = parse_date(e["dob"], 1900)
        age = fy + 1 - b.year - ((b.month, b.day) > (3, 31))
    tax = income_tax(slab, taxable, age)
    bad_pan = not PAN_RE.match(e["pan"] or "")
    if bad_pan:
        row = store.rule("nopan", "all", on)
        tax = max(tax, pct(taxable, row["d"]["rate"] if row else 20)) if tax else 0
    months_total = idx(last) - idx(first) + 1 + remaining
    months_done = len(rows)
    for_us = max(tax - e["prev_tds"], 0)
    expected_to_date = int((D(for_us) * months_done / months_total / 100).quantize(Decimal(1), ROUND_HALF_UP)) * 100
    actual = sum(r["tds"] for r in rows)
    return dict(gross=paid_gross, projected=projected, prev_salary=e["prev_salary"], exempt=exempt, std=std,
                other_income=e["other_income"], deductions=deductions, taxable=taxable, tax=tax, prev_tds=e["prev_tds"],
                expected_to_date=expected_to_date, actual=actual, shortfall=expected_to_date - actual,
                regime=e["regime"], rule_ids=[slab["id"]], bad_pan=bad_pan, last_month=rows[-1]["month"])

# ---------------------------------------------------------------- loading helpers
def get_company(store, cid):
    c = store.one("SELECT * FROM company WHERE id=?", (cid,))
    if c:
        c["pan"], c["resp_pan"] = store.dec(c["pan"]), store.dec(c["resp_pan"])
    return c

def reveal(store, e):
    """Salary figures inside an exception explanation are stored encrypted."""
    if e and e["explanation"].startswith("enc:"):
        e["explanation"] = store.dec(e["explanation"][4:])
    return e

def load_parties(store, cid):
    out = {}
    for p in store.all("SELECT * FROM party WHERE company_id=?", (cid,)):
        p["pan_plain"] = store.dec(p["pan"])
        out[p["code"]] = p
    return out

def load_salary(store, cid):
    emps = {e["code"]: dict(json.loads(store.dec(e["data"])), code=e["code"]) for e in
            store.all("SELECT * FROM employee WHERE company_id=?", (cid,))}
    rows = [dict(json.loads(store.dec(s["data"])), emp_code=s["emp_code"], month=s["month"]) for s in
            store.all("SELECT * FROM salary WHERE company_id=? ORDER BY month", (cid,))]
    return emps, rows

def salary_deducted_on(month):
    """Salary TDS is taken to be deducted on the last day of the salary month."""
    m = parse_date(month)
    return (m.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)

def deductions(store, cid):
    """Every deduction in the books (vouchers and salary) with the challan it points to."""
    out = []
    parties = load_parties(store, cid)
    for x in store.all("SELECT * FROM txn WHERE company_id=? AND tds>0", (cid,)):
        p = parties.get(x["party_code"])
        nature = resolve_nature(x, p)
        rule = store.rule("tds", nature, trigger_date(x))
        out.append(dict(kind="txn", id=x["id"], label=x["vch_no"], party=x["party_code"], name=p["name"] if p else "",
                        pan=p["pan_plain"] if p else "", nature=nature, rule=rule["d"] if rule else None,
                        date=parse_date(x["deducted_date"]), law_date=trigger_date(x), amount=x["amount"], tds=x["tds"],
                        challan_ref=x["challan_ref"]))
    emps, rows = load_salary(store, cid)
    for i, s in enumerate(rows):
        if s["tds"] > 0:
            e = emps.get(s["emp_code"], {})
            day = salary_deducted_on(s["month"])
            rule = store.rule("tds", "salary", day)
            out.append(dict(kind="salary", id=i, label=f"Salary {s['emp_code']} {day:%b-%Y}", party=s["emp_code"],
                            name=e.get("name", ""), pan=e.get("pan", ""), nature="salary", rule=rule["d"] if rule else None,
                            date=day, law_date=day, amount=s["gross"], tds=s["tds"], challan_ref=s["challan_ref"]))
    return out

def section_text(rule_d, law_date):
    if not rule_d:
        return ""
    if law_date < NEW_ACT_FROM:
        return rule_d["old_section"]
    return f"{rule_d['new_ref']} / {rule_d['code'] or 'Form 141'} (old {rule_d['old_section']})"

def challan_usage(store, cid, deds=None):
    challans = {c["ref"]: dict(c, used=0, items=[]) for c in
                store.all("SELECT * FROM challan WHERE company_id=? ORDER BY paid_date", (cid,))}
    for d in deductions(store, cid) if deds is None else deds:
        c = challans.get(d["challan_ref"])
        if c:
            c["used"] += d["tds"]
            c["items"].append(d)
    return challans

def auto_allocate(store, cid, user):
    """Fill blank challan refs from challans of the same code and a deposit date on or after the deduction, within balance."""
    deds = deductions(store, cid)
    challans = challan_usage(store, cid, deds)
    done = 0
    for d in sorted(deds, key=lambda d: (d["date"], d["id"])):
        if d["challan_ref"] or d["kind"] != "txn" or not d["rule"]:
            continue
        codes = {d["rule"]["code"].upper(), d["rule"]["old_section"].upper()} - {""}
        for c in challans.values():
            paid = parse_date(c["paid_date"])
            month_gap = (paid.year - d["date"].year) * 12 + paid.month - d["date"].month
            if c["code"] in codes and paid >= d["date"] and 0 <= month_gap <= 1 and c["tax"] - c["used"] >= d["tds"]:
                store.run("UPDATE txn SET challan_ref=? WHERE id=?", (c["ref"], d["id"]))
                c["used"] += d["tds"]
                done += 1
                break
    store.audit(user, "auto-allocate challans", f"company {cid}: {done} voucher(s)")
    return done

# ---------------------------------------------------------------- agent 4: reconciliation
def reconcile_statements(store, cid, deds=None):
    """Match books to filed statement rows, both directions. Only quarters for which rows were imported."""
    deds = deductions(store, cid) if deds is None else deds
    rows = store.all("SELECT * FROM statement WHERE company_id=?", (cid,))
    for r in rows:
        r["pan_plain"] = store.dec(r["pan"])
        r["used"] = False
    have = {(r["form"], r["fy"], r["quarter"]) for r in rows}
    index = {}
    for r in rows:
        index.setdefault(((r["form"], r["fy"], r["quarter"]), r["pan_plain"]), []).append(r)
    out, candidates = [], []
    for d in deds:
        form, fy, q = return_slot(store, d)
        if form and (form, fy, q) in have:
            candidates.append((d, (form, fy, q)))
    matched = set()
    for exact in (True, False):
        for i, (d, slot) in enumerate(candidates):
            if i in matched:
                continue
            for r in index.get((slot, d["pan"]), []):
                if r["used"]:
                    continue
                same = r["tds"] == d["tds"] and r["amount"] == d["amount"]
                near = r["date"] == iso(d["date"]) or r["amount"] == d["amount"]
                if (exact and same) or (not exact and near):
                    r["used"] = True
                    matched.add(i)
                    out.append(dict(status="Matched" if same else "Amount mismatch", books=d, row=r, slot=slot))
                    break
    out += [dict(status="In books, not in statement", books=d, row=None, slot=s)
            for i, (d, s) in enumerate(candidates) if i not in matched]
    out += [dict(status="In statement, not in books", books=None, row=r, slot=(r["form"], r["fy"], r["quarter"]))
            for r in rows if not r["used"]]
    return out

def return_slot(store, d):
    """(form, year, quarter) in which a deduction is reported. Form is None for property (Form 141 / 26QB)."""
    if d["rule"] and d["rule"].get("form141"):
        return None, None, None
    fy = fy_of(d["date"])
    q = quarter_of(d["date"])
    if d["law_date"] < NEW_ACT_FROM and d["date"] >= NEW_ACT_FROM:
        fy, q = fy_of(d["law_date"]), 4
    forms = forms_for(store, fy)
    kind = "salary" if d["nature"] == "salary" else "nonresident" if str(d["nature"]).startswith("nr_") else "resident"
    return forms[kind], fy, q

def tb_reconciliation(store, cid):
    out = []
    for t in store.all("SELECT * FROM tb WHERE company_id=? ORDER BY fy, ledger", (cid,)):
        books = 0
        for x in store.all("SELECT * FROM txn WHERE company_id=? AND lower(ledger)=lower(?)", (cid, t["ledger"])):
            d = parse_date(x["credit_date"] or x["paid_date"])
            if fy_of(d) == t["fy"] and x["vch_type"] != "advance":
                books += x["amount"]
        out.append(dict(fy=t["fy"], ledger=t["ledger"], tb=t["amount"], books=books, diff=t["amount"] - books))
    return out

# ---------------------------------------------------------------- agent 5: compliance review
ACTIONS = {
 "NOT_DEDUCTED": "Deduct now (or recover from the payee) and deposit with interest.",
 "THRESHOLD_CROSSED": "Deduct catch-up TDS on all amounts of the year and deposit with interest.",
 "SHORT_DEDUCTED": "Deduct the balance and deposit with interest.",
 "EXCESS_DEDUCTED": "Check the calculation; adjust against a later deduction or let the payee claim credit.",
 "WRONG_CODE_OR_RATE": "Correct the section/code or rate before filing; revise the statement and challan if already filed.",
 "LATE_DEDUCTION": "Pay interest for the delay.",
 "LATE_DEPOSIT": "Pay interest for late deposit.",
 "NOT_DEPOSITED": "Deposit immediately with interest.",
 "PAN_MISSING": "Obtain PAN; until then deduct at the higher rate.",
 "PAN_INVALID": "Get the correct PAN verified; until then deduct at the higher rate.",
 "PAN_INOPERATIVE": "Ask the payee to make the PAN operative; deduct at the higher rate.",
 "CREDIT_NOTE_UNLINKED": "Link the credit note to the voucher it reverses.",
 "CHALLAN_UNMATCHED": "Import the challan or correct the reference.",
 "CHALLAN_OVERUSED": "Deposit the shortfall or move deductions to another challan.",
 "CHALLAN_UNUSED": "Map the unused balance to its deductions.",
 "NOT_IN_STATEMENT": "File a correction statement to add the deduction.",
 "NOT_IN_BOOKS": "Trace the statement row; correct the books or the statement.",
 "STATEMENT_MISMATCH": "Correct the statement or the books so both agree.",
 "SALARY_SHORTFALL": "Recover the shortfall over the remaining salary months.",
 "TB_MISMATCH": "Find the missing or extra vouchers before relying on the results.",
 "NEEDS_REVIEW": "Confirm the nature of payment in the review queue.",
}
STATUSES = ["Open", "In progress", "Accepted risk", "Resolved", "Not an exception"]

def analyse(store, cid, as_of=None, user="system"):
    """Recompute every exception for a company. Reviewer status, owner and notes are kept."""
    as_of = as_of or dt.date.today()
    company = get_company(store, cid)
    parties = load_parties(store, cid)
    txns = store.all("SELECT * FROM txn WHERE company_id=? ORDER BY id", (cid,))
    found = {}

    def add(key, type_, subject, risk=None, txn=None, date=None, section="", expected=0, actual=0, interest=0,
            rule_ids=(), explanation="", action=None):
        diff = expected - actual
        if risk is None:
            money = abs(diff) + interest
            risk = "High" if money >= 1000000 else "Medium" if money >= 100000 else "Low"
        date = date or (trigger_date(txn) if txn else as_of)
        found[key] = dict(company_id=cid, key=key, type=type_, risk=risk, txn_id=txn["id"] if txn else None, subject=subject,
                          fy=fy_of(date), exc_date=iso(date), section=section, expected=expected, actual=actual, diff=diff,
                          interest=interest, rule_ids=json.dumps(sorted(set(rule_ids))), explanation=explanation,
                          action=action or ACTIONS.get(type_, "Review."))

    def who(x):
        p = parties.get(x["party_code"])
        return f"{x['vch_no']} - {p['name'] if p else x['party_code'] or 'no party'}"

    def challan_date(ref):
        c = store.one("SELECT paid_date FROM challan WHERE company_id=? AND ref=?", (cid, ref)) if ref else None
        return parse_date(c["paid_date"]) if c else None

    threshold = store.rule("review", "classify", as_of)["d"]["min_confidence"]
    for x in txns:
        if (x["confidence"] or 0) < threshold:
            add(f"review|{x['id']}", "NEEDS_REVIEW", who(x), risk="Low", txn=x,
                explanation=f"Suggested '{NATURES.get(x['nature'], x['nature'])}' with confidence {x['confidence']:.0%}. {x['reason']}.")

    obligations, problems = liabilities(store, company, txns, parties)
    for type_, x, why in problems:
        add(f"{type_}|{x['id']}", type_, who(x), risk="Medium", txn=x, explanation=why)
    spare = allocate_deductions(obligations, txns)

    per_txn = {}
    for ob in obligations:
        per_txn.setdefault(ob["txn"]["id"], []).append(ob)
    for tid, obs in per_txn.items():
        ob = obs[0]
        x, r = ob["txn"], ob["rule"]["d"]
        expected = sum(o["expected"] for o in obs)
        cover = [c for o in obs for c in o["cover"]]
        actual = sum(a for a, _ in cover)
        law_date = trigger_date(x)
        section = section_text(r, law_date)
        ir = store.rule("interest", "tds", law_date)
        ids = [i for o in obs for i in o["rule_ids"]] + [ir["id"]]
        notes = " ".join(n for o in obs for n in o["notes"])
        basis = f"{r['label']}: Rs {rupees(sum(o['base'] for o in obs))} liable, expected TDS Rs {rupees(expected)}. {notes}".strip()
        common = dict(txn=x, section=section, rule_ids=ids, subject=who(x))
        # interest for deducting late, on what was covered and on what is still missing
        late_int, late_dates = 0, []
        for o in obs:
            for amt, src in o["cover"]:
                ded = parse_date(src["deducted_date"])
                m = months_or_part(o["date"], ded)
                if m:
                    late_int += pct(amt, D(ir["d"]["late_deduct"]) * m)
                    late_dates.append(ded)
        short = expected - actual
        if short > 0:
            accr = sum(pct(o["expected"] - sum(a for a, _ in o["cover"]),
                           D(ir["d"]["late_deduct"]) * months_or_part(o["date"], as_of)) for o in obs)
            crossed = any(o["crossed"] for o in obs)
            type_ = "SHORT_DEDUCTED" if actual else "THRESHOLD_CROSSED" if crossed else "NOT_DEDUCTED"
            add(f"{type_}|{tid}", type_, expected=expected, actual=actual, interest=accr,
                explanation=basis + f" Interest to {as_of:%d-%m-%Y} on Rs {rupees(short)}. Penalty exposure: review.", **common)
        if late_int:
            add(f"LATE_DEDUCTION|{tid}", "LATE_DEDUCTION", expected=expected, actual=expected, interest=late_int,
                risk="Medium" if late_int >= 10000 else "Low",
                explanation=f"Deductible on {min(o['date'] for o in obs):%d-%m-%Y}, deducted on {max(late_dates):%d-%m-%Y}. {notes}", **common)
    # voucher-level checks on what the books actually did
    obligated = {tid: obs for tid, obs in per_txn.items()}
    for x in txns:
        p = parties.get(x["party_code"])
        nature = resolve_nature(x, p)
        rule = store.rule("tds", nature, trigger_date(x))
        obs = obligated.get(x["id"])
        section = section_text(rule["d"], trigger_date(x)) if rule else ""
        ids = [rule["id"]] if rule else []
        if obs and obs[0]["pan_issue"]:
            add(f"{obs[0]['pan_issue']}|{x['id']}", obs[0]["pan_issue"], who(x), risk="High", txn=x, section=section,
                rule_ids=obs[0]["rule_ids"], explanation=f"{p['name']}: {obs[0]['pan_issue'].replace('_', ' ').lower()} on a liable payment.")
        if spare.get(x["id"], 0) > 0:
            add(f"EXCESS_DEDUCTED|{x['id']}", "EXCESS_DEDUCTED", who(x), txn=x, section=section, rule_ids=ids,
                expected=x["tds"] - spare[x["id"]], actual=x["tds"],
                explanation=f"Rs {rupees(spare[x['id']])} was deducted beyond what the rules require.")
        if not x["tds"]:
            continue
        if rule:
            r, issues = rule["d"], []
            law_new = trigger_date(x) >= NEW_ACT_FROM
            right = r["code"] if law_new else r["old_section"]
            used = x["code_used"]
            plain = lambda v: v.upper().replace(" ", "").split("(")[0]
            if used and right and plain(used) != plain(right):
                issues.append(f"section/code used {used}, expected {right}" + (f" (old {r['old_section']})" if law_new else ""))
            if x["rate_used"] and obs and not any(o.get("mixed") for o in obs) and D(x["rate_used"]) != obs[0]["rate"]:
                issues.append(f"rate used {x['rate_used']}%, expected {obs[0]['rate'].normalize():f}%")
            if issues:
                add(f"WRONG_CODE_OR_RATE|{x['id']}", "WRONG_CODE_OR_RATE", who(x), txn=x, section=section, rule_ids=ids, risk="Medium",
                    explanation="In the books: " + "; ".join(issues) + ".")
    # deposits
    deds = deductions(store, cid)
    by_id = {t["id"]: t for t in txns}
    for d in deds:
        x = by_id.get(d["id"]) if d["kind"] == "txn" else None
        ident = f"{d['kind']}|{d['party']}|{iso(d['date'])}|{d['label']}|{d['id'] if x else ''}"
        subject = f"{d['label']} - {d['name'] or d['party']}"
        section = section_text(d["rule"], d["law_date"])
        ir = store.rule("interest", "tds", d["law_date"])
        due = due_deposit(store, d["date"], company)
        dr = store.rule("due_deposit", "government" if company["deductor_type"] == "government" else "other", d["date"])
        ids = [r["id"] for r in (ir, dr) if r]
        if not ir:
            add(f"NO_RULE|{ident}", "NO_RULE", subject, date=d["law_date"], txn=x, risk="Medium",
                explanation=f"No rule rows cover a deduction for {d['law_date']:%d-%m-%Y}; deposit and interest were not checked.")
            continue
        paid = challan_date(d["challan_ref"])
        common = dict(subject=subject, txn=x, date=d["law_date"], section=section, rule_ids=ids, expected=d["tds"])
        if d["challan_ref"] and not paid:
            add(f"CHALLAN_UNMATCHED|{ident}", "CHALLAN_UNMATCHED", actual=0, risk="Medium",
                explanation=f"Challan '{d['challan_ref']}' is referred to but not imported.", **common)
        if paid and paid < d["date"] and (paid.year, paid.month) != (d["date"].year, d["date"].month):
            add(f"CHALLAN_UNMATCHED|{ident}", "CHALLAN_UNMATCHED", actual=0, risk="Medium",
                explanation=f"Challan dated {paid:%d-%m-%Y} is earlier than the deduction on {d['date']:%d-%m-%Y}.", **common)
        rate = D(ir["d"]["late_deposit"])
        if paid and paid > due:
            add(f"LATE_DEPOSIT|{ident}", "LATE_DEPOSIT", actual=d["tds"], interest=pct(d["tds"], rate * months_or_part(d["date"], paid)),
                explanation=f"Deducted {d['date']:%d-%m-%Y}, due {due:%d-%m-%Y}, deposited {paid:%d-%m-%Y}.", **common)
        elif not paid and as_of > due:
            add(f"NOT_DEPOSITED|{ident}", "NOT_DEPOSITED", actual=0, interest=pct(d["tds"], rate * months_or_part(d["date"], as_of)),
                explanation=f"Deducted {d['date']:%d-%m-%Y}, was due {due:%d-%m-%Y}, no challan matched.", **common)
    for c in challan_usage(store, cid, deds).values():
        day = parse_date(c["paid_date"])
        if c["used"] > c["tax"]:
            add(f"CHALLAN_OVERUSED|{c['ref']}", "CHALLAN_OVERUSED", f"Challan {c['ref']}", date=day,
                expected=c["used"], actual=c["tax"], explanation=f"Deductions of Rs {rupees(c['used'])} are mapped to a challan of Rs {rupees(c['tax'])}.")
        elif c["used"] < c["tax"]:
            add(f"CHALLAN_UNUSED|{c['ref']}", "CHALLAN_UNUSED", f"Challan {c['ref']}", date=day, risk="Low",
                expected=c["tax"], actual=c["used"], explanation=f"Rs {rupees(c['tax'] - c['used'])} of this challan is not mapped to any deduction.")
    # books vs statements
    for n, m in enumerate(reconcile_statements(store, cid, deds)):
        if m["status"] == "Matched":
            continue
        form, fy, q = m["slot"]
        date = dt.date(fy if q < 4 else fy + 1, (4, 7, 10, 1)[q - 1], 1)
        d, r = m["books"], m["row"]
        type_ = {"In books, not in statement": "NOT_IN_STATEMENT", "In statement, not in books": "NOT_IN_BOOKS"}.get(m["status"], "STATEMENT_MISMATCH")
        subject = f"Form {form} {fy_label(fy)} Q{q}: " + (f"{d['label']} - {d['name']}" if d else mask_pan(r["pan_plain"]))
        ident = f"{d['label']}|{d['party']}|{iso(d['date'])}" if d else f"{mask_pan(r['pan_plain'])}|{r['date']}|{r['amount']}|{r['tds']}|{n}"
        add(f"{type_}|{form}|{fy}|{q}|{ident}", type_, subject, date=date, expected=d["tds"] if d else 0, actual=r["tds"] if r else 0,
            explanation=f"{m['status']}. Books TDS Rs {rupees(d['tds'] if d else 0)}; statement TDS Rs {rupees(r['tds'] if r else 0)}.")
    # salary
    emps, rows = load_salary(store, cid)
    byemp = {}
    for s in rows:
        byemp.setdefault((s["emp_code"], fy_of(parse_date(s["month"]))), []).append(s)
    for (code, fy), srows in byemp.items():
        if code not in emps:
            add(f"NO_PARTY|salary|{code}|{fy}", "NO_PARTY", f"Employee {code}", date=parse_date(srows[0]["month"]),
                explanation="Salary register has an employee who is not in the employee list.", risk="Medium")
            continue
        if fy < 2025:
            add(f"NO_RULE|salary|{code}|{fy}", "NO_RULE", f"{code} - {emps[code]['name']}", date=parse_date(srows[0]["month"]),
                risk="Medium", explanation=f"No salary rules are loaded for {fy_label(fy)}; this year was not checked.")
            continue
        c = salary_computation(store, emps[code], srows, fy, as_of)
        day = parse_date(c["last_month"])
        rule = store.rule("tds", "salary", day)
        if c["shortfall"] > 100:
            add(f"SALARY_SHORTFALL|{code}|{fy}", "SALARY_SHORTFALL", f"{code} - {emps[code]['name']}", date=day,
                section=section_text(rule["d"], day), expected=c["expected_to_date"], actual=c["actual"],
                rule_ids=c["rule_ids"] + [rule["id"]],
                explanation="enc:" + store.enc(
                    f"{c['regime'].title()} regime: projected taxable income Rs {rupees(c['taxable'])}, annual tax Rs {rupees(c['tax'])}. "
                    f"TDS due up to {day:%b-%Y} is Rs {rupees(c['expected_to_date'])}."))
        if c["bad_pan"] and c["tax"]:
            add(f"PAN_MISSING|emp|{code}|{fy}", "PAN_MISSING", f"{code} - {emps[code]['name']}", date=day, risk="High",
                explanation="Employee PAN is missing or invalid.")
    for t in tb_reconciliation(store, cid):
        if t["diff"]:
            add(f"TB_MISMATCH|{t['fy']}|{t['ledger']}", "TB_MISMATCH", f"Ledger {t['ledger']}", date=dt.date(t["fy"] + 1, 3, 31),
                expected=t["tb"], actual=t["books"], risk="Medium",
                explanation=f"Trial balance Rs {rupees(t['tb'])} vs imported vouchers Rs {rupees(t['books'])}. (Amounts, not TDS.)")

    old = {e["key"]: e for e in store.all("SELECT * FROM exc WHERE company_id=?", (cid,))}
    for key, e in found.items():
        if key in old:
            store.run(f"UPDATE exc SET {','.join(c + '=?' for c in e)} WHERE id=?", (*e.values(), old[key]["id"]))
        else:
            store.insert("exc", **e)
    for key, e in old.items():
        if key not in found:
            if e["note"] or e["owner"] or e["status"] not in ("Open", "Cleared"):
                store.run("UPDATE exc SET status='Cleared', diff=0, interest=0 WHERE id=?", (e["id"],))
            else:
                store.run("DELETE FROM exc WHERE id=?", (e["id"],))
    store.audit(user, "analyse", f"company {cid} as of {iso(as_of)}: {len(found)} exception(s)")
    store.commit()
    return len(found)

def open_exceptions(store, cid, fy=None):
    sql = "SELECT * FROM exc WHERE company_id=? AND status IN ('Open','In progress','Accepted risk')"
    args = [cid]
    if fy is not None:
        sql += " AND fy=?"
        args.append(fy)
    rows = store.all(sql + " ORDER BY CASE risk WHEN 'High' THEN 0 WHEN 'Medium' THEN 1 ELSE 2 END, interest+abs(diff) DESC", args)
    return [reveal(store, e) for e in rows]

SHORTFALL_TYPES = ("NOT_DEDUCTED", "THRESHOLD_CROSSED", "SHORT_DEDUCTED", "SALARY_SHORTFALL", "NOT_DEPOSITED", "CHALLAN_OVERUSED")

def exposure(excs):
    """Money at risk, without counting one rupee twice: TDS not deducted or not deposited, plus interest."""
    tds = sum(max(e["diff"], 0) for e in excs if e["type"] in SHORTFALL_TYPES)
    return tds, sum(e["interest"] for e in excs)

def unverified_rules(store, ids):
    if not ids:
        return []
    q = ",".join("?" * len(ids))
    return store.all(f"SELECT * FROM rules WHERE id IN ({q}) AND coalesce(verified_by,'')=''", list(ids))

# ---------------------------------------------------------------- agent 6: return preparation
def build_return(store, cid, form, fy, quarter):
    """Rows (each traceable to the books), pre-check errors (block approval) and warnings."""
    company = get_company(store, cid)
    deds = deductions(store, cid)
    challans = challan_usage(store, cid, deds)
    rows, errors, warns = [], [], []
    if not TAN_RE.match((company["tan"] or "").upper()):
        errors.append("Company TAN is missing or invalid (format AAAA99999A).")
    if not PAN_RE.match((company["pan"] or "").upper()):
        errors.append("Company PAN is missing or invalid.")
    for f, label in (("address", "address"), ("resp_name", "responsible person name"),
                     ("resp_designation", "responsible person designation"), ("resp_pan", "responsible person PAN"), ("email", "email")):
        if not company[f]:
            errors.append(f"Company {label} is blank.")
    for d in deds:
        if return_slot(store, d) != (form, fy, quarter):
            continue
        rule = d["rule"]
        code = (rule["code"] if d["law_date"] >= NEW_ACT_FROM else rule["old_section"]) if rule else ""
        c = challans.get(d["challan_ref"])
        rows.append(dict(source=d["label"], party=d["party"], name=d["name"], pan=d["pan"], code=code,
                         old_section=rule["old_section"] if rule else "", date=iso(d["date"]), amount=d["amount"], tds=d["tds"],
                         rate=round(float(D(d["tds"]) * 100 / D(d["amount"])), 3) if d["amount"] else 0,
                         challan=d["challan_ref"], bsr=c["bsr"] if c else "", serial=c["serial"] if c else "",
                         challan_date=c["paid_date"] if c else ""))
        where = f"{d['label']} ({d['name'] or d['party']})"
        if not PAN_RE.match(d["pan"] or ""):
            if d["pan"]:
                errors.append(f"{where}: PAN format is invalid.")
            else:
                errors.append(f"{where}: PAN is missing.")
        if not code:
            errors.append(f"{where}: no section or payment code in the rule table.")
        if not d["challan_ref"]:
            errors.append(f"{where}: no challan allocated.")
        elif not c:
            errors.append(f"{where}: challan {d['challan_ref']} not found.")
        elif not (c["bsr"] and c["serial"]):
            errors.append(f"{where}: challan {c['ref']} has no BSR code or serial number.")
        if d["law_date"] < NEW_ACT_FROM <= d["date"]:
            warns.append(f"{where}: 1961-Act liability deducted after 31-03-2026; placed in Q4 of 2025-26 - confirm.")
    for ref in sorted({r["challan"] for r in rows if r["challan"] in challans}):
        c = challans[ref]
        if c["used"] > c["tax"]:
            errors.append(f"Challan {ref}: deductions Rs {rupees(c['used'])} exceed challan tax Rs {rupees(c['tax'])}.")
    if not rows:
        errors.append("No deductions fall in this form and quarter.")
    review = [e for e in open_exceptions(store, cid) if e["type"] == "NEEDS_REVIEW"
              and fy_of(parse_date(e["exc_date"])) == fy and quarter_of(parse_date(e["exc_date"])) == quarter]
    if review:
        warns.append(f"{len(review)} transaction(s) of this quarter are still in the review queue.")
    used_rules = {r["id"] for d in deds if return_slot(store, d) == (form, fy, quarter)
                  for r in [store.rule("tds", d["nature"], d["law_date"])] if r}
    unchecked = len(unverified_rules(store, used_rules))
    if unchecked:
        warns.append(f"{unchecked} rule row(s) behind the codes in this statement are unverified.")
    warns.append("Payments on which no TDS was deducted because of a certificate or declaration are not listed; add them in the utility.")
    rows.sort(key=lambda r: (r["challan"] or "", r["date"], r["source"]))
    totals = dict(count=len(rows), amount=sum(r["amount"] for r in rows), tds=sum(r["tds"] for r in rows),
                  challan_tax=sum(challans[x]["tax"] for x in {r["challan"] for r in rows} if x in challans))
    return dict(company={k: company[k] for k in ("name", "tan", "pan", "address", "resp_name", "resp_designation")},
                form=form, fy=fy, quarter=quarter, rows=rows, errors=errors, warnings=warns, totals=totals)

def approve_return(store, cid, form, fy, quarter, user):
    r = build_return(store, cid, form, fy, quarter)
    if r["errors"]:
        raise ValueError("Pre-checks have errors; fix them before approval.")
    snap = json.dumps(r, sort_keys=True)
    version = (store.one("SELECT max(version) v FROM ret WHERE company_id=? AND form=? AND fy=? AND quarter=?",
                         (cid, form, fy, quarter))["v"] or 0) + 1
    rid = store.insert("ret", company_id=cid, form=form, fy=fy, quarter=quarter, version=version, status="Approved",
                       snapshot=store.enc(snap), sha=hashlib.sha256(snap.encode()).hexdigest(), approved_by=user,
                       approved_at=dt.datetime.now().isoformat(timespec="seconds"))
    store.audit(user, "approve return", f"company {cid} {form} {fy_label(fy)} Q{quarter} v{version}")
    return rid

def export_block_reason(store, form, fy, quarter):
    return (f"The official text file for Form {form} is not generated: the Protean file-format document for this form and quarter "
            f"has not been supplied, and field positions must not be guessed. After export support is added, validate with "
            f"FVU {forms_for(store, fy)['fvu']} and the CSI file.")

# ---------------------------------------------------------------- Excel helpers
def sheet(wb, title, headers, rows, money=()):
    ws = wb.create_sheet(title[:31])
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E79")
    for row in rows:
        out = []
        for i, v in enumerate(row):
            if headers[i] in money and v is not None and v != "":
                v = v / 100
            elif isinstance(v, str):
                v = re.sub(r"[\x00-\x08\x0b-\x1f]", "", v)
            out.append(v)
        ws.append(out)
        for cell, h in zip(ws[ws.max_row], headers):
            if h in money:
                cell.number_format = "#,##0.00"
            elif isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"           # imported text must never run as a formula
    for i, h in enumerate(headers):
        col = ws.column_dimensions[ws.cell(1, i + 1).column_letter]
        col.width = 60 if h in ("Explanation", "Suggested action", "Note", "Detail") else 30 if h in ("Subject", "Name", "Section") else 16
    ws.freeze_panes = "A2"
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    return ws

def workbook_bytes(wb):
    if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb["Sheet"]
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()

def return_workbook(snapshot, full_pan):
    wb = Workbook()
    c, t = snapshot["company"], snapshot["totals"]
    sheet(wb, "Statement", ["Item", "Value"], [
        ["Form", snapshot["form"]], ["Year", fy_label(snapshot["fy"])], ["Quarter", f"Q{snapshot['quarter']}"],
        ["Deductor", c["name"]], ["TAN", c["tan"]], ["Deductor PAN", c["pan"] if full_pan else mask_pan(c["pan"])],
        ["Address", c["address"]], ["Responsible person", f"{c['resp_name']}, {c['resp_designation']}"],
        ["Deductee rows", t["count"]], ["Total amount", t["amount"] / 100], ["Total TDS", t["tds"] / 100],
        ["Challan tax", t["challan_tax"] / 100], ["Note", "Working copy only. This is not the FVU text file."]])
    heads = ["Source voucher", "Party code", "Name", "PAN", "Code", "Old section", "Deduction date", "Amount", "TDS",
             "Effective rate %", "Challan ref", "BSR", "Serial", "Challan date"]
    sheet(wb, "Deductees", heads, [[r["source"], r["party"], r["name"], r["pan"] if full_pan else mask_pan(r["pan"]), r["code"],
          r["old_section"], dmy(r["date"]), r["amount"], r["tds"], r["rate"], r["challan"], r["bsr"], r["serial"], dmy(r["challan_date"])]
          for r in snapshot["rows"]], money=("Amount", "TDS"))
    return workbook_bytes(wb)

# ---------------------------------------------------------------- reports
def report_data(store, cid, fy, as_of):
    company = get_company(store, cid)
    excs = open_exceptions(store, cid, fy)
    deds = [d for d in deductions(store, cid) if fy_of(d["law_date"]) == fy]
    sections, months, parties = {}, {}, {}
    for d in deds:
        s = sections.setdefault(section_text(d["rule"], d["law_date"]) or "Unmapped", [0, 0, 0, 0])
        p = parties.setdefault((d["party"], d["name"]), [0, 0, 0, 0])
        for row in (s, p):
            row[0] += d["amount"]
            row[1] += d["tds"]
    for e in excs:
        tds, interest = exposure([e])
        s = sections.setdefault(e["section"] or "Not section-specific", [0, 0, 0, 0])
        m = months.setdefault(e["exc_date"][:7], [0, 0, 0])
        s[2] += tds
        s[3] += interest
        m[0] += 1
        m[1] += tds
        m[2] += interest
    for e in excs:
        if e["txn_id"]:
            x = store.one("SELECT party_code FROM txn WHERE id=?", (e["txn_id"],))
            key = next((k for k in parties if k[0] == x["party_code"]), None) if x else None
            if x and not key:
                p = store.one("SELECT name FROM party WHERE company_id=? AND code=?", (cid, x["party_code"]))
                key = (x["party_code"], p["name"] if p else "")
            if key:
                tds, interest = exposure([e])
                row = parties.setdefault(key, [0, 0, 0, 0])
                row[2] += tds
                row[3] += interest
    fees = []
    forms = forms_for(store, fy)
    for q in (1, 2, 3, 4):
        due = statement_due(store, fy, q)
        for kind in ("salary", "resident", "nonresident"):
            form = forms[kind]
            tds = sum(d["tds"] for d in deds if return_slot(store, d) == (form, fy, q))
            filed = store.one("SELECT filed_date FROM ret WHERE company_id=? AND form=? AND fy=? AND quarter=? AND filed_date<>''"
                              " ORDER BY version LIMIT 1", (cid, form, fy, q))
            on = parse_date(filed["filed_date"]) if filed else None
            if not tds and not filed:
                continue
            fee = late_fee(store, due, on or as_of, tds)
            status = f"Filed {on:%d-%m-%Y}" if on else ("Overdue - not recorded as filed" if as_of > due else "Not yet due")
            fees.append([form, f"Q{q}", dmy(iso(due)), status, tds, fee])
    rec = [m for m in reconcile_statements(store, cid) if m["slot"][1] == fy]
    ids = {i for e in excs for i in json.loads(e["rule_ids"] or "[]")}
    ids |= {r["id"] for r in (store.rule("tds", d["nature"], d["law_date"]) for d in deds) if r}
    ids |= {r["id"] for r in (store.rule(k, key, dt.date(max(fy, 2025), 4, 1)) for k, key in
            (("forms", "all"), ("due_statement", "all"), ("fee", "late_statement"))) if r}
    tds, interest = exposure(excs)
    return dict(company=company, fy=fy, as_of=as_of, excs=excs, sections=sections, months=months, parties=parties, fees=fees,
                rec=rec, unverified=unverified_rules(store, ids), tds_exposure=tds, interest=interest,
                fee_total=sum(f[5] for f in fees), deducted=sum(d["tds"] for d in deds),
                challans=[c for c in challan_usage(store, cid).values() if fy_of(parse_date(c["paid_date"])) in (fy, fy + 1)],
                tb=[t for t in tb_reconciliation(store, cid) if t["fy"] == fy])

ASSUMPTIONS = [
 "Law and rule rows are chosen by the earlier of credit date and payment date.",
 "Interest counts every calendar month or part of a month; TDS and interest are rounded to the nearest rupee.",
 "Salary TDS is treated as deducted on the last day of the salary month; the annual salary is projected from the latest month.",
 "The amount imported is the value excluding GST, and GST is shown separately on the invoice.",
 "Interest on undeducted amounts runs to the report date. Penalties are not calculated; review each case.",
 "Surcharge on non-resident payments is not computed. The transporter exemption under contractor payments is not handled.",
 "No interest is computed on a salary shortfall or an over-used challan; work it out after confirming the facts.",
 "TDS periods before 1 April 2025 have no rule rows and are listed for manual review.",
]

def risk_excel(data):
    wb = Workbook()
    d = data
    sheet(wb, "Summary", ["Item", "Value"], [["Company", d["company"]["name"]], ["TAN", d["company"]["tan"]],
        ["Year", fy_label(d["fy"])], ["As of", dmy(iso(d["as_of"]))], ["Open exceptions", len(d["excs"])],
        ["High risk", sum(e["risk"] == "High" for e in d["excs"])], ["TDS not deducted / not deposited", d["tds_exposure"] / 100],
        ["Interest exposure", d["interest"] / 100], ["Late statement fee", d["fee_total"] / 100], ["TDS deducted in books", d["deducted"] / 100]])
    sheet(wb, "By section", ["Section", "Amount paid", "TDS deducted", "TDS at risk", "Interest"],
          [[k, *v] for k, v in sorted(d["sections"].items())], money=("Amount paid", "TDS deducted", "TDS at risk", "Interest"))
    sheet(wb, "By month", ["Month", "Exceptions", "TDS at risk", "Interest"], [[k, *v] for k, v in sorted(d["months"].items())],
          money=("TDS at risk", "Interest"))
    sheet(wb, "By party", ["Party code", "Name", "Amount paid", "TDS deducted", "TDS at risk", "Interest"],
          [[*k, *v] for k, v in sorted(d["parties"].items())], money=("Amount paid", "TDS deducted", "TDS at risk", "Interest"))
    heads = ["Risk", "Type", "Subject", "Date", "Section", "Expected", "Actual", "Difference", "Interest", "Status", "Owner",
             "Explanation", "Suggested action", "Note", "Rule rows"]
    sheet(wb, "Exceptions", heads, [[e["risk"], e["type"], e["subject"], dmy(e["exc_date"]), e["section"], e["expected"], e["actual"],
          e["diff"], e["interest"], e["status"], e["owner"], e["explanation"], e["action"], e["note"],
          ", ".join(map(str, json.loads(e["rule_ids"] or "[]")))] for e in d["excs"]], money=("Expected", "Actual", "Difference", "Interest"))
    sheet(wb, "Statement recon", ["Form", "Quarter", "Status", "Voucher", "Books TDS", "Statement TDS"],
          [[m["slot"][0], m["slot"][2], m["status"], m["books"]["label"] if m["books"] else "", m["books"]["tds"] if m["books"] else 0,
            m["row"]["tds"] if m["row"] else 0] for m in d["rec"]], money=("Books TDS", "Statement TDS"))
    sheet(wb, "Challans", ["Challan ref", "Deposit date", "Code", "Tax", "Mapped", "Balance"],
          [[c["ref"], dmy(c["paid_date"]), c["code"], c["tax"], c["used"], c["tax"] - c["used"]] for c in d["challans"]],
          money=("Tax", "Mapped", "Balance"))
    sheet(wb, "Books vs TB", ["Ledger", "Trial balance", "Vouchers", "Difference"],
          [[t["ledger"], t["tb"], t["books"], t["diff"]] for t in d["tb"]], money=("Trial balance", "Vouchers", "Difference"))
    sheet(wb, "Statement fees", ["Form", "Quarter", "Due date", "Status", "TDS", "Late fee"], d["fees"], money=("TDS", "Late fee"))
    sheet(wb, "Unverified rules", ["Row", "Kind", "Key", "From", "Legal reference", "Source", "Note"],
          [[r["id"], r["kind"], r["key"], r["eff_from"], r["legal_ref"], r["source"], r["note"]] for r in d["unverified"]])
    sheet(wb, "Assumptions", ["Detail"], [[a] for a in ASSUMPTIONS] + [[""], ["Reviewer name:"], ["Signature:"], ["Date:"]])
    return workbook_bytes(wb)

def risk_pdf(data):
    d, st = data, getSampleStyleSheet()
    small = st["BodyText"].clone("s", fontSize=7, leading=9)
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=28,
                            title="TDS compliance risk report")
    def esc(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    def table(head, rows, widths):
        if not rows:
            return Paragraph("None.", st["BodyText"])
        t = LongTable([[Paragraph("<b>%s</b>" % esc(h), small) for h in head]] +
                      [[Paragraph(esc(c), small) for c in r] for r in rows], colWidths=widths, repeatRows=1)
        t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.25, colors.grey), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E2F3")),
                               ("VALIGN", (0, 0), (-1, -1), "TOP")]))
        return t
    h = lambda s: Paragraph(s, st["Heading2"])
    flow = [Paragraph("TDS compliance risk report", st["Title"]),
            Paragraph(esc(f"{d['company']['name']} - TAN {d['company']['tan']} - year {fy_label(d['fy'])} - as of {d['as_of']:%d-%m-%Y}"), st["BodyText"]),
            h("Executive summary"),
            Paragraph(f"{len(d['excs'])} open exceptions, of which {sum(e['risk'] == 'High' for e in d['excs'])} are high risk. "
                      f"TDS not deducted or not deposited: Rs {rupees(d['tds_exposure'])}. Interest: Rs {rupees(d['interest'])}. "
                      f"Late statement fee: Rs {rupees(d['fee_total'])}. TDS deducted in the books: Rs {rupees(d['deducted'])}. "
                      "Penalty exposure needs professional review and is not quantified.", st["BodyText"])]
    if d["unverified"]:
        flow.append(Paragraph(f"<font color='red'><b>Warning: {len(d['unverified'])} rule rows used here are unverified.</b></font>", st["BodyText"]))
    flow += [h("Exposure by section"), table(["Section", "Amount paid", "TDS deducted", "TDS at risk", "Interest"],
                 [[k, *map(rupees, v)] for k, v in sorted(d["sections"].items())], [260, 100, 100, 100, 90]),
             h("Exposure by month"), table(["Month", "Exceptions", "TDS at risk", "Interest"],
                 [[k, v[0], rupees(v[1]), rupees(v[2])] for k, v in sorted(d["months"].items())], [100, 80, 120, 120]),
             h("Exceptions"), table(["Risk", "Type", "Subject", "Difference", "Interest", "Explanation and action"],
                 [[e["risk"], e["type"].replace("_", " "), e["subject"], rupees(e["diff"]), rupees(e["interest"]),
                   f"{e['explanation'][:1200]} Action: {e['action']}"] for e in d["excs"]], [40, 90, 130, 65, 55, 405]),
             h("Reconciliation results"), table(["Form", "Quarter", "Status", "Rows", "Books TDS", "Statement TDS"],
                 recon_summary(d["rec"]), [60, 60, 200, 50, 100, 100]),
             Spacer(1, 6), table(["Challan", "Deposited", "Tax", "Mapped", "Balance"],
                 [[c["ref"], dmy(c["paid_date"]), rupees(c["tax"]), rupees(c["used"]), rupees(c["tax"] - c["used"])] for c in d["challans"]],
                 [140, 90, 100, 100, 100]),
             h("Assumptions")] + [Paragraph("- " + esc(a), st["BodyText"]) for a in ASSUMPTIONS]
    flow += [h("Unverified rules used"), table(["Row", "Rule", "From", "Legal reference", "Note"],
                 [[r["id"], f"{r['kind']}: {r['key']}", r["eff_from"], r["legal_ref"], r["note"]] for r in d["unverified"]],
                 [35, 170, 70, 220, 290]),
             h("Reviewer sign-off"), Spacer(1, 14),
             Paragraph("Name: ______________________    Signature: ______________________    Date: ______________", st["BodyText"])]
    doc.build(flow)
    return buf.getvalue()

def recon_summary(rec):
    agg = {}
    for m in rec:
        a = agg.setdefault((m["slot"][0], m["slot"][2], m["status"]), [0, 0, 0])
        a[0] += 1
        a[1] += m["books"]["tds"] if m["books"] else 0
        a[2] += m["row"]["tds"] if m["row"] else 0
    return [[f, f"Q{q}", s, a[0], rupees(a[1]), rupees(a[2])] for (f, q, s), a in sorted(agg.items())]

def certificate_list(store, cid, fy):
    """Who needs which certificate, its due date and whether it was marked sent."""
    deds = [d for d in deductions(store, cid) if fy_of(d["law_date"]) == fy]
    forms = forms_for(store, fy)
    cd = store.rule("cert_due", "all", dt.date(max(fy, 2025), 4, 1))["d"]
    sent = {(c["form"], c["quarter"], c["party"]): c["sent_on"] for c in
            store.all("SELECT * FROM cert WHERE company_id=? AND fy=?", (cid, fy))}
    need = set()
    for d in deds:
        form, _, q = return_slot(store, d)
        if not form:
            continue
        if d["nature"] == "salary":
            m, day = map(int, cd["salary"].split("-"))
            need.add((forms["cert_salary"], 0, d["party"], d["name"], dt.date(fy + 1, m, day)))
        else:
            need.add((forms["cert_other"], q, d["party"], d["name"],
                      statement_due(store, fy, q) + dt.timedelta(days=cd["other_days_after_statement"])))
    return [dict(form=f, quarter=q, party=p, name=n, due=iso(due), sent=sent.get((f, q, p), ""))
            for f, q, p, n, due in sorted(need, key=lambda x: (x[1], x[0], x[2]))]

def annual_pack(store, cid, fy, as_of, full_pan, include_salary=True):
    """Annual TDS pack: summaries, open exceptions, four-quarter reconciliation, salary details and certificates."""
    d = report_data(store, cid, fy, as_of)
    wb = load_workbook(io.BytesIO(risk_excel(d)))
    deds = [x for x in deductions(store, cid) if fy_of(x["law_date"]) == fy]
    challans = challan_usage(store, cid)
    quarters = []
    for q in (1, 2, 3, 4):
        mine = [x for x in deds if quarter_of(x["date"]) == q and fy_of(x["date"]) == fy]
        rows = store.all("SELECT tds FROM statement WHERE company_id=? AND fy=? AND quarter=?", (cid, fy, q))
        quarters.append([f"Q{q}", sum(x["tds"] for x in mine), sum(x["tds"] for x in mine if x["challan_ref"] in challans),
                         sum(r["tds"] for r in rows) if rows else None,
                         sum(x["tds"] for x in mine if x["nature"] == "salary")])
    sheet(wb, "Annual reconciliation", ["Quarter", "Books TDS", "Deposited (mapped)", "In filed statements", "Of which salary"], quarters,
          money=("Books TDS", "Deposited (mapped)", "In filed statements", "Of which salary"))
    emps, rows = load_salary(store, cid)
    heads = ["Employee code", "Name", "PAN", "Regime", "Salary paid", "Projected salary", "Previous employer salary", "Exemptions",
             "Standard deduction", "Other income", "Deductions", "Taxable income", "Tax", "Previous employer TDS", "TDS deducted",
             "Balance tax"]
    out = []
    for code, e in sorted(emps.items() if include_salary else []):
        mine = [s for s in rows if s["emp_code"] == code and fy_of(parse_date(s["month"])) == fy]
        if not mine or fy < 2025:
            continue
        c = salary_computation(store, e, mine, fy, as_of)
        out.append([code, e["name"], e["pan"] if full_pan else mask_pan(e["pan"]), c["regime"], c["gross"], c["projected"],
                    c["prev_salary"], c["exempt"], c["std"], c["other_income"], c["deductions"], c["taxable"], c["tax"], c["prev_tds"],
                    c["actual"], c["tax"] - c["prev_tds"] - c["actual"]])
    sheet(wb, f"{forms_for(store, fy)['salary']} Q4 salary details", heads, out, money=tuple(heads[4:]))
    corrections = [[e["type"], e["subject"], e["action"]] for e in d["excs"]
                   if e["type"] in ("NOT_IN_STATEMENT", "NOT_IN_BOOKS", "STATEMENT_MISMATCH", "WRONG_CODE_OR_RATE")]
    sheet(wb, "Corrections needed", ["Type", "Subject", "Suggested action"], corrections)
    sheet(wb, "Certificates", ["Certificate form", "Quarter", "Party code", "Name", "Due date", "Sent on"],
          [[c["form"], c["quarter"] or "Year", c["party"], c["name"], dmy(c["due"]), dmy(c["sent"])] for c in certificate_list(store, cid, fy)])
    return workbook_bytes(wb)

def correction_deadline(store, fy, quarter):
    due = statement_due(store, fy, quarter)
    years = store.rule("correction_window", "all", dt.date(max(fy, 2025), 4, 1))["d"]["years"]
    return dt.date(fy_of(due) + 1 + years, 3, 31)

def template_workbook(kind=None, data=None):
    wb = Workbook()
    for k in [kind] if kind else FIELDS:
        sheet(wb, TITLES[k], [f for f, _, _ in FIELDS[k]], (data or {}).get(k, []))
    return workbook_bytes(wb)

# ---------------------------------------------------------------- web screens
BASE = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>TDS Detective</title><style>
body{font-family:Segoe UI,Arial,sans-serif;margin:0;background:#f4f6f9;color:#1b1f24;font-size:14px}
header{background:#14365c;color:#fff;padding:10px 18px}header a{color:#cfe0f5;margin-right:14px;text-decoration:none}
header b{margin-right:22px}nav{background:#fff;border-bottom:1px solid #d8dee6;padding:8px 18px}nav a{margin-right:16px;color:#14365c;text-decoration:none}
main{padding:18px;max-width:1300px;margin:auto}table{border-collapse:collapse;width:100%;background:#fff;margin:8px 0 18px}
th,td{border:1px solid #d8dee6;padding:5px 8px;text-align:left;vertical-align:top}th{background:#e8eef7}td.n{text-align:right;white-space:nowrap}
input,select,textarea,button{font:inherit;padding:4px 7px;margin:2px}button{background:#14365c;color:#fff;border:0;border-radius:4px;cursor:pointer}
.card{display:inline-block;background:#fff;border:1px solid #d8dee6;border-radius:6px;padding:12px 18px;margin:0 10px 10px 0;min-width:170px}
.card b{display:block;font-size:22px}.High{color:#b00020;font-weight:600}.Medium{color:#a05a00}.warn{background:#fff3cd;border:1px solid #e0c060;padding:8px 12px;margin:6px 0}
.err{background:#fde2e4;border:1px solid #d9808a;padding:8px 12px;margin:6px 0}.scroll{overflow-x:auto}label{display:inline-block;min-width:230px}
</style></head><body>
<header><b>TDS Detective</b>{% if user %}<a href="/">Companies</a><a href="/rules">Rule table</a>{% if user.role=='admin' %}<a href="/users">Users</a>{% endif %}
{% if user.role in ('admin','reviewer') %}<a href="/audit">Audit log</a>{% endif %}<span style="float:right">{{user.name}} ({{user.role}})
<form method="post" action="/logout" style="display:inline"><input type="hidden" name="csrf" value="{{csrf}}"><button>Sign out</button></form></span>{% endif %}</header>
{% if company %}<nav><b>{{company.name}}</b> &nbsp; <a href="/c/{{company.id}}/">Dashboard</a><a href="/c/{{company.id}}/import">Setup and import</a>
<a href="/c/{{company.id}}/review">Review queue</a><a href="/c/{{company.id}}/exceptions">Exceptions</a><a href="/c/{{company.id}}/challans">Challans</a>
<a href="/c/{{company.id}}/recon">Reconciliation</a><a href="/c/{{company.id}}/returns">Returns</a><a href="/c/{{company.id}}/reports">Reports</a></nav>{% endif %}
<main>{% for m in get_flashed_messages() %}<div class="warn">{{m}}</div>{% endfor %}{% block body %}{% endblock %}</main></body></html>"""

T = {}
def page(name, body):
    T[name] = "{% extends 'base' %}{% block body %}" + body + "{% endblock %}"

C = '<input type="hidden" name="csrf" value="{{csrf}}">'
page("setup", "<h2>{{title}}</h2><form method=post>" + C + """<p><label>User name</label><input name=name required autofocus></p>
<p><label>Password (8 characters or more)</label><input type=password name=password required></p><button>{{title}}</button></form>""")
page("companies", """<h2>Companies</h2><table><tr><th>Name<th>TAN<th>Open exceptions</tr>{% for c in companies %}<tr><td><a href="/c/{{c.id}}/">{{c.name}}</a>
<td>{{c.tan}}<td>{{c.open}}</tr>{% else %}<tr><td colspan=3>No company yet. Add one, or load the sample data to see how it works.</tr>{% endfor %}</table>
{% if user.role=='admin' %}<a href="/company/new">Add a company</a><form method=post action="/sample">""" + C + "<button>Load sample data with planted errors</button></form>{% endif %}")
page("company", "<h2>{{'Edit company' if c else 'Add a company'}}</h2><form method=post>" + C + """
{% for f,l in fields %}<p><label>{{l}}</label><input name="{{f}}" value="{{c[f] if c else ''}}" size=50 {{'required' if f=='name'}}></p>{% endfor %}
<p><label>Deductor type</label><select name=deductor_type>{% for o in ['company','other','government'] %}<option {{'selected' if c and c.deductor_type==o}}>{{o}}</option>{% endfor %}</select></p>
<p><label>Liable to deduct on purchase of goods (194Q)</label><input type=checkbox name=goods_applicable {{'checked' if c and c.goods_applicable}}></p>
<button>Save</button></form>
{% if c and user.role=='admin' %}<h3>Delete this company</h3><form method=post action="/c/{{c.id}}/delete">""" + C + """
<p>Removes all its data permanently. Type the company name to confirm: <input name=confirm><button>Delete</button></p></form>{% endif %}""")
page("dashboard", """<h2>Dashboard</h2><form method=post action="/c/{{company.id}}/analyse">""" + C + """Check as of <input type=date name=as_of value="{{as_of}}">
<button>Re-run checks</button></form>
<div class=card>Open exceptions<b>{{excs|length}}</b></div><div class=card>High risk<b class=High>{{high}}</b></div>
<div class=card>TDS not deducted / deposited<b>Rs {{tds|money}}</b></div><div class=card>Interest exposure<b>Rs {{interest|money}}</b></div>
<div class=card>Late statement fee<b>Rs {{fee|money}}</b></div><div class=card>Review queue<b>{{queue}}</b></div>
{% if unverified %}<div class=warn>{{unverified}} rule row(s) behind these results are unverified. Check them in the <a href="/rules">rule table</a>.</div>{% endif %}
<h3>Exceptions by type</h3><table><tr><th>Type<th>High<th>Medium<th>Low</tr>{% for k,v in by_type %}<tr><td><a href="/c/{{company.id}}/exceptions?type={{k}}">{{k.replace('_',' ')}}</a>
<td>{{v[0]}}<td>{{v[1]}}<td>{{v[2]}}</tr>{% endfor %}</table>
<h3>Upcoming due dates</h3><table><tr><th>Due<th>What</tr>{% for d,w in upcoming %}<tr><td>{{d}}<td>{{w}}</tr>{% endfor %}</table>
<h3>Filing status, {{fy}}</h3><table><tr><th>Form<th>Quarter<th>Due<th>Status<th>TDS<th>Late fee</tr>{% for f in fees %}<tr><td>{{f[0]}}<td>{{f[1]}}<td>{{f[2]}}<td>{{f[3]}}
<td class=n>{{f[4]|money}}<td class=n>{{f[5]|money}}</tr>{% else %}<tr><td colspan=6>No deductions this year.</tr>{% endfor %}</table>""")
page("import", """<h2>Setup and import</h2><p><a href="/company/{{company.id}}/edit">Company details</a> | <a href="/template">Blank import template (Excel)</a></p>
{% if can_edit %}<form method=post enctype="multipart/form-data">""" + C + """<select name=kind>{% for k,t in titles.items() %}<option value="{{k}}">{{t}}</option>{% endfor %}</select>
<input type=file name=file accept=".xlsx,.csv" required><button>Upload and map columns</button></form>
<p>Import the vendor master first, then vouchers, challans and the rest. Tally registers: export to Excel or CSV.</p>
<h3>Other files (kept as evidence, not read)</h3><form method=post action="/c/{{company.id}}/attach" enctype="multipart/form-data">""" + C + """
<select name=kind>{% for k in doc_kinds %}<option>{{k}}</option>{% endfor %}</select><input type=file name=file required><button>Store</button></form>{% endif %}
<table><tr><th>Kind<th>File<th>Added<th></tr>{% for a in attachments %}<tr><td>{{a.kind}}<td>{{a.name}}<td>{{a.added_at}}<td>
{% if can_approve %}<a href="/c/{{company.id}}/attach/{{a.id}}">Download</a>{% endif %}</tr>{% endfor %}</table>
{% if result %}<h3>Last import</h3><p>{{result.added}} added, {{result.updated}} updated, {{result.errors|length}} rejected.</p>
{% for e in result.errors %}<div class=err>{{e}}</div>{% endfor %}{% for w in result.warnings %}<div class=warn>{{w}}</div>{% endfor %}{% endif %}""")
page("mapping", "<h2>Map columns: {{title}}</h2><p>{{filename}} - {{n}} data rows. The layout is remembered for this company.</p><form method=post action=\"/c/{{company.id}}/map\">" + C + """
<input type=hidden name=upload value="{{upload}}"><table><tr><th>Field<th>Column in your file</tr>{% for f,l,req in fields %}<tr><td>{{l}}{{' *' if req}}<td>
<select name="m_{{f}}"><option value="">- not in file -</option>{% for h in headers %}<option {{'selected' if mapping.get(f)==h}}>{{h}}</option>{% endfor %}</select></tr>{% endfor %}</table>
<h3>First rows</h3><div class=scroll><table><tr>{% for h in headers %}<th>{{h}}{% endfor %}</tr>{% for r in sample %}<tr>{% for c in r %}<td>{{c if c is not none else ''}}{% endfor %}</tr>{% endfor %}</table></div>
<button>Import</button></form>""")
page("review", """<h2>Review queue</h2><p>Low-confidence classifications. Your choice is saved and reused for the same party and ledger.</p>
<table><tr><th>Voucher<th>Party<th>Ledger / narration<th>Amount<th>Suggestion<th>Decide</tr>{% for x in rows %}<tr><td>{{x.vch_no}}<br>{{x.credit_date or x.paid_date}}<td>{{x.pname}}
<td>{{x.ledger}}<br>{{x.narration}}<td class=n>{{x.amount|money}}<td>{{natures.get(x.nature,x.nature)}} ({{'%.0f'|format(x.confidence*100)}}%)<br><small>{{x.reason}}{% if x.alternatives %}. Also: {{x.alternatives}}{% endif %}</small>
<td>{% if can_edit %}<form method=post>""" + C + """<input type=hidden name=id value="{{x.id}}"><select name=nature>{% for k,v in natures.items() %}<option value="{{k}}" {{'selected' if k==x.nature}}>{{v}}</option>{% endfor %}</select><button>Confirm</button></form>{% endif %}</tr>
{% else %}<tr><td colspan=6>Nothing waiting for review.</tr>{% endfor %}</table>
<h3>All vouchers</h3><table><tr><th>Voucher<th>Date<th>Party<th>Ledger<th>Amount<th>TDS<th>Nature<th></tr>{% for x in all %}<tr><td>{{x.vch_no}}<td>{{x.credit_date or x.paid_date}}<td>{{x.pname}}<td>{{x.ledger}}<td class=n>{{x.amount|money}}<td class=n>{{(x.tds or 0)|money}}
<td>{{natures.get(x.nature,x.nature)}}<td>{% if can_edit %}<form method=post>""" + C + """<input type=hidden name=id value="{{x.id}}"><select name=nature>{% for k,v in natures.items() %}<option value="{{k}}" {{'selected' if k==x.nature}}>{{v}}</option>{% endfor %}</select><button>Change</button></form>{% endif %}</tr>{% endfor %}</table>""")
page("exceptions", """<h2>Exceptions</h2><form><select name=type><option value="">All types</option>{% for t in types %}<option {{'selected' if t==ftype}}>{{t}}</option>{% endfor %}</select>
<select name=status><option value="">All statuses</option>{% for s in statuses %}<option {{'selected' if s==fstatus}}>{{s}}</option>{% endfor %}</select><button>Filter</button></form>
<table><tr><th>Risk<th>Type<th>Subject<th>Date<th>Expected<th>Actual<th>Difference<th>Interest<th>Status<th>Owner</tr>{% for e in rows %}<tr><td class="{{e.risk}}">{{e.risk}}<td><a href="/c/{{company.id}}/exception/{{e.id}}">{{e.type.replace('_',' ')}}</a>
<td>{{e.subject}}{% if e.unverified %} <span class=Medium title="Uses an unverified rule">(unverified rule)</span>{% endif %}<td>{{e.exc_date}}<td class=n>{{e.expected|money}}<td class=n>{{e.actual|money}}<td class=n>{{e['diff']|money}}<td class=n>{{e.interest|money}}<td>{{e.status}}<td>{{e.owner}}</tr>
{% else %}<tr><td colspan=10>No exceptions.</tr>{% endfor %}</table>""")
page("exception", """<h2 class="{{e.risk}}">{{e.type.replace('_',' ')}}: {{e.subject}}</h2>
{% for r in unverified %}<div class=warn>Uses unverified rule row {{r.id}} ({{r.kind}}: {{r.key}}, from {{r.eff_from}}).</div>{% endfor %}
<table><tr><th>Explanation<td>{{e.explanation}}</tr><tr><th>Suggested action<td>{{e.action}}</tr><tr><th>Section<td>{{e.section}}</tr>
<tr><th>Expected / actual / difference<td>Rs {{e.expected|money}} / Rs {{e.actual|money}} / Rs {{e['diff']|money}}</tr><tr><th>Interest<td>Rs {{e.interest|money}}</tr></table>
{% if x %}<h3>Source transaction</h3><table>{% for k,v in x %}<tr><th>{{k}}<td>{{v}}</tr>{% endfor %}</table>{% endif %}
<h3>Rules used</h3><table><tr><th>Row<th>Rule<th>Legal reference<th>Values<th>Verified</tr>{% for r in rules %}<tr><td>{{r.id}}<td>{{r.kind}}: {{r.key}}<td>{{r.legal_ref}}<td><small>{{r.data}}</small><td>{{r.verified_by or 'NOT VERIFIED'}}</tr>{% endfor %}</table>
{% if can_edit %}<h3>Review</h3><form method=post>""" + C + """<p><label>Status</label><select name=status>{% for s in statuses %}<option {{'selected' if s==e.status}}>{{s}}</option>{% endfor %}</select></p>
<p><label>Owner</label><input name=owner value="{{e.owner}}"></p><p><label>Reviewer note</label><textarea name=note cols=70 rows=3>{{e.note}}</textarea></p><button>Save</button></form>{% endif %}""")
page("challans", """<h2>Challans and allocation</h2>{% if can_edit %}<form method=post>""" + C + """<input type=hidden name=op value=auto><button>Auto-allocate blank vouchers</button></form>{% endif %}
<table><tr><th>Challan<th>Deposited<th>Code<th>Tax<th>Mapped<th>Balance<th>Vouchers</tr>{% for c in challans %}<tr><td>{{c.ref}}<td>{{c.paid_date}}<td>{{c.code}}<td class=n>{{c.tax|money}}<td class=n>{{c.used|money}}
<td class="n {{'High' if c.used>c.tax}}">{{(c.tax-c.used)|money}}<td>{% for d in c['items'] %}{{d.label}} ({{d.tds|money}}){{', ' if not loop.last}}{% endfor %}</tr>{% endfor %}</table>
<h3>Vouchers with TDS</h3><table><tr><th>Voucher<th>Deducted<th>TDS<th>Challan</tr>{% for x in txns %}<tr><td>{{x.vch_no}}<td>{{x.deducted_date}}<td class=n>{{x.tds|money}}<td>
{% if can_edit %}<form method=post>""" + C + """<input type=hidden name=id value="{{x.id}}"><select name=ref><option value="">- none -</option>{% for c in challans %}<option {{'selected' if c.ref==x.challan_ref}}>{{c.ref}}</option>{% endfor %}
{% if x.challan_ref and x.challan_ref not in refs %}<option selected>{{x.challan_ref}}</option>{% endif %}</select><button>Save</button></form>{% else %}{{x.challan_ref}}{% endif %}</tr>{% endfor %}</table>""")
page("recon", """<h2>Reconciliation</h2><h3>Books against filed statements</h3><table><tr><th>Form<th>Quarter<th>Status<th>Rows<th>Books TDS<th>Statement TDS</tr>{% for r in summary %}<tr>{% for c in r %}<td>{{c}}{% endfor %}</tr>{% else %}<tr><td colspan=6>Import filed statement rows to compare.</tr>{% endfor %}</table>
<table><tr><th>Status<th>Form<th>Voucher / PAN<th>Books amount<th>Books TDS<th>Statement amount<th>Statement TDS</tr>{% for m in rec %}<tr><td>{{m.status}}<td>{{m.slot[0]}} Q{{m.slot[2]}}<td>{{m.books.label if m.books else m.row.masked}}
<td class=n>{{m.books.amount|money if m.books}}<td class=n>{{m.books.tds|money if m.books}}<td class=n>{{m.row.amount|money if m.row}}<td class=n>{{m.row.tds|money if m.row}}</tr>{% endfor %}</table>
<h3>Books against deposits, by month and code</h3><table><tr><th>Month<th>Code<th>Deducted<th>Deposited (mapped)<th>Not mapped</tr>{% for k,v in months %}<tr><td>{{k[0]}}<td>{{k[1]}}<td class=n>{{v[0]|money}}<td class=n>{{v[1]|money}}<td class=n>{{(v[0]-v[1])|money}}</tr>{% endfor %}</table>
<h3>Vouchers against trial balance</h3><table><tr><th>Year<th>Ledger<th>Trial balance<th>Vouchers<th>Difference</tr>{% for t in tb %}<tr><td>{{t.fy}}<td>{{t.ledger}}<td class=n>{{t.tb|money}}<td class=n>{{t.books|money}}<td class="n {{'High' if t['diff']}}">{{t['diff']|money}}</tr>{% else %}<tr><td colspan=5>No trial balance imported.</tr>{% endfor %}</table>""")
page("returns", """<h2>Return builder and filing history</h2><form>Year <select name=fy>{% for y in years %}<option value="{{y}}" {{'selected' if y==fy}}>{{y}}-{{(y+1)%100}}</option>{% endfor %}</select>
Form <select name=form>{% for f in forms %}<option {{'selected' if f==form}}>{{f}}</option>{% endfor %}</select> Quarter <select name=q>{% for n in [1,2,3,4] %}<option {{'selected' if n==q}}>{{n}}</option>{% endfor %}</select><button>Run pre-checks and preview</button></form>
{% if r %}{% for x in r.errors %}<div class=err>{{x}}</div>{% endfor %}{% for x in r.warnings %}<div class=warn>{{x}}</div>{% endfor %}
<p>{{r.totals.count}} rows, amount Rs {{r.totals.amount|money}}, TDS Rs {{r.totals.tds|money}}, challan tax Rs {{r.totals.challan_tax|money}}. Due {{due}}.</p>
<div class=scroll><table><tr><th>Source voucher<th>Name<th>PAN<th>Code<th>Deducted<th>Amount<th>TDS<th>Challan</tr>{% for d in r.rows %}<tr><td>{{d.source}}<td>{{d.name}}<td>{{d.pan if can_approve else d.pan|maskpan}}<td>{{d.code}}<td>{{d.date}}<td class=n>{{d.amount|money}}<td class=n>{{d.tds|money}}<td>{{d.challan}}</tr>{% endfor %}</table></div>
<div class=warn>{{blocked}}</div>
{% if can_approve and not r.errors %}<form method=post action="/c/{{company.id}}/returns/approve">""" + C + """<input type=hidden name=fy value="{{fy}}"><input type=hidden name=form value="{{form}}"><input type=hidden name=q value="{{q}}"><button>Approve and lock this snapshot</button></form>{% endif %}{% endif %}
<h3>Approved snapshots and filings</h3><table><tr><th>Form<th>Year<th>Q<th>Ver<th>Status<th>Approved<th>Filing<th>Correction window ends<th></tr>{% for h in history %}<tr><td>{{h.form}}<td>{{h.fy}}<td>{{h.quarter}}<td>{{h.version}}<td>{{h.status}}<td>{{h.approved_by}}<br>{{h.approved_at}}<br><small title="{{h.sha}}">{{h.sha[:12]}}</small>
<td>{% if h.filed_date %}{{h.filed_date}}<br>Token {{h.token}}<br>{{h.ack}}{% elif can_approve %}<form method=post action="/c/{{company.id}}/returns/{{h.id}}/filed">""" + C + """Token <input name=token size=14 required> Date <input type=date name=date required> Ack <input name=ack size=14><button>Record filing</button></form>{% endif %}
<td class="{{'High' if h.closing}}">{{h.window}}{{' - closing soon' if h.closing}}<td>{% if can_approve %}<a href="/c/{{company.id}}/returns/{{h.id}}/excel">Excel working copy</a>{% endif %}</tr>{% else %}<tr><td colspan=9>Nothing approved yet.</tr>{% endfor %}</table>""")
page("reports", """<h2>Reports</h2><form>Year <select name=fy onchange="this.form.submit()">{% for y in years %}<option value="{{y}}" {{'selected' if y==fy}}>{{y}}-{{(y+1)%100}}</option>{% endfor %}</select><button>Show</button></form>
<p><a href="/c/{{company.id}}/report.pdf?fy={{fy}}">Risk report (PDF)</a> | <a href="/c/{{company.id}}/report.xlsx?fy={{fy}}">Risk report (Excel)</a> | <a href="/c/{{company.id}}/annual.xlsx?fy={{fy}}">Annual TDS pack (Excel)</a></p>
<div class=warn>The annual pack holds the salary data for the Q4 salary statement. FVU export of it is blocked until the official Q4 file format is supplied.</div>
<h3>Certificates</h3><table><tr><th>Certificate<th>Quarter<th>Party<th>Due<th>Sent on</tr>{% for c in certs %}<tr><td>Form {{c.form}}<td>{{c.quarter or 'Year'}}<td>{{c.party}} {{c.name}}<td>{{c.due}}<td>{% if c.sent %}{{c.sent}}{% elif can_edit %}
<form method=post action="/c/{{company.id}}/cert">""" + C + """<input type=hidden name=fy value="{{fy}}"><input type=hidden name=form value="{{c.form}}"><input type=hidden name=q value="{{c.quarter}}"><input type=hidden name=party value="{{c.party}}"><input type=date name=on required><button>Mark sent</button></form>{% endif %}</tr>{% endfor %}</table>""")
page("rules", """<h2>Rule table</h2><p>Every rate, threshold, code, due date and form version. A row applies from its start date. Verification records who checked it against the law; changing a value means adding a new row.</p>
<table><tr><th>Row<th>Kind<th>Key<th>From<th>To<th>Values<th>Legal reference / source<th>Verified</tr>{% for r in rows %}<tr><td>{{r.id}}<td>{{r.kind}}<td>{{r.key}}<td>{{r.eff_from}}<td>{{r.eff_to or ''}}<td><small>{{r.data}}</small>
<td>{{r.legal_ref}} {% if r.source and r.source.startswith('http') %}<a href="{{r.source}}" target=_blank rel=noreferrer>source</a>{% endif %}<br><small>{{r.note or ''}}</small><td>{% if r.verified_by %}{{r.verified_by}}<br>{{r.verified_on}}{% elif can_approve %}<form method=post>""" + C + """<input type=hidden name=op value=verify><input type=hidden name=id value="{{r.id}}"><input name=source placeholder="source link" size=12><button>Mark verified</button></form>{% else %}<span class=High>No</span>{% endif %}</tr>{% endfor %}</table>
{% if user.role=='admin' %}<h3>Add a row</h3><form method=post>""" + C + """<input type=hidden name=op value=add><p>Copy values from the row you are replacing.</p><p><label>Kind</label><input name=kind required></p><p><label>Key</label><input name=key required></p>
<p><label>Effective from</label><input type=date name=eff_from required></p><p><label>Effective to (optional)</label><input type=date name=eff_to></p><p><label>Values (JSON)</label><textarea name=data cols=90 rows=4 required></textarea></p>
<p><label>Legal reference</label><input name=legal_ref size=50 required></p><p><label>Source link</label><input name=source size=50></p><button>Add row</button></form>{% endif %}""")
page("users", """<h2>Users</h2><table><tr><th>Name<th>Role<th>Companies</tr>{% for u in users %}<tr><td>{{u.name}}<td>{{u.role}}<td>{{u.companies or ('all' if u.role=='admin' else 'none')}}</tr>{% endfor %}</table>
<h3>Add or reset a user</h3><form method=post>""" + C + """<p><label>Name</label><input name=name required></p><p><label>Password</label><input type=password name=password required></p>
<p><label>Role</label><select name=role><option>preparer</option><option>reviewer</option><option>viewer</option><option>admin</option></select></p>
<p><label>Companies (not needed for admin)</label>{% for c in companies %}<input type=checkbox name=companies value="{{c.id}}">{{c.name}} {% endfor %}</p><button>Save</button></form>""")
page("audit", """<h2>Audit log</h2>{% if not intact %}<div class=err>The audit chain is broken: a past entry was changed or removed.</div>{% else %}<p>Hash chain intact.</p>{% endif %}
<table><tr><th>Time<th>User<th>Action<th>Detail</tr>{% for a in rows %}<tr><td>{{a.ts}}<td>{{a.user}}<td>{{a.action}}<td>{{a.detail}}</tr>{% endfor %}</table>""")

COMPANY_FIELDS = [("name", "Company name"), ("tan", "TAN"), ("pan", "PAN"), ("address", "Address"), ("resp_name", "Responsible person"),
                  ("resp_designation", "Designation"), ("resp_pan", "Responsible person PAN"), ("email", "Email")]

def create_app(store):
    app = Flask(__name__)
    keyfile = store.folder / "session.key"
    if not keyfile.exists():
        keyfile.write_text(secrets.token_hex(32))
    app.config.update(SECRET_KEY=keyfile.read_text(), MAX_CONTENT_LENGTH=25 * 1024 * 1024,
                      SESSION_COOKIE_SAMESITE="Strict", SESSION_COOKIE_HTTPONLY=True, PERMANENT_SESSION_LIFETIME=dt.timedelta(hours=8))
    app.jinja_loader = DictLoader(dict(T, base=BASE))
    app.jinja_env.autoescape = True          # template names have no .html suffix, so this must be explicit
    app.jinja_env.filters["money"] = rupees
    app.jinja_env.filters["maskpan"] = mask_pan

    def render(name, **kw):
        u = g.user
        kw.setdefault("company", getattr(g, "company", None))
        return app.jinja_env.get_template(name).render(user=u, csrf=session.get("csrf", ""), get_flashed_messages=get_flashes,
            can_edit=bool(u) and u["role"] in ("admin", "reviewer", "preparer"),
            can_approve=bool(u) and u["role"] in ("admin", "reviewer"), **kw)

    from flask import get_flashed_messages as get_flashes

    def need(*roles):
        if not g.user or g.user["role"] not in roles:
            abort(403)
    EDIT, APPROVE = ("admin", "reviewer", "preparer"), ("admin", "reviewer")

    @app.before_request
    def guard():
        store.lock.acquire()
        g.locked = True
        if request.host.split(":")[0] not in ("127.0.0.1", "localhost"):
            abort(400)
        session.setdefault("csrf", secrets.token_hex(16))
        g.user = store.one("SELECT * FROM users WHERE id=?", (session.get("uid"),)) if session.get("uid") else None
        if request.method == "POST" and not secrets.compare_digest(request.form.get("csrf", ""), session["csrf"]):
            abort(400, "The page expired; go back, reload and try again.")
        first = not store.one("SELECT 1 FROM users")
        if first and request.endpoint != "setup":
            return redirect("/setup")
        if not g.user and request.endpoint not in ("login", "setup"):
            return redirect("/login")
        cid = (request.view_args or {}).get("cid")
        if cid is not None:
            g.company = get_company(store, cid)
            if not g.company:
                abort(404)
            if g.user["role"] != "admin" and not store.one("SELECT 1 FROM access WHERE user_id=? AND company_id=?", (g.user["id"], cid)):
                abort(403)

    @app.teardown_request
    def done(exc):
        if g.pop("locked", False):
            try:
                store.db.rollback() if exc else store.commit()
            finally:
                store.lock.release()

    @app.after_request
    def headers(resp):
        resp.headers["Cache-Control"] = "no-store"
        resp.headers["X-Frame-Options"] = "DENY"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        return resp

    @app.errorhandler(ValueError)
    @app.errorhandler(ArithmeticError)
    def bad_input(e):
        store.db.rollback()
        return f"<p>That input could not be used: {escape(str(e))}</p><p>Go back and correct it.</p>", 400

    def sign_in(u):
        session.clear()
        session.permanent = True
        session["uid"], session["csrf"] = u["id"], secrets.token_hex(16)

    @app.route("/setup", methods=["GET", "POST"])
    def setup():
        if store.one("SELECT 1 FROM users"):
            return redirect("/login")
        if request.method == "POST":
            name, pw = request.form["name"].strip(), request.form["password"]
            if not name or len(pw) < 8:
                flash("Enter a name and a password of at least 8 characters.")
            else:
                uid = store.insert("users", name=name, pw=generate_password_hash(pw, method="pbkdf2:sha256"), role="admin")
                store.audit(name, "create admin")
                sign_in({"id": uid})
                return redirect("/")
        return render("setup", title="Create the administrator account")

    failures = {}
    @app.route("/login", methods=["GET", "POST"])
    def login():
        if request.method == "POST":
            name = request.form["name"].strip()
            count, last = failures.get(name, (0, dt.datetime.min))
            if count >= 5 and dt.datetime.now() - last < dt.timedelta(minutes=5):
                flash("Too many attempts. Wait five minutes.")
            else:
                u = store.one("SELECT * FROM users WHERE name=?", (name,))
                if u and check_password_hash(u["pw"], request.form["password"]):
                    failures.pop(name, None)
                    sign_in(u)
                    store.audit(name, "sign in")
                    return redirect("/")
                failures[name] = (count + 1, dt.datetime.now())
                flash("Wrong name or password.")
        return render("setup", title="Sign in")

    @app.route("/logout", methods=["POST"])
    def logout():
        session.clear()
        return redirect("/login")

    def my_companies():
        if g.user["role"] == "admin":
            return store.all("SELECT * FROM company ORDER BY name")
        return store.all("SELECT c.* FROM company c JOIN access a ON a.company_id=c.id WHERE a.user_id=? ORDER BY name", (g.user["id"],))

    @app.route("/")
    def companies():
        rows = my_companies()
        for c in rows:
            c["open"] = len(open_exceptions(store, c["id"]))
        return render("companies", companies=rows)

    @app.route("/sample", methods=["POST"])
    def sample():
        need("admin")
        cid, _ = load_sample(store, g.user["name"])
        analyse(store, cid, user=g.user["name"])
        flash("Sample company loaded. It is made-up data with deliberate errors.")
        return redirect(f"/c/{cid}/")

    @app.route("/company/new", methods=["GET", "POST"], endpoint="company_new")
    @app.route("/company/<int:cid>/edit", methods=["GET", "POST"])
    def company_edit(cid=None):
        need(*(("admin",) if cid is None else EDIT))
        if request.method == "POST":
            vals = {f: request.form.get(f, "").strip() for f, _ in COMPANY_FIELDS}
            for f in ("tan", "pan", "resp_pan"):
                vals[f] = vals[f].upper()
                if cid is not None and vals[f] and vals[f] == mask_pan(g.company.get(f)):
                    vals[f] = g.company[f]
            for f in ("pan", "resp_pan"):
                vals[f] = store.enc(vals[f])
            vals["deductor_type"] = request.form.get("deductor_type", "company")
            vals["goods_applicable"] = 1 if request.form.get("goods_applicable") else 0
            if vals["tan"] and not TAN_RE.match(vals["tan"]):
                flash("TAN format looks wrong (AAAA99999A).")
            if cid is None:
                cid = store.insert("company", **vals)
            else:
                store.run(f"UPDATE company SET {','.join(k + '=?' for k in vals)} WHERE id=?", (*vals.values(), cid))
            store.audit(g.user["name"], "save company", f"company {cid}")
            analyse(store, cid, user=g.user["name"])
            return redirect(f"/c/{cid}/import")
        c = getattr(g, "company", None)
        if c and g.user["role"] == "preparer":
            c = dict(c, pan=mask_pan(c["pan"]), resp_pan=mask_pan(c["resp_pan"]))
        return render("company", c=c, fields=COMPANY_FIELDS)

    @app.route("/c/<int:cid>/delete", methods=["POST"])
    def company_delete(cid):
        need("admin")
        if request.form.get("confirm") != g.company["name"]:
            flash("Name did not match; nothing was deleted.")
            return redirect(f"/company/{cid}/edit")
        store.run("PRAGMA secure_delete=ON")
        for t in ("access", "party", "txn", "challan", "statement", "tb", "employee", "salary", "layout", "correction", "exc", "ret",
                  "attachment", "cert"):
            store.run(f"DELETE FROM {t} WHERE company_id=?", (cid,))
        store.run("DELETE FROM company WHERE id=?", (cid,))
        store.audit(g.user["name"], "delete company", f"company {cid} and all its data")
        flash("Company deleted.")
        return redirect("/")

    def as_of_date():
        try:
            return parse_date(session.get("as_of")) or dt.date.today()
        except ValueError:
            return dt.date.today()

    def rerun(cid):
        analyse(store, cid, as_of_date(), g.user["name"])

    @app.route("/c/<int:cid>/")
    def dashboard(cid):
        as_of = as_of_date()
        fy = fy_of(as_of)
        excs = open_exceptions(store, cid)
        by_type = {}
        for e in excs:
            by_type.setdefault(e["type"], [0, 0, 0])[("High", "Medium", "Low").index(e["risk"])] += 1
        tds, interest = exposure(excs)
        ids = {i for e in excs for i in json.loads(e["rule_ids"] or "[]")}
        upcoming = []
        y, m = as_of.year, as_of.month
        for _ in range(2):
            prev = dt.date(y, m, 1) - dt.timedelta(days=1)
            upcoming.append((due_deposit(store, prev, g.company), f"Deposit TDS deducted in {prev:%B %Y}"))
            y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        for yr in (fy - 1, fy, fy + 1):
            for q in (1, 2, 3, 4):
                upcoming.append((statement_due(store, yr, q), f"Quarterly statements, {fy_label(yr)} Q{q}"))
        upcoming = [(f"{d:%d-%m-%Y}", w) for d, w in sorted(upcoming) if as_of <= d <= as_of + dt.timedelta(days=120)]
        fees = report_data(store, cid, fy, as_of)["fees"]
        if fy - 1 >= 2025:
            fees = report_data(store, cid, fy - 1, as_of)["fees"] + fees
        return render("dashboard", as_of=iso(as_of), excs=excs, high=sum(e["risk"] == "High" for e in excs), tds=tds, interest=interest,
                      fee=sum(f[5] for f in fees), queue=sum(e["type"] == "NEEDS_REVIEW" for e in excs),
                      by_type=sorted(by_type.items()), upcoming=upcoming, fees=fees, fy=fy_label(fy),
                      unverified=len(unverified_rules(store, ids)))

    @app.route("/c/<int:cid>/analyse", methods=["POST"])
    def run_checks(cid):
        need(*EDIT)
        try:
            session["as_of"] = iso(parse_date(request.form.get("as_of")))
        except ValueError:
            flash("Bad date.")
        rerun(cid)
        return redirect(f"/c/{cid}/")

    @app.route("/template")
    def template():
        return send_file(io.BytesIO(template_workbook()), as_attachment=True, download_name="tds_import_template.xlsx")

    @app.route("/c/<int:cid>/import", methods=["GET", "POST"])
    def import_page(cid):
        if request.method == "POST":
            need(*EDIT)
            f, kind = request.files.get("file"), request.form.get("kind")
            if not f or kind not in FIELDS:
                abort(400)
            data = f.read()
            try:
                heads, rows = read_table(f.filename, data)
            except Exception as e:
                flash(f"Could not read the file: {e}")
                return redirect(request.path)
            store.run("DELETE FROM attachment WHERE company_id=? AND kind LIKE 'upload:%'", (cid,))
            aid = store.insert("attachment", company_id=cid, kind=f"upload:{kind}", name=f.filename, sha="",
                               blob=store.fernet.encrypt(data), added_at=dt.datetime.now().isoformat(timespec="seconds"))
            saved = store.one("SELECT mapping FROM layout WHERE company_id=? AND kind=?", (cid, kind))
            sample = [list(r[:len(heads)]) for r in rows[:5]]
            if g.user["role"] == "preparer":
                for r in sample:
                    r[:] = [mask_pan(str(c)) if PAN_RE.match(str(c).strip().upper()) else c for c in r]
            return render("mapping", title=TITLES[kind], filename=f.filename, n=len(rows), upload=aid, fields=FIELDS[kind],
                          headers=heads, sample=sample, mapping=guess_mapping(kind, heads, json.loads(saved["mapping"]) if saved else None))
        atts = store.all("SELECT id,kind,name,added_at FROM attachment WHERE company_id=? AND kind NOT LIKE 'upload:%'", (cid,))
        result = None
        last = store.one("SELECT detail FROM audit WHERE action=? ORDER BY id DESC LIMIT 1", (f"import result {cid}",))
        if last:
            result = json.loads(store.dec(last["detail"]))
        return render("import", titles=TITLES, doc_kinds=DOC_KINDS, attachments=atts, result=result)

    @app.route("/c/<int:cid>/map", methods=["POST"])
    def map_import(cid):
        need(*EDIT)
        a = store.one("SELECT * FROM attachment WHERE id=? AND company_id=? AND kind LIKE 'upload:%'", (request.form.get("upload"), cid))
        if not a:
            flash("Upload the file again.")
            return redirect(f"/c/{cid}/import")
        kind = a["kind"].split(":")[1]
        heads, rows = read_table(a["name"], store.fernet.decrypt(a["blob"]))
        mapping = {f: request.form.get(f"m_{f}") for f, _, _ in FIELDS[kind] if request.form.get(f"m_{f}")}
        missing = [l for f, l, req in FIELDS[kind] if req and f not in mapping]
        if missing:
            flash("Map these required fields: " + ", ".join(missing))
            return redirect(f"/c/{cid}/import")
        store.run("INSERT OR REPLACE INTO layout VALUES(?,?,?)", (cid, kind, json.dumps(mapping)))
        res = import_rows(store, cid, kind, heads, rows, mapping)
        store.run("DELETE FROM attachment WHERE id=?", (a["id"],))
        store.audit(g.user["name"], "import", f"company {cid} {kind}: {res['added']} added, {res['updated']} updated, {len(res['errors'])} rejected")
        store.audit(g.user["name"], f"import result {cid}", store.enc(json.dumps(res)))
        rerun(cid)
        return redirect(f"/c/{cid}/import")

    @app.route("/c/<int:cid>/attach", methods=["POST"])
    def attach(cid):
        need(*EDIT)
        f, kind = request.files.get("file"), request.form.get("kind")
        if not f or kind not in DOC_KINDS:
            abort(400)
        data = f.read()
        store.insert("attachment", company_id=cid, kind=kind, name=f.filename, sha=hashlib.sha256(data).hexdigest(),
                     blob=store.fernet.encrypt(data), added_at=dt.datetime.now().isoformat(timespec="seconds"))
        store.audit(g.user["name"], "store file", f"company {cid} {kind}: {f.filename}")
        return redirect(f"/c/{cid}/import")

    @app.route("/c/<int:cid>/attach/<int:aid>")
    def attach_get(cid, aid):
        need(*APPROVE)
        a = store.one("SELECT * FROM attachment WHERE id=? AND company_id=?", (aid, cid)) or abort(404)
        store.audit(g.user["name"], "download file", f"company {cid} {a['name']}")
        return send_file(io.BytesIO(store.fernet.decrypt(a["blob"])), as_attachment=True, download_name=a["name"])

    @app.route("/c/<int:cid>/review", methods=["GET", "POST"])
    def review(cid):
        if request.method == "POST":
            need(*EDIT)
            try:
                set_nature(store, cid, request.form["id"], request.form["nature"], g.user["name"])
            except ValueError as e:
                flash(str(e))
            rerun(cid)
            return redirect(request.path)
        names = {p["code"]: p["name"] for p in store.all("SELECT code,name FROM party WHERE company_id=?", (cid,))}
        txns = store.all("SELECT * FROM txn WHERE company_id=? ORDER BY coalesce(credit_date,paid_date), id", (cid,))
        for x in txns:
            x["pname"] = names.get(x["party_code"], x["party_code"])
        low = store.rule("review", "classify", dt.date.today())["d"]["min_confidence"]
        return render("review", rows=[x for x in txns if x["confidence"] < low], all=txns, natures=NATURES)

    @app.route("/c/<int:cid>/exceptions")
    def exceptions(cid):
        ft, fs = request.args.get("type", ""), request.args.get("status", "")
        rows = store.all("SELECT * FROM exc WHERE company_id=? ORDER BY CASE risk WHEN 'High' THEN 0 WHEN 'Medium' THEN 1 ELSE 2 END, exc_date", (cid,))
        types = sorted({r["type"] for r in rows})
        rows = [r for r in rows if (not ft or r["type"] == ft) and (not fs or r["status"] == fs)]
        unchecked = {r["id"] for r in store.all("SELECT id FROM rules WHERE coalesce(verified_by,'')=''")}
        for r in rows:
            r["unverified"] = bool(unchecked & set(json.loads(r["rule_ids"] or "[]")))
        return render("exceptions", rows=rows, types=types, statuses=STATUSES + ["Cleared"], ftype=ft, fstatus=fs)

    @app.route("/c/<int:cid>/exception/<int:eid>", methods=["GET", "POST"])
    def exception(cid, eid):
        e = reveal(store, store.one("SELECT * FROM exc WHERE id=? AND company_id=?", (eid, cid))) or abort(404)
        if request.method == "POST":
            need(*EDIT)
            status = request.form.get("status")
            if status not in STATUSES:
                abort(400)
            if status in ("Accepted risk", "Not an exception", "Resolved"):
                need(*APPROVE)
                if not request.form.get("note", "").strip():
                    flash("A reviewer note is required to close an exception.")
                    return redirect(request.path)
            owner, note = request.form.get("owner", "").strip(), request.form.get("note", "").strip()
            store.run("UPDATE exc SET status=?, owner=?, note=? WHERE id=?", (status, owner, note, eid))
            store.audit(g.user["name"], "review exception", f"company {cid} {e['key'].split('|')[0]} #{eid}: {e['status']} -> {status}; {note}")
            flash("Saved.")
            return redirect(request.path)
        x = None
        if e["txn_id"]:
            t = store.one("SELECT * FROM txn WHERE id=? AND company_id=?", (e["txn_id"], cid))
            if t:
                x = [(k.replace("_", " "), rupees(v) if k in ("amount", "gst", "tds") and v is not None else v)
                     for k, v in t.items() if k not in ("id", "company_id") and v not in (None, "")]
        ids = json.loads(e["rule_ids"] or "[]")
        rules = store.all(f"SELECT * FROM rules WHERE id IN ({','.join('?' * len(ids))})", ids) if ids else []
        return render("exception", e=e, x=x, rules=rules, unverified=unverified_rules(store, ids), statuses=STATUSES)

    @app.route("/c/<int:cid>/challans", methods=["GET", "POST"])
    def challans(cid):
        if request.method == "POST":
            need(*EDIT)
            if request.form.get("op") == "auto":
                flash(f"Allocated {auto_allocate(store, cid, g.user['name'])} voucher(s).")
            else:
                store.run("UPDATE txn SET challan_ref=? WHERE id=? AND company_id=?", (request.form.get("ref", ""), request.form.get("id"), cid))
                store.audit(g.user["name"], "allocate challan", f"company {cid} txn {request.form.get('id')} -> {request.form.get('ref')}")
            rerun(cid)
            return redirect(request.path)
        ch = list(challan_usage(store, cid).values())
        txns = store.all("SELECT * FROM txn WHERE company_id=? AND tds>0 ORDER BY deducted_date", (cid,))
        return render("challans", challans=ch, txns=txns, refs=[c["ref"] for c in ch])

    @app.route("/c/<int:cid>/recon")
    def recon(cid):
        deds = deductions(store, cid)
        rec = reconcile_statements(store, cid, deds)
        for m in rec:
            if m["row"]:
                m["row"]["masked"] = mask_pan(m["row"]["pan_plain"]) or "(no PAN)"
        refs = challan_usage(store, cid, deds)
        months = {}
        for d in deds:
            v = months.setdefault((f"{d['date']:%Y-%m}", (d["rule"] or {}).get("code") or (d["rule"] or {}).get("old_section", "")), [0, 0])
            v[0] += d["tds"]
            v[1] += d["tds"] if d["challan_ref"] in refs else 0
        return render("recon", rec=rec, summary=recon_summary(rec), months=sorted(months.items()), tb=tb_reconciliation(store, cid))

    def year_list(cid):
        ys = {fy_of(d["date"]) for d in deductions(store, cid)} | {fy_of(as_of_date())}
        return sorted(ys)

    def chosen_fy():
        try:
            y = int(request.values.get("fy", fy_of(as_of_date())))
        except ValueError:
            abort(400)
        if not 2000 <= y <= 2100:
            abort(400)
        return y

    @app.route("/c/<int:cid>/returns")
    def returns(cid):
        fy = chosen_fy()
        fm = forms_for(store, fy)
        forms = [fm["salary"], fm["resident"], fm["nonresident"]]
        form = request.args.get("form") or forms[1]
        q = int(request.args.get("q") or quarter_of(as_of_date()))
        if form not in forms or q not in (1, 2, 3, 4):
            form, q = forms[1], 1
        r = build_return(store, cid, form, fy, q) if request.args.get("form") else None
        history = store.all("SELECT * FROM ret WHERE company_id=? ORDER BY fy, quarter, form, version", (cid,))
        for h in history:
            end = correction_deadline(store, h["fy"], h["quarter"])
            h["window"], h["closing"] = f"{end:%d-%m-%Y}", 0 <= (end - as_of_date()).days <= 90
        return render("returns", r=r, fy=fy, form=form, q=q, forms=forms, years=year_list(cid), history=history,
                      due=f"{statement_due(store, fy, q):%d-%m-%Y}", blocked=export_block_reason(store, form, fy, q))

    @app.route("/c/<int:cid>/returns/approve", methods=["POST"])
    def approve(cid):
        need(*APPROVE)
        try:
            approve_return(store, cid, request.form["form"], chosen_fy(), int(request.form["q"]), g.user["name"])
            flash("Snapshot approved and locked.")
        except ValueError as e:
            flash(str(e))
        return redirect(f"/c/{cid}/returns?fy={chosen_fy()}&form={request.form['form']}&q={request.form['q']}")

    @app.route("/c/<int:cid>/returns/<int:rid>/filed", methods=["POST"])
    def filed(cid, rid):
        need(*APPROVE)
        h = store.one("SELECT * FROM ret WHERE id=? AND company_id=?", (rid, cid)) or abort(404)
        if h["filed_date"]:
            abort(400)
        store.run("UPDATE ret SET status='Filed', token=?, filed_date=?, ack=? WHERE id=?",
                  (request.form["token"].strip(), iso(parse_date(request.form["date"])), request.form.get("ack", "").strip(), rid))
        store.audit(g.user["name"], "record filing", f"company {cid} return {rid} token {request.form['token']}")
        return redirect(f"/c/{cid}/returns")

    @app.route("/c/<int:cid>/returns/<int:rid>/excel")
    def return_excel(cid, rid):
        need(*APPROVE)
        h = store.one("SELECT * FROM ret WHERE id=? AND company_id=?", (rid, cid)) or abort(404)
        snap = store.dec(h["snapshot"])
        if hashlib.sha256(snap.encode()).hexdigest() != h["sha"]:
            abort(500, "Snapshot does not match its fingerprint.")
        store.audit(g.user["name"], "export working copy", f"company {cid} return {rid}")
        return send_file(io.BytesIO(return_workbook(json.loads(snap), True)), as_attachment=True,
                         download_name=f"Form_{h['form']}_{fy_label(h['fy'])}_Q{h['quarter']}_v{h['version']}.xlsx")

    def masked_report(data):
        if g.user["role"] in APPROVE:
            return data
        data["company"] = dict(data["company"], pan=mask_pan(data["company"]["pan"]))
        return data

    @app.route("/c/<int:cid>/reports")
    def reports(cid):
        fy = chosen_fy()
        return render("reports", fy=fy, years=year_list(cid), certs=certificate_list(store, cid, fy))

    @app.route("/c/<int:cid>/report.<ext>")
    def report(cid, ext):
        fy = chosen_fy()
        data = masked_report(report_data(store, cid, fy, as_of_date()))
        if ext not in ("pdf", "xlsx"):
            abort(404)
        store.audit(g.user["name"], "export report", f"company {cid} {fy_label(fy)} {ext}")
        blob = risk_pdf(data) if ext == "pdf" else risk_excel(data)
        return send_file(io.BytesIO(blob), as_attachment=True, download_name=f"TDS_risk_report_{fy_label(fy)}.{ext}")

    @app.route("/c/<int:cid>/annual.xlsx")
    def annual(cid):
        fy = chosen_fy()
        store.audit(g.user["name"], "export annual pack", f"company {cid} {fy_label(fy)}")
        return send_file(io.BytesIO(annual_pack(store, cid, fy, as_of_date(), g.user["role"] in APPROVE, g.user["role"] != "viewer")), as_attachment=True,
                         download_name=f"TDS_annual_pack_{fy_label(fy)}.xlsx")

    @app.route("/c/<int:cid>/cert", methods=["POST"])
    def cert(cid):
        need(*EDIT)
        store.run("INSERT OR REPLACE INTO cert VALUES(?,?,?,?,?,?)", (cid, request.form["form"], chosen_fy(), int(request.form["q"]),
                  request.form["party"], iso(parse_date(request.form["on"]))))
        store.audit(g.user["name"], "certificate sent", f"company {cid} Form {request.form['form']} {request.form['party']}")
        return redirect(f"/c/{cid}/reports?fy={chosen_fy()}")

    @app.route("/rules", methods=["GET", "POST"])
    def rules():
        if request.method == "POST":
            if request.form.get("op") == "verify":
                need(*APPROVE)
                src = request.form.get("source", "").strip()
                store.run("UPDATE rules SET verified_by=?, verified_on=?, source=CASE WHEN ?<>'' THEN ? ELSE source END WHERE id=?",
                          (g.user["name"], iso(dt.date.today()), src, src, request.form["id"]))
                store.audit(g.user["name"], "verify rule", f"row {request.form['id']}")
            else:
                need("admin")
                try:
                    add_rule(store, request.form, g.user["name"])
                    flash("Row added (unverified). Re-run checks on each company.")
                except ValueError as e:
                    flash(f"Row not added: {e}")
            return redirect("/rules")
        return render("rules", rows=store.all("SELECT * FROM rules ORDER BY kind, key, eff_from"))

    @app.route("/users", methods=["GET", "POST"])
    def users():
        need("admin")
        if request.method == "POST":
            name, pw, role = request.form["name"].strip(), request.form["password"], request.form["role"]
            if len(pw) < 8 or role not in ("admin", "preparer", "reviewer", "viewer") or not name:
                flash("Need a name and a password of at least 8 characters.")
            elif name == g.user["name"] and role != "admin":
                flash("You cannot remove your own admin role.")
            else:
                u = store.one("SELECT id FROM users WHERE name=?", (name,))
                h = generate_password_hash(pw, method="pbkdf2:sha256")
                if u:
                    store.run("UPDATE users SET pw=?, role=? WHERE id=?", (h, role, u["id"]))
                    uid = u["id"]
                else:
                    uid = store.insert("users", name=name, pw=h, role=role)
                store.run("DELETE FROM access WHERE user_id=?", (uid,))
                for c in request.form.getlist("companies"):
                    store.run("INSERT INTO access VALUES(?,?)", (uid, int(c)))
                store.audit(g.user["name"], "save user", f"{name} as {role}")
            return redirect("/users")
        rows = store.all("SELECT u.id,u.name,u.role,group_concat(c.name, ', ') companies FROM users u LEFT JOIN access a ON a.user_id=u.id "
                         "LEFT JOIN company c ON c.id=a.company_id GROUP BY u.id")
        return render("users", users=rows, companies=my_companies())

    @app.route("/audit")
    def audit_page():
        need(*APPROVE)
        rows = store.all("SELECT ts,user,action,detail FROM audit WHERE action NOT LIKE 'import result%' ORDER BY id DESC LIMIT 500")
        if g.user["role"] != "admin":
            mine = {c["id"] for c in my_companies()}
            rows = [a for a in rows if (m := re.match(r"company (\d+)", a["detail"])) and int(m.group(1)) in mine]
        return render("audit", rows=rows, intact=store.audit_intact())

    return app

def add_rule(store, form, user):
    kind, key = form["kind"].strip(), form["key"].strip()
    sample = store.one("SELECT data FROM rules WHERE kind=? AND key=?", (kind, key))
    if not sample:
        raise ValueError("kind and key must match an existing rule")
    data = json.loads(form["data"])
    if not isinstance(data, dict):
        raise ValueError("values must be a JSON object")
    old = json.loads(sample["data"])
    missing = set(old) - set(data)
    if missing:
        raise ValueError("values are missing: " + ", ".join(sorted(missing)))
    for k, v in old.items():
        if isinstance(v, (int, float)) and not isinstance(data[k], (int, float)):
            raise ValueError(f"{k} must be a number")
        if k in ("rate", "late_deduct", "late_deposit") and data[k] != "":
            D(data[k]).is_finite()
            float(data[k])
    frm, to = iso(parse_date(form["eff_from"])), iso(parse_date(form.get("eff_to")))
    if not frm or (to and to < frm):
        raise ValueError("check the effective dates")
    store.insert("rules", kind=kind, key=key, eff_from=frm, eff_to=to, data=json.dumps(data), legal_ref=form["legal_ref"],
                 source=form.get("source", ""), note=f"Added by {user}")
    store.audit(user, "add rule", f"{kind}:{key} from {frm}")

# ---------------------------------------------------------------- sample data with planted errors
def sample_tables():
    """Each table as (headers, rows). The planted errors are listed in PLANTED."""
    def t(cols, *rows):
        heads = cols.split()
        return heads, [list(r) + [""] * (len(heads) - len(r)) for r in rows]
    parties = t("code name pan party_type resident pan_inoperative ldc_nature ldc_rate ldc_from ldc_to ldc_limit ldc_cert nil_decl dtaa_rate",
        ("V01", "Asha Builders", "AAAPA1111A", "individual"),
        ("V02", "Bharat Logistics Pvt Ltd", "AABCB2222B", "company"),
        ("V03", "Chitra & Co", "AACFC3333C", "firm"),
        ("V04", "Deepak Rao", "", "individual"),
        ("V05", "Eastern Estates Pvt Ltd", "AAECE5555E", "company"),
        ("V06", "Falcon Tech Services Pvt Ltd", "AAFCF6666F", "company", "Y", "N", "technical", "1", "2026-04-01", "2027-03-31", "100000", "LDC-0007"),
        ("V07", "Gupta Agencies", "AAGFG7777G", "firm"),
        ("V08", "Harish Kumar", "AAHPH8888H", "individual", "Y", "Y"),
        ("V09", "Indus Finance Ltd", "AAICI9999I", "company"),
        ("V10", "Jade Cloud Inc", "AAJCJ1010J", "company", "N", "N", "", "", "", "", "", "", "", "10"))
    txns = t("vch_no vch_type credit_date paid_date party_code ledger narration invoice_no amount gst nature tds deducted_date code_used rate_used challan_ref adjust_ref",
        # contractor: three small bills cross Rs 1,00,000; nothing deducted
        ("C1", "invoice", "2026-04-10", "", "V01", "Contract charges", "Civil contract work", "A1", "28000", "5040"),
        ("C2", "invoice", "2026-05-12", "", "V01", "Contract charges", "Civil contract work", "A2", "29000", "5220"),
        ("C3", "invoice", "2026-06-15", "", "V01", "Contract charges", "Civil contract work", "A3", "29500", "5310"),
        ("C4", "invoice", "2026-07-08", "", "V01", "Contract charges", "Civil contract work", "A4", "20000", "3600"),
        # correct
        ("T1", "invoice", "2026-04-20", "", "V02", "Freight charges", "Transport contract April", "B1", "50000", "0", "", "1000", "2026-04-20", "1024", "2", "CH-APR-1024"),
        # short deduction and wrong rate (2% instead of 10%, and wrong code)
        ("P1", "invoice", "2026-04-25", "", "V03", "Professional fees", "Audit fee", "C1", "100000", "18000", "", "2000", "2026-04-25", "1026", "2", "CH-APR-1027"),
        # no PAN: 20%, books deducted 10%
        ("P2", "invoice", "2026-05-05", "", "V04", "Legal and professional", "Legal consultancy", "D1", "60000", "0", "", "6000", "2026-05-05", "1027", "10", "CH-MAY-1027"),
        # rent: deposited late (due 07-06, paid 15-06)
        ("R1", "invoice", "2026-05-01", "", "V05", "Office rent", "Office rent May", "E1", "200000", "36000", "", "20000", "2026-05-01", "1009", "10", "CH-MAY-1009"),
        # rent not deducted at all
        ("R2", "invoice", "2026-06-01", "", "V05", "Office rent", "Office rent June", "E2", "200000", "36000"),
        # lower deduction certificate 1% up to 1,00,000 then 2%: books correct (1000 + 1000 = 2000 on 150000)
        ("F1", "invoice", "2026-06-10", "", "V06", "Technical services", "Software support", "F1", "150000", "0", "", "2000", "2026-06-10", "1026", "1", "CH-JUN-1026"),
        # deducted late: credit 28-05, deducted 05-07
        ("K1", "invoice", "2026-05-28", "", "V07", "Commission", "Sales commission", "G1", "80000", "0", "", "1600", "2026-07-05", "1006", "2", "CH-JUL-1006"),
        # inoperative PAN: 20% instead of 1%
        ("H1", "invoice", "2026-07-10", "", "V08", "Repairs and maintenance", "Repair job work", "H1", "40000", "0", "", "400", "2026-07-10", "1023", "1", "CH-JUL-1023"),
        # 31 March (1961 Act) versus 1 April (2025 Act)
        ("I1", "invoice", "2026-03-31", "", "V09", "Interest expense", "Interest on loan March", "I1", "100000", "0", "", "10000", "2026-03-31", "194A", "10", "CH-MAR-194A"),
        ("I2", "invoice", "2026-04-01", "", "V09", "Interest expense", "Interest on loan April", "I2", "100000", "0", "", "10000", "2026-04-01", "1022", "10", "CH-APR-1022"),
        # advance then invoice: tax the advance once
        ("A1", "advance", "", "2026-08-03", "V02", "Freight charges", "Advance for transport contract", "", "100000", "0", "", "2000", "2026-08-03", "1024", "2", "CH-AUG-1024"),
        ("A2", "invoice", "2026-09-02", "", "V02", "Freight charges", "Transport contract bill", "B2", "150000", "0", "", "1000", "2026-09-02", "1024", "2", "CH-SEP-1024", "A1"),
        # challan shortfall: deduction 5000, challan only 4000
        ("T2", "invoice", "2026-10-12", "", "V02", "Freight charges", "Transport contract October", "B3", "250000", "0", "", "5000", "2026-10-12", "1024", "2", "CH-OCT-1024"),
        # not liable, and an unclear one for the review queue
        ("N1", "invoice", "2026-04-15", "", "V07", "Electricity charges", "Electricity bill", "N1", "90000", "0"),
        ("U1", "invoice", "2026-09-20", "", "V07", "Sundry expenses", "Payment to Gupta", "U1", "15000", "0"))
    ch = t("ref bsr serial paid_date code tax interest fee",
        ("CH-MAR-194A", "0510308", "00011", "2026-04-28", "194A", "10000"),
        ("CH-APR-1024", "0510308", "00012", "2026-05-07", "1024", "1000"),
        ("CH-APR-1027", "0510308", "00013", "2026-05-07", "1027", "2000"),
        ("CH-APR-1022", "0510308", "00014", "2026-05-07", "1022", "10000"),
        ("CH-MAY-1027", "0510308", "00015", "2026-06-06", "1027", "6000"),
        ("CH-MAY-1009", "0510308", "00016", "2026-06-15", "1009", "20000"),
        ("CH-JUN-1026", "0510308", "00017", "2026-07-07", "1026", "2000"),
        ("CH-JUL-1006", "0510308", "00018", "2026-08-07", "1006", "1600"),
        ("CH-JUL-1023", "0510308", "00019", "2026-08-07", "1023", "400"),
        ("CH-AUG-1024", "0510308", "00020", "2026-09-07", "1024", "2000"),
        ("CH-SEP-1024", "0510308", "00021", "2026-10-07", "1024", "1000"),
        ("CH-OCT-1024", "0510308", "00022", "2026-11-07", "1024", "4000"),
        ("CH-SAL", "0510308", "00023", "2026-05-07", "1002", "5000"),
        ("CH-SAL-MAY", "0510308", "00024", "2026-06-06", "1002", "5000"),
        ("CH-SAL-JUN", "0510308", "00025", "2026-07-07", "1002", "5000"))
    st = t("form fy quarter pan code date amount tds",
        ("140", "2026", "1", "AABCB2222B", "1024", "2026-04-20", "50000", "1000"),
        ("140", "2026", "1", "AACFC3333C", "1027", "2026-04-25", "100000", "2000"),
        ("140", "2026", "1", "", "1027", "2026-05-05", "60000", "6000"),
        ("140", "2026", "1", "AAECE5555E", "1009", "2026-05-01", "200000", "20000"),
        ("140", "2026", "1", "AAICI9999I", "1022", "2026-04-01", "100000", "10000"),
        ("140", "2026", "1", "AAZCZ0000Z", "1024", "2026-06-30", "70000", "1400"))   # not in books; F1 is missing
    tb = t("fy ledger amount", ("2026", "Office rent", "400000"), ("2026", "Contract charges", "106500"), ("2026", "Professional fees", "125000"))
    emp = t("code name pan regime dob prev_salary prev_tds other_income exempt ded_80c ded_other house_interest",
        ("E01", "Meera Nair", "ABCPM1234K", "new", "1990-01-15"), ("E02", "Ravi Shah", "ABDPS2345L", "old", "1985-07-01", "", "", "", "", "150000"))
    sal = t("emp_code month gross tds challan_ref",
        # E01: 2,00,000 a month -> annual tax 2,92,500 -> 24,375 a month. Deducts only 5,000.
        ("E01", "2026-04-01", "200000", "5000", "CH-SAL"), ("E01", "2026-05-01", "200000", "5000", "CH-SAL-MAY"),
        ("E01", "2026-06-01", "200000", "5000", "CH-SAL-JUN"),
        ("E02", "2026-04-01", "40000", "0"), ("E02", "2026-05-01", "40000", "0"), ("E02", "2026-06-01", "40000", "0"))
    return {"parties": parties, "transactions": txns, "challans": ch, "statement": st, "trial_balance": tb, "employees": emp, "salary": sal}

SAMPLE_COMPANY = dict(name="Sample Traders Pvt Ltd (demo)", tan="DELS12345A", pan="AAACS1234D", deductor_type="company",
                      address="12 MG Road, New Delhi 110001", resp_name="S. Verma", resp_designation="Director",
                      resp_pan="ABCPV4321Q", email="accounts@sample.invalid", goods_applicable=0)

def add_company(store, values):
    return store.insert("company", **dict(values, pan=store.enc(values["pan"]), resp_pan=store.enc(values["resp_pan"])))

def load_sample(store, user="system"):
    cid = add_company(store, SAMPLE_COMPANY)
    results = {}
    for kind, (heads, rows) in sample_tables().items():
        results[kind] = import_rows(store, cid, kind, heads, rows, {h: h for h in heads})
    store.audit(user, "load sample", f"company {cid}")
    store.commit()
    return cid, results

# ---------------------------------------------------------------- start-up
def data_folder():
    if os.environ.get("TDS_DATA"):
        return Path(os.environ["TDS_DATA"])
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / ".local" / "share")
    return Path(base) / "TDSDetective"

PLANTED_TOTALS = {"THRESHOLD_CROSSED": 4, "NOT_DEDUCTED": 1, "SHORT_DEDUCTED": 3, "WRONG_CODE_OR_RATE": 3, "PAN_MISSING": 1,
                  "PAN_INOPERATIVE": 1, "LATE_DEPOSIT": 1, "LATE_DEDUCTION": 1, "CHALLAN_OVERUSED": 1, "NOT_IN_BOOKS": 1,
                  "NOT_IN_STATEMENT": 1, "SALARY_SHORTFALL": 1, "TB_MISMATCH": 1, "NEEDS_REVIEW": 1}

def selftest():
    """Quick check, also usable on the .exe: load the planted errors, compare with hand-worked answers, build every report."""
    with tempfile.TemporaryDirectory() as tmp:
        store = Store(tmp)
        cid, res = load_sample(store)
        as_of = dt.date(2026, 12, 12)
        analyse(store, cid, as_of)
        counts = {}
        for e in open_exceptions(store, cid):
            counts[e["type"]] = counts.get(e["type"], 0) + 1
        fails = [f"{k}: expected {v}, found {counts.get(k, 0)}" for k, v in PLANTED_TOTALS.items() if counts.get(k, 0) != v]
        fails += [f"unexpected {k} x{v}" for k, v in counts.items() if k not in PLANTED_TOTALS]
        fails += [m for r in res.values() for m in r["errors"]]
        data = report_data(store, cid, 2026, as_of)
        sizes = [len(risk_pdf(data)), len(risk_excel(data)), len(annual_pack(store, cid, 2026, as_of, True)), len(template_workbook())]
        app = create_app(store)
        client = app.test_client()
        client.get("/setup")
        with client.session_transaction() as s:
            token = s["csrf"]
        client.post("/setup", data={"csrf": token, "name": "selftest", "password": "selftest-only"})
        for url in ("/", f"/c/{cid}/", f"/c/{cid}/import", f"/c/{cid}/review", f"/c/{cid}/exceptions", f"/c/{cid}/challans",
                    f"/c/{cid}/recon", f"/c/{cid}/returns?fy=2026&form=140&q=1", f"/c/{cid}/reports?fy=2026", "/rules", "/users", "/audit"):
            code = client.get(url).status_code
            if code != 200:
                fails.append(f"{url} returned {code}")
        store.db.close()
    print(f"TDS Detective {APP_VERSION} self-test: {sum(counts.values())} exceptions on sample data, "
          f"report sizes {sizes}")
    for f in fails:
        print("FAIL", f)
    print("PASSED" if not fails else "FAILED")
    return 0 if not fails else 1

def free_port(start):
    for port in range(start, start + 20):
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    raise SystemExit("No free port between %d and %d" % (start, start + 19))

def main(argv=None):
    ap = argparse.ArgumentParser(description="TDS Detective - local TDS exception finder")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--data", help="folder for the database and keys")
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--selftest", action="store_true")
    a = ap.parse_args(argv)
    if a.selftest:
        return selftest()
    store = Store(a.data or data_folder())
    app = create_app(store)
    port = free_port(a.port)
    url = f"http://127.0.0.1:{port}/"
    print(f"TDS Detective is running at {url}\nData folder: {store.folder}  (back it up, including secret.key)\n"
          "Keep this window open. Close it to stop.", flush=True)
    if not a.no_browser:
        threading.Timer(1.0, webbrowser.open, (url,)).start()
    from werkzeug.serving import make_server
    make_server("127.0.0.1", port, app, threaded=True).serve_forever()

if __name__ == "__main__":
    sys.exit(main())
