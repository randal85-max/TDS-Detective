"""Run:  python -m unittest discover -s tests   (from the folder that holds tds_detective.py)"""
import datetime as dt, io, json, os, sys, tempfile, unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import tds_detective as t
from openpyxl import load_workbook

AS_OF = dt.date(2026, 12, 12)
day = dt.date.fromisoformat

class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.s = t.Store(self.tmp.name)
    def tearDown(self):
        self.s.db.close()
        self.tmp.cleanup()

    def company(self, **kw):
        return t.add_company(self.s, dict(t.SAMPLE_COMPANY, **kw))
    def load(self, cid, kind, rows):
        heads = [f for f, _, _ in t.FIELDS[kind]]
        data = [[r.get(h, "") for h in heads] for r in rows]
        return t.import_rows(self.s, cid, kind, heads, data, {h: h for h in heads})
    def party(self, cid, code="P", pan="AABCB2222B", **kw):
        res = self.load(cid, "parties", [dict(code=code, name=code, pan=pan, **kw)])
        self.assertEqual(res["errors"], [])
    def bills(self, cid, nature, amounts, code="P", **kw):
        """amounts: list of (voucher, date, amount) or dicts."""
        rows = [dict(vch_no=a[0], credit_date=a[1], amount=a[2], party_code=code, nature=nature, **kw) if isinstance(a, tuple)
                else dict(party_code=code, nature=nature, **a) for a in amounts]
        res = self.load(cid, "transactions", rows)
        self.assertEqual(res["errors"], [])
        return res
    def expected(self, cid):
        company = self.s.one("SELECT * FROM company WHERE id=?", (cid,))
        txns = self.s.all("SELECT * FROM txn WHERE company_id=? ORDER BY id", (cid,))
        obs, problems = t.liabilities(self.s, company, txns, t.load_parties(self.s, cid))
        out = {}
        for o in obs:
            out[o["txn"]["vch_no"]] = out.get(o["txn"]["vch_no"], 0) + o["expected"] // 100
        return out

class Planted(Base):
    def setUp(self):
        super().setUp()
        self.cid, res = t.load_sample(self.s)
        self.assertEqual([e for r in res.values() for e in r["errors"]], [])
        t.analyse(self.s, self.cid, AS_OF)
        self.excs = t.open_exceptions(self.s, self.cid)

    def find(self, type_, subject):
        hits = [e for e in self.excs if e["type"] == type_ and subject in e["subject"]]
        self.assertEqual(len(hits), 1, f"{type_} {subject}: {len(hits)}")
        return hits[0]

    def test_every_planted_error_and_nothing_else(self):
        want = sorted([
            ("THRESHOLD_CROSSED", "C1"), ("THRESHOLD_CROSSED", "C2"), ("THRESHOLD_CROSSED", "C3"), ("THRESHOLD_CROSSED", "C4"),
            ("SHORT_DEDUCTED", "P1"), ("WRONG_CODE_OR_RATE", "P1"), ("SHORT_DEDUCTED", "P2"), ("WRONG_CODE_OR_RATE", "P2"),
            ("PAN_MISSING", "P2"), ("LATE_DEPOSIT", "R1"), ("NOT_DEDUCTED", "R2"), ("LATE_DEDUCTION", "K1"),
            ("SHORT_DEDUCTED", "H1"), ("WRONG_CODE_OR_RATE", "H1"), ("PAN_INOPERATIVE", "H1"), ("CHALLAN_OVERUSED", "CH-OCT-1024"),
            ("NEEDS_REVIEW", "U1"), ("NOT_IN_STATEMENT", "F1"), ("NOT_IN_BOOKS", "XXXXXX"), ("SALARY_SHORTFALL", "E01"),
            ("TB_MISMATCH", "Professional fees")])
        got = []
        for e in self.excs:
            key = next((k for ty, k in want if ty == e["type"] and k in e["subject"]), e["subject"])
            got.append((e["type"], key))
        self.assertEqual(sorted(got), want)

    def test_hand_worked_amounts(self):
        # (type, subject, difference in Rs, interest in Rs)
        for type_, subj, diff, interest in [
            ("THRESHOLD_CROSSED", "C1 -", 280, 17),     # 1% of 28,000; Jul-Dec = 6 months
            ("THRESHOLD_CROSSED", "C2 -", 290, 17),
            ("THRESHOLD_CROSSED", "C3 -", 295, 18),
            ("THRESHOLD_CROSSED", "C4 -", 200, 12),
            ("SHORT_DEDUCTED", "P1 -", 8000, 720),      # 10% - 2,000; Apr-Dec = 9 months
            ("SHORT_DEDUCTED", "P2 -", 6000, 480),      # 20% - 6,000; May-Dec = 8
            ("NOT_DEDUCTED", "R2 -", 20000, 1400),      # Jun-Dec = 7
            ("LATE_DEDUCTION", "K1 -", 0, 48),          # 1% x 3 months on 1,600
            ("LATE_DEPOSIT", "R1 -", 0, 600),           # 1.5% x 2 months on 20,000
            ("SHORT_DEDUCTED", "H1 -", 7600, 456),      # 20% - 400; Jul-Dec = 6
            ("CHALLAN_OVERUSED", "CH-OCT", 1000, 0),
            ("SALARY_SHORTFALL", "E01", 58125, 0)]:     # 2,92,500 x 3/12 - 15,000
            e = self.find(type_, subj)
            self.assertEqual((e["diff"], e["interest"]), (diff * 100, interest * 100), f"{type_} {subj}")
        self.assertEqual(t.exposure(self.excs), (101790 * 100, 3768 * 100))

    def test_rerun_and_reimport_keep_review_and_do_not_duplicate(self):
        e = self.find("NOT_DEDUCTED", "R2 -")
        self.s.run("UPDATE exc SET status='In progress', owner='Asha', note='called' WHERE id=?", (e["id"],))
        before = len(self.excs)
        for kind, (heads, rows) in t.sample_tables().items():
            res = t.import_rows(self.s, self.cid, kind, heads, rows, {h: h for h in heads})
            self.assertEqual((res["added"] if kind != "statement" else 0, res["errors"]), (0, []), kind)
        t.analyse(self.s, self.cid, AS_OF)
        self.assertEqual(len(t.open_exceptions(self.s, self.cid)), before)
        again = self.s.one("SELECT * FROM exc WHERE id=?", (e["id"],))
        self.assertEqual((again["status"], again["owner"], again["note"]), ("In progress", "Asha", "called"))

    def test_fixing_the_books_clears_the_exception(self):
        self.s.run("UPDATE txn SET tds=2000000, deducted_date='2026-06-01', challan_ref='' WHERE vch_no='R2'")
        t.analyse(self.s, self.cid, AS_OF)
        now = [e["type"] for e in t.open_exceptions(self.s, self.cid) if "R2 -" in e["subject"]]
        self.assertEqual(now, ["NOT_DEPOSITED", "NOT_IN_STATEMENT"])   # Q1 statement was filed without it

    def test_reports(self):
        data = t.report_data(self.s, self.cid, 2026, AS_OF)
        self.assertTrue(t.risk_pdf(data).startswith(b"%PDF"))
        wb = load_workbook(io.BytesIO(t.annual_pack(self.s, self.cid, 2026, AS_OF, False)))
        for name in ("Summary", "Exceptions", "Unverified rules", "Annual reconciliation", "138 Q4 salary details", "Certificates"):
            self.assertIn(name, wb.sheetnames)
        pans = [c.value for c in wb["138 Q4 salary details"]["C"]][1:]
        self.assertEqual(pans, ["ABXXXXXX4K", "ABXXXXXX5L"])
        self.assertTrue(data["unverified"])

    def test_return_prechecks_block_then_approve(self):
        r = t.build_return(self.s, self.cid, "140", 2026, 1)
        self.assertTrue(any("PAN is missing" in e for e in r["errors"]))
        with self.assertRaises(ValueError):
            t.approve_return(self.s, self.cid, "140", 2026, 1, "rev")
        self.s.run("UPDATE txn SET tds=0 WHERE vch_no IN ('P2')")
        rid = t.approve_return(self.s, self.cid, "140", 2026, 1, "rev")
        h = self.s.one("SELECT * FROM ret WHERE id=?", (rid,))
        snap = json.loads(self.s.dec(h["snapshot"]))
        self.assertEqual({x["source"] for x in snap["rows"]}, {"T1", "P1", "R1", "F1", "I2"})
        self.assertEqual(snap["totals"]["tds"], (1000 + 2000 + 20000 + 2000 + 10000) * 100)
        self.assertNotIn("AABCB2222B", h["snapshot"])
        wb = load_workbook(io.BytesIO(t.return_workbook(snap, True)))
        self.assertEqual(wb.sheetnames, ["Statement", "Deductees"])

    def test_stored_data_is_encrypted_and_audit_is_tamper_evident(self):
        self.s.commit()
        raw = (Path(self.tmp.name) / "tds.db").read_bytes()
        for secret in (b"AABCB2222B", b"ABCPM1234K", b"ABCPV4321Q", b"AAACS1234D", b"23,25,000"):
            self.assertNotIn(secret, raw)
        self.assertIn("23,25,000", [e for e in t.open_exceptions(self.s, self.cid) if e["type"] == "SALARY_SHORTFALL"][0]["explanation"])
        self.assertTrue(self.s.audit_intact())
        self.s.run("UPDATE audit SET detail='x' WHERE id=1")
        self.assertFalse(self.s.audit_intact())

class Boundaries(Base):
    def test_contractor_single_and_annual_limits(self):
        c = self.company(); self.party(c, pan="AAACS1111A", party_type="")
        self.bills(c, "contractor", [("a", "2026-05-01", 30000), ("b", "2026-05-02", 30000), ("c", "2026-05-03", 30000)])
        self.assertEqual(self.expected(c), {})
        self.bills(c, "contractor", [("d", "2026-05-04", 10000)])            # total exactly 1,00,000
        self.assertEqual(self.expected(c), {})
        self.bills(c, "contractor", [("e", "2026-05-05", 1)])                # crosses
        self.assertEqual(self.expected(c), {"a": 600, "b": 600, "c": 600, "d": 200, "e": 0})

    def test_single_bill_over_30000_and_payee_type(self):
        c = self.company(); self.party(c, "I", "AAAPA1111A"); self.party(c, "F", "AACFC3333C")
        self.bills(c, "contractor", [("a", "2026-05-01", 30001)], code="I")
        self.bills(c, "contractor", [("b", "2026-05-01", 30001)], code="F")
        self.assertEqual(self.expected(c), {"a": 300, "b": 600})

    def test_deduction_on_crossing_bill_covers_earlier_ones_without_interest(self):
        c = self.company(); self.party(c, "I", "AAAPA1111A")
        self.bills(c, "contractor", [("a", "2026-05-01", 28000), ("b", "2026-06-01", 29000), ("c", "2026-07-01", 29500),
            dict(vch_no="d", credit_date="2026-07-08", amount=20000, tds=1065, deducted_date="2026-07-08")], code="I")
        t.analyse(self.s, c, AS_OF)
        types = {e["type"] for e in t.open_exceptions(self.s, c)}
        self.assertEqual(types, {"NOT_DEPOSITED"})

    def test_rent_is_monthly(self):
        c = self.company(); self.party(c)
        self.bills(c, "rent_building", [("m", "2026-05-01", 50000), ("j1", "2026-06-01", 30000), ("j2", "2026-06-20", 30000)])
        self.assertEqual(self.expected(c), {"j1": 3000, "j2": 3000})

    def test_goods_only_excess_and_only_if_applicable(self):
        c = self.company(goods_applicable=1); self.party(c)
        self.bills(c, "goods", [("a", "2026-05-01", 4000000), ("b", "2026-06-01", 2000000)])
        self.assertEqual(self.expected(c), {"b": 1000})
        self.s.run("UPDATE company SET goods_applicable=0")
        self.assertEqual(self.expected(c), {})

    def test_financial_year_resets_and_law_changes_on_1_april(self):
        c = self.company(); self.party(c)
        self.bills(c, "professional", [("old", "2026-03-31", 40000), ("new", "2026-04-01", 40000)])
        self.assertEqual(self.expected(c), {})
        self.bills(c, "professional", [("x", "2026-03-31", 60000), ("y", "2026-04-01", 60000)])
        t.analyse(self.s, c, AS_OF)
        sect = {e["subject"].split()[0]: e["section"] for e in t.open_exceptions(self.s, c) if e["type"] != "TB_MISMATCH"}
        self.assertEqual(sect["x"], "194J")
        self.assertEqual(sect["y"], "393(1) Sl.6(iii) / 1027 (old 194J)")

    def test_payment_before_credit_picks_the_law(self):
        c = self.company(); self.party(c)
        self.bills(c, "professional", [dict(vch_no="a", credit_date="2026-04-05", paid_date="2026-03-28", amount=60000)])
        t.analyse(self.s, c, AS_OF)
        self.assertEqual(t.open_exceptions(self.s, c)[0]["section"], "194J")

    def test_lower_certificate_window_and_limit(self):
        c = self.company()
        self.party(c, ldc_nature="professional", ldc_rate="2", ldc_from="2026-05-01", ldc_to="2026-12-31", ldc_limit="100000")
        self.bills(c, "professional", [("before", "2026-04-10", 60000), ("in", "2026-05-10", 60000), ("split", "2026-06-10", 60000)])
        self.assertEqual(self.expected(c), {"before": 6000, "in": 1200, "split": 800 + 2000})

    def test_no_pan_and_nil_declaration(self):
        c = self.company(); self.party(c, "N", ""); self.party(c, "D", "AAAPA1111A", nil_decl="Y"); self.party(c, "B", "BADPAN", nil_decl="Y")
        for code in "NDB":
            self.bills(c, "interest", [(code.lower(), "2026-05-01", 100000)], code=code)
        self.assertEqual(self.expected(c), {"n": 20000, "d": 0, "b": 20000})

    def test_non_resident(self):
        c = self.company()
        self.party(c, "T", "AAJCJ1010J", resident="N", dtaa_rate="10"); self.party(c, "A", "AAJCJ1011J", resident="N")
        self.bills(c, "nr_royalty_fts", [("t", "2026-05-01", 100000)], code="T")
        self.bills(c, "nr_royalty_fts", [("a", "2026-05-01", 100000)], code="A")
        self.assertEqual(self.expected(c), {"t": 10000, "a": 20800})

    def test_advance_and_linked_credit_note(self):
        c = self.company(); self.party(c)
        self.bills(c, "professional", [dict(vch_no="adv", vch_type="advance", paid_date="2026-05-01", amount=60000),
            dict(vch_no="inv", credit_date="2026-06-01", amount=100000, adjust_ref="adv"),
            dict(vch_no="big", credit_date="2026-07-01", amount=80000),
            dict(vch_no="cn", vch_type="credit_note", credit_date="2026-07-05", amount=30000, adjust_ref="big")])
        self.assertEqual(self.expected(c), {"adv": 6000, "inv": 4000, "big": 5000})

    def test_interest_months_due_dates_fee(self):
        m = t.months_or_part
        self.assertEqual([m(day("2026-05-31"), day("2026-05-31")), m(day("2026-05-31"), day("2026-06-01")),
                          m(day("2026-05-01"), day("2026-05-31")), m(day("2025-12-15"), day("2026-01-14"))], [0, 2, 1, 2])
        co = dict(deductor_type="company")
        for d, due in [("2026-03-31", "2026-04-30"), ("2026-04-01", "2026-05-07"), ("2026-12-31", "2027-01-07")]:
            self.assertEqual(t.due_deposit(self.s, day(d), co), day(due))
        self.assertEqual(t.due_deposit(self.s, day("2026-03-31"), dict(deductor_type="government")), day("2026-04-07"))
        self.assertEqual([str(t.statement_due(self.s, 2026, q)) for q in (1, 2, 3, 4)],
                         ["2026-07-31", "2026-10-31", "2027-01-31", "2027-05-31"])
        due = day("2026-07-31")
        self.assertEqual(t.late_fee(self.s, due, day("2026-08-10"), 10_000_00), 2000_00)
        self.assertEqual(t.late_fee(self.s, due, day("2026-08-10"), 1500_00), 1500_00)
        self.assertEqual(t.late_fee(self.s, due, due, 1500_00), 0)

    def test_salary_tax(self):
        new = self.s.rule("slab", "new", day("2026-04-01")); old = self.s.rule("slab", "old", day("2026-04-01"))
        for slab, income, age, tax in [(new, 1200000, 30, 0), (new, 1210000, 30, 10400), (new, 2325000, 30, 292500),
                                       (new, 5100000, 30, 1227200), (old, 500000, 30, 0), (old, 500010, 30, 13002),
                                       (old, 1000000, 30, 117000), (old, 1000000, 65, 114400), (old, 1000000, 82, 104000)]:
            self.assertEqual(t.income_tax(slab, income * 100, age), tax * 100, (income, age))

    def test_challan_short_deposit_and_auto_allocate(self):
        c = self.company(); self.party(c)
        self.bills(c, "professional", [dict(vch_no="a", credit_date="2026-05-01", amount=60000, tds=6000, deducted_date="2026-05-01")])
        self.load(c, "challans", [dict(ref="X", paid_date="2026-06-05", code="1027", tax=5000)])
        self.assertEqual(t.auto_allocate(self.s, c, "u"), 0)          # too small, left unmatched
        self.load(c, "challans", [dict(ref="Y", paid_date="2026-06-05", code="1027", tax=6000)])
        self.assertEqual(t.auto_allocate(self.s, c, "u"), 1)
        self.assertEqual(self.s.one("SELECT challan_ref FROM txn")["challan_ref"], "Y")

    def test_classifier_and_saved_correction(self):
        self.assertEqual(t.classify("Professional fees", "audit fee")[0], "professional")
        self.assertEqual(t.classify("Machinery rent", "crane hire")[0], "rent_plant")
        self.assertEqual(t.classify("Current account", "misc")[0], "none")
        self.assertLess(t.classify("Sundry", "rent and professional charges")[1], 0.75)
        c = self.company(); self.party(c)
        row = dict(vch_no="1", credit_date="2026-05-01", amount=60000, party_code="P", ledger="Retainer X")
        self.load(c, "transactions", [row])
        t.set_nature(self.s, c, self.s.one("SELECT id FROM txn")["id"], "technical", "rev")
        self.load(c, "transactions", [dict(row, vch_no="2")])
        self.assertEqual([x["nature"] for x in self.s.all("SELECT nature FROM txn ORDER BY id")], ["technical", "technical"])

    def test_import_validation(self):
        c = self.company(); self.party(c)
        res = self.load(c, "transactions", [
            dict(vch_no="1", credit_date="31-02-2026", amount=1), dict(vch_no="2", credit_date="2026-05-01", amount="abc"),
            dict(vch_no="3", amount=5), dict(vch_no="4", credit_date="2026-05-01", amount="1,00,000.50", party_code="P", invoice_no="Z"),
            dict(vch_no="4", credit_date="2026-05-01", amount=9, party_code="P"),
            dict(vch_no="5", credit_date="01/05/2026", amount="1,00,000.50", party_code="P", invoice_no="Z")])
        self.assertEqual((res["added"], len(res["errors"])), (2, 4))
        self.assertTrue(any("possible duplicate" in w for w in res["warnings"]))
        self.assertEqual(self.s.one("SELECT amount FROM txn WHERE vch_no='4'")["amount"], 10000050)

    def test_read_csv_and_xlsx(self):
        heads, rows = t.read_table("a.csv", "Name,Amount\nRaj’s,\"1,000\"\n\n".encode("cp1252"))
        self.assertEqual((heads, rows), (["Name", "Amount"], [["Raj’s", "1,000"]]))
        heads, rows = t.read_table("a.xlsx", t.template_workbook("challans", {"challans": [["A", "", "", "2026-05-07", "1027", 5, "", ""]]}))
        self.assertEqual(heads[0], "ref")
        self.assertEqual(rows[0][5], 5)
        with self.assertRaises(ValueError):
            t.read_table("a.xls", b"x")

    def test_new_rule_row_takes_effect_from_its_date(self):
        row = self.s.one("SELECT * FROM rules WHERE kind='tds' AND key='professional' AND eff_from='2026-04-01'")
        t.add_rule(self.s, dict(kind="tds", key="professional", eff_from="2026-10-01", eff_to="",
                                data=json.dumps(dict(json.loads(row["data"]), rate="5")), legal_ref="test", source=""), "admin")
        c = self.company(); self.party(c)
        self.bills(c, "professional", [("a", "2026-09-30", 60000), ("b", "2026-10-01", 60000)])
        self.assertEqual(self.expected(c), {"a": 6000, "b": 3000})
        with self.assertRaises(ValueError):
            t.add_rule(self.s, dict(kind="tds", key="professional", eff_from="2026-10-01", data="{}", legal_ref="x"), "admin")

class Web(Base):
    def client(self, app, name, password):
        c = app.test_client()
        c.get("/login")
        with c.session_transaction() as s:
            token = s["csrf"]
        c.post("/login", data={"csrf": token, "name": name, "password": password})
        with c.session_transaction() as s:
            c.token = s["csrf"]
        return c

    def setUp(self):
        super().setUp()
        self.app = t.create_app(self.s)
        first = self.app.test_client()
        first.get("/setup")
        with first.session_transaction() as s:
            token = s["csrf"]
        first.post("/setup", data={"csrf": token, "name": "admin", "password": "password-1"})
        self.admin = self.client(self.app, "admin", "password-1")
        r = self.admin.post("/sample", data={"csrf": self.admin.token})
        self.cid = int(r.headers["Location"].split("/")[2])
        for role in ("preparer", "viewer", "reviewer"):
            self.admin.post("/users", data={"csrf": self.admin.token, "name": role, "password": "password-1", "role": role,
                                            "companies": [str(self.cid)]})
        self.admin.post("/users", data={"csrf": self.admin.token, "name": "outsider", "password": "password-1", "role": "reviewer"})

    def test_roles_isolation_and_csrf(self):
        v, out, p = (self.client(self.app, n, "password-1") for n in ("viewer", "outsider", "preparer"))
        c = self.cid
        self.assertEqual(v.get(f"/c/{c}/").status_code, 200)
        self.assertEqual(out.get(f"/c/{c}/").status_code, 403)
        self.assertEqual(out.get(f"/c/{c}/report.pdf").status_code, 403)
        eid = self.s.one("SELECT id FROM exc")["id"]
        self.assertEqual(v.post(f"/c/{c}/exception/{eid}", data={"csrf": v.token, "status": "Open"}).status_code, 403)
        self.assertEqual(p.post(f"/c/{c}/exception/{eid}", data={"csrf": p.token, "status": "Resolved", "note": "x"}).status_code, 403)
        self.assertEqual(p.post(f"/c/{c}/returns/approve", data={"csrf": p.token, "fy": 2026, "form": "140", "q": 1}).status_code, 403)
        self.assertEqual(self.admin.post(f"/c/{c}/analyse", data={}).status_code, 400)
        self.assertEqual(self.app.test_client().get(f"/c/{c}/").status_code, 302)
        self.assertEqual(self.admin.get("/", headers={"Host": "evil.example"}).status_code, 400)
        page = p.get(f"/c/{c}/returns?fy=2026&form=140&q=1").get_data(as_text=True)
        self.assertNotIn("AABCB2222B", page)
        self.assertIn("AAXXXXXX2B", page)

    def test_upload_map_import_and_remembered_layout(self):
        c, a = self.cid, self.admin
        csv = b"Ref No,Date,Amount Paid\nNEW-1,07-11-2026,500\n"
        r = a.post(f"/c/{c}/import", data={"csrf": a.token, "kind": "challans", "file": (io.BytesIO(csv), "ch.csv")})
        self.assertEqual(r.status_code, 200)
        upload = self.s.one("SELECT id FROM attachment WHERE kind LIKE 'upload:%'")["id"]
        a.post(f"/c/{c}/map", data={"csrf": a.token, "upload": upload, "m_ref": "Ref No", "m_paid_date": "Date", "m_tax": "Amount Paid"})
        self.assertEqual(self.s.one("SELECT tax FROM challan WHERE ref='NEW-1'")["tax"], 50000)
        page = a.post(f"/c/{c}/import", data={"csrf": a.token, "kind": "challans", "file": (io.BytesIO(csv), "ch.csv")}).get_data(as_text=True)
        self.assertIn("<option selected>Amount Paid</option>", page)

    def test_imported_text_is_escaped_on_screens(self):
        self.s.run("UPDATE txn SET ledger='<script>x</script>', narration='\"><img src=x onerror=y>', confidence=0.1"); self.s.commit()
        self.s.run("UPDATE company SET name='<b>Co</b>'"); self.s.commit()
        for u in ("review", "exceptions", ""):
            page = self.admin.get(f"/c/{self.cid}/{u}").get_data(as_text=True)
            self.assertNotIn("<script>x</script>", page, u)
            self.assertNotIn("<img src=x", page, u)
            self.assertNotIn("<b>Co</b>", page, u)

    def test_deduction_before_the_first_rule_is_reported_not_crashed(self):
        self.s.run("UPDATE txn SET credit_date='2024-06-01', paid_date=NULL, deducted_date='2024-06-01' WHERE vch_no='T1'")
        t.analyse(self.s, self.cid, AS_OF)
        self.assertTrue(any(e["type"] == "NO_RULE" for e in t.open_exceptions(self.s, self.cid)))

    def test_every_screen_and_download(self):
        a, c = self.admin, self.cid
        urls = ["/", "/rules", "/users", "/audit", "/template", "/company/new", f"/company/{c}/edit"]
        urls += [f"/c/{c}/{u}" for u in ("", "import", "review", "exceptions", "challans", "recon", "returns", "reports",
                 "report.pdf?fy=2026", "report.xlsx?fy=2026", "annual.xlsx?fy=2026", "returns?fy=2025&form=26Q&q=4")]
        urls += [f"/c/{c}/exception/{e['id']}" for e in self.s.all("SELECT id FROM exc")]
        for u in urls:
            self.assertEqual(a.get(u).status_code, 200, u)

    def test_review_approve_file_and_bad_input(self):
        a, c, tok = self.admin, self.cid, self.admin.token
        txn = self.s.one("SELECT id FROM txn WHERE vch_no='U1'")["id"]
        a.post(f"/c/{c}/review", data={"csrf": tok, "id": txn, "nature": "none"})
        self.assertIsNone(self.s.one("SELECT 1 FROM exc WHERE type='NEEDS_REVIEW'"))
        self.s.run("UPDATE txn SET tds=0 WHERE vch_no='P2'"); self.s.commit()
        a.post(f"/c/{c}/returns/approve", data={"csrf": tok, "fy": 2026, "form": "140", "q": 1})
        rid = self.s.one("SELECT id FROM ret")["id"]
        self.assertEqual(a.post(f"/c/{c}/returns/{rid}/filed", data={"csrf": tok, "token": "T", "date": "nonsense"}).status_code, 400)
        a.post(f"/c/{c}/returns/{rid}/filed", data={"csrf": tok, "token": "T1", "date": "2026-07-30", "ack": "A"})
        self.assertEqual(self.s.one("SELECT status FROM ret")["status"], "Filed")
        self.assertEqual(a.get(f"/c/{c}/returns/{rid}/excel").status_code, 200)
        self.assertEqual(a.get(f"/c/{c}/report.pdf?fy=abc").status_code, 400)
        a.post(f"/c/{c}/delete", data={"csrf": tok, "confirm": t.SAMPLE_COMPANY["name"]})
        for table in ("company", "txn", "party", "exc", "ret", "salary"):
            self.assertIsNone(self.s.one(f"SELECT 1 FROM {table}"), table)
        self.assertTrue(self.s.audit_intact())

if __name__ == "__main__":
    unittest.main()
