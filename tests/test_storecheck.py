import re, csv, io, json, os, sys, tempfile, unittest, zipfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import storecheck as sc
from decimal import Decimal

ROOT = os.path.join(os.path.dirname(__file__), "..")
S = lambda *p: os.path.join(ROOT, *p)


from pathlib import Path


def LJ(p):
    return json.loads(Path(p).read_text(encoding="utf-8"))


def WJ(p, o):
    Path(p).write_text(json.dumps(o, ensure_ascii=False), encoding="utf-8")


def rd(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def mk_xlsx(path, rows):
    strings, cells = [], []
    for ri, row in enumerate(rows, 1):
        cs = ""
        for ci, v in enumerate(row):
            if v not in strings:
                strings.append(v)
            cs += f'<c r="{chr(65+ci)}{ri}" t="s"><v>{strings.index(v)}</v></c>'
        cells.append(f'<row r="{ri}">{cs}</row>')
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("xl/sharedStrings.xml", f'<sst {ns}>' + "".join(f"<si><t>{s}</t></si>" for s in strings) + "</sst>")
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet {ns}><sheetData>' + "".join(cells) + "</sheetData></worksheet>")


class Num(unittest.TestCase):
    def test_forms(self):
        for s, want in [("1,299.00", "1299.00"), ("٢٤٩٫٥٠", "249.50"), ("SAR 189", "189"), ("1.299,50", "1299.50"),
                        ("12,5", "12.5"), ("1,299", "1299")]:
            self.assertEqual(sc.num(s), Decimal(want), s)
        for s in ["ask", "", None, "-"]:
            self.assertIsNone(sc.num(s), s)

    def test_key(self):
        self.assertEqual(sc.key("#100002"), "100002")
        self.assertEqual(sc.key("INV-000123"), "inv|123")  # letters are kept now
        self.assertNotEqual(sc.key("INV-1001-2002"), sc.key("2002"))  # Pally: these merged silently
        self.assertEqual(sc.key("١٠٠٠٠٢"), "100002")


class Recon(unittest.TestCase):
    def run_sample(self):
        out = tempfile.mkdtemp()
        rc = sc.main(["recon", "--orders", S("sample/orders.csv"), "--invoices", S("sample/invoices.csv"),
                      "--map", S("examples/recon_map.json"), "--out", out])
        self.assertEqual(rc, 0)
        return rd(os.path.join(out, "findings.csv"))

    def test_planted_findings_each_found_once(self):
        kinds = sorted(f["finding"] for f in self.run_sample())
        self.assertEqual(kinds, ["amount_mismatch", "cancelled_but_invoiced", "duplicate_invoice",
                                 "missing_invoice", "orphan_invoice"])

    def test_arabic_digit_order_matches(self):
        self.assertFalse([f for f in self.run_sample() if f["order_id"] == "100062"])

    def test_cancelled_without_invoice_is_not_missing(self):
        miss = {f["order_id"] for f in self.run_sample() if f["finding"] == "missing_invoice"}
        self.assertEqual(miss, {"100061"})

    def test_missing_column_is_clear_error(self):
        m = LJ(S("examples/recon_map.json"))
        m["orders"]["total"] = "nope"
        d = tempfile.mkdtemp(); p = os.path.join(d, "m.json"); WJ(p, m)
        rc = sc.main(["recon", "--orders", S("sample/orders.csv"), "--invoices", S("sample/invoices.csv"), "--map", p, "--out", d])
        self.assertEqual(rc, 2)

    def test_xlsx_input_same_result(self):
        d = tempfile.mkdtemp()
        with open(S("sample/orders.csv"), encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        mk_xlsx(os.path.join(d, "o.xlsx"), rows)
        rc = sc.main(["recon", "--orders", os.path.join(d, "o.xlsx"), "--invoices", S("sample/invoices.csv"),
                      "--map", S("examples/recon_map.json"), "--out", d])
        self.assertEqual(rc, 0)
        self.assertEqual(len(rd(os.path.join(d, "findings.csv"))), 5)

    def test_duplicate_order_id(self):
        d = tempfile.mkdtemp()
        Path(os.path.join(d, "o.csv")).write_text("order_number,created,total_amount,status\n1,x,10,ok\n1,x,10,ok\n", encoding="utf-8")
        Path(os.path.join(d, "i.csv")).write_text("invoice_no,store_order_ref,invoice_date,grand_total\nA,1,x,10\n", encoding="utf-8")
        sc.main(["recon", "--orders", d + "/o.csv", "--invoices", d + "/i.csv", "--map", S("examples/recon_map.json"), "--out", d])
        self.assertIn("duplicate_order_id", [f["finding"] for f in rd(d + "/findings.csv")])

    def test_missing_file(self):
        self.assertEqual(sc.main(["recon", "--orders", "/nope.csv", "--invoices", "/nope2.csv",
                                  "--map", S("examples/recon_map.json"), "--out", tempfile.mkdtemp()]), 2)


class Catalog(unittest.TestCase):
    def go(self):
        out = tempfile.mkdtemp()
        rc = sc.main(["catalog", "--supplier", S("sample/supplier.csv"), "--template", S("sample/salla_template_example.csv"),
                      "--map", S("examples/catalog_map.json"), "--out", out])
        self.assertEqual(rc, 0)
        return rd(out + "/import_ready.csv"), rd(out + "/needs_review.csv")

    def test_split(self):
        ready, review = self.go()
        self.assertEqual([r["رمز المنتج"] for r in ready], ["BL-600", "KT-17"])
        self.assertEqual(len(review), 4)

    def test_cleaning(self):
        ready, _ = self.go()
        self.assertEqual(ready[1]["سعر المنتج"], "249.50")
        self.assertEqual(ready[0]["تصنيف المنتج"], "المطبخ")
        self.assertEqual(ready[0]["نوع الصنف"], "منتج")

    def test_review_reasons(self):
        _, review = self.go()
        text = " | ".join(r["issues"] for r in review)
        for part in ["is not a number", "not a web link", "already on row", "اسم المنتج: missing"]:
            self.assertIn(part, text)

    def test_all_template_columns_kept(self):
        ready, _ = self.go()
        hdr = Path(S("sample/salla_template_example.csv")).read_text(encoding="utf-8-sig").strip().split(",")
        self.assertEqual(list(ready[0].keys()), hdr)

    def test_template_column_named_issues_keeps_user_data(self):
        d = tempfile.mkdtemp()
        hdr = Path(S("sample/salla_template_example.csv")).read_text(encoding="utf-8-sig").splitlines()[0]
        Path(d + "/t.csv").write_text(hdr + ",issues\n", encoding="utf-8")
        m = LJ(S("examples/catalog_map.json"))
        m["columns"]["issues"] = "Details"
        Path(d + "/m.json").write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
        self.assertEqual(sc.main(["catalog", "--supplier", S("sample/supplier.csv"), "--template", d + "/t.csv",
                                  "--map", d + "/m.json", "--out", d + "/o"]), 0)
        with open(d + "/o/needs_review.csv", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0][-1], "issues")
        self.assertEqual(rows[0][-2], "issues")  # the template column, then ours
        with open(S("sample/supplier.csv"), encoding="utf-8-sig", newline="") as f:
            details = {r["Details"] for r in csv.DictReader(f) if r["Details"]}
        for r in rows[1:]:
            self.assertNotEqual(r[-1], r[-2])           # our reasons are not the user's cell
            self.assertTrue(r[-1] and (r[-2] == "" or r[-2] in details), r)

    def test_bad_template_column(self):
        m = LJ(S("examples/catalog_map.json"))
        m["columns"]["عمود غلط"] = "Item"
        d = tempfile.mkdtemp(); p = d + "/m.json"; WJ(p, m)
        self.assertEqual(sc.main(["catalog", "--supplier", S("sample/supplier.csv"), "--template", S("sample/salla_template_example.csv"),
                                  "--map", p, "--out", d]), 2)

    def test_cp1256_supplier(self):
        d = tempfile.mkdtemp()
        Path(d + "/s.csv").write_bytes("Item,Price,Code\nمكنسة,100,A1\n".encode("cp1256"))
        m = {"columns": {"اسم المنتج": "Item", "سعر المنتج": "Price", "رمز المنتج": "Code"}, "price_columns": ["سعر المنتج"],
             "sku_column": "رمز المنتج", "required": ["اسم المنتج"]}
        WJ(d + "/m.json", m)
        sc.main(["catalog", "--supplier", d + "/s.csv", "--template", S("sample/salla_template_example.csv"), "--map", d + "/m.json", "--out", d])
        self.assertEqual(rd(d + "/import_ready.csv")[0]["اسم المنتج"], "مكنسة")


class FormulaSafety(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        Path(self.d + "/o.csv").write_text("order_number,created,total_amount,status\n1,x,10,ok\n", encoding="utf-8")
        Path(self.d + "/i.csv").write_text(
            "invoice_no,store_order_ref,invoice_date,grand_total\n=HYPERLINK(\"http://x\"),1,x,11\n@SUM(A1),99,x,-5\n+1+1,98,x,3\n", encoding="utf-8")

    def run_recon(self, *extra):
        sc.main(["recon", "--orders", self.d + "/o.csv", "--invoices", self.d + "/i.csv",
                 "--map", S("examples/recon_map.json"), "--out", self.d, *extra])
        return rd(self.d + "/findings.csv")

    def test_default_prefixes_formula_cells(self):
        nums = {f["invoice_number"] for f in self.run_recon()}
        self.assertIn("'=HYPERLINK(\"http://x\")", nums)
        self.assertIn("'@SUM(A1)", nums)
        self.assertIn("'+1+1", nums)
        self.assertFalse([n for n in nums if n and n[0] in "=+-@"])

    def test_negative_number_left_alone(self):
        self.assertIn("-5", {f["invoice_total"] for f in self.run_recon()})

    def test_raw_flag_keeps_original(self):
        nums = {f["invoice_number"] for f in self.run_recon("--raw")}
        self.assertIn("@SUM(A1)", nums)

    def test_safe_cell_unit(self):
        for v in ["=1", "+a", "-a", "@x", "\tx", "\r1"]:
            self.assertEqual(sc.safe_cell(v), "'" + v)
        for v in ["abc", "", "-12.50", "+3", "١٢"]:
            self.assertEqual(sc.safe_cell(v), v)


class MultiGroupRefs(unittest.TestCase):
    def test_multi_group_refs_never_merge(self):
        # cyber: "100-2001" and "555-2001" both keyed to "|2001". Every digit group is kept now.
        d = tempfile.mkdtemp()
        Path(d + "/o.csv").write_text("order_number,created,total_amount,status\n100-2001,x,10,ok\n", encoding="utf-8")
        Path(d + "/i.csv").write_text(
            "invoice_no,store_order_ref,invoice_date,grand_total\nINV1,555-2001,x,11\n", encoding="utf-8")
        sc.main(["recon", "--orders", d + "/o.csv", "--invoices", d + "/i.csv",
                 "--map", S("examples/recon_map.json"), "--out", d])
        kinds = {f["finding"] for f in rd(d + "/findings.csv")}
        self.assertIn("missing_invoice", kinds)
        self.assertIn("orphan_invoice", kinds)
        self.assertEqual(sc.key("100-2001"), "100|2001")
        self.assertEqual(sc.key("#100002"), sc.key("100002"))


class Caps(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.keep = (sc.MAX_ROWS, sc.MAX_CELLS, sc.MAX_PART_MB, sc.MAX_FILE_MB)

    def tearDown(self):
        sc.MAX_ROWS, sc.MAX_CELLS, sc.MAX_PART_MB, sc.MAX_FILE_MB = self.keep

    def err(self, path):
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(path)
        return str(cm.exception)

    def raw_xlsx(self, name, sheet, sst=None):
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        p = self.d + "/" + name
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            if sst is not None:
                z.writestr("xl/sharedStrings.xml", sst)
            z.writestr("xl/worksheets/sheet1.xml", sheet.replace("NS", ns))
        return p

    def test_zip_bomb_part_refused(self):
        row = '<row r="1"><c r="A1" t="inlineStr"><is><t>' + "a" * 1000 + "</t></is></c></row>"
        p = self.raw_xlsx("bomb.xlsx", "<worksheet NS><sheetData>" + row * 3000 + "</sheetData></worksheet>")
        self.assertLess(os.path.getsize(p), 100000)
        sc.MAX_PART_MB = 1
        self.assertIn("after unzipping", self.err(p))

    def test_actual_bytes_counted_not_header(self):
        row = '<row r="1"><c r="A1" t="inlineStr"><is><t>' + "a" * 1000 + "</t></is></c></row>"
        p = self.raw_xlsx("b2.xlsx", "<worksheet NS><sheetData>" + row * 3000 + "</sheetData></worksheet>")
        sc.MAX_PART_MB = 0.002
        self.assertTrue(self.err(p))

    def test_row_cap(self):
        Path(self.d + "/r.csv").write_text("a,b\n" + "1,2\n" * 50, encoding="utf-8")
        sc.MAX_ROWS = 10
        self.assertIn("more than 10 rows", self.err(self.d + "/r.csv"))

    def test_cell_cap(self):
        Path(self.d + "/c.csv").write_text("a,b,c\n" + "1,2,3\n" * 50, encoding="utf-8")
        sc.MAX_CELLS = 30
        self.assertIn("cells", self.err(self.d + "/c.csv"))

    def test_file_size_cap(self):
        Path(self.d + "/f.csv").write_text("a\n" + "x\n" * 2000, encoding="utf-8")
        sc.MAX_FILE_MB = 0.001
        self.assertIn("larger than", self.err(self.d + "/f.csv"))

    def test_huge_csv_field(self):
        Path(self.d + "/h.csv").write_text("a,b\n" + "x" * 200000 + ",1\n", encoding="utf-8")
        self.assertIn("CSV problem", self.err(self.d + "/h.csv"))

    def test_too_many_columns_ref(self):
        p = self.raw_xlsx("w.xlsx", '<worksheet NS><sheetData><row r="1"><c r="ZZZ1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>')
        self.assertIn("columns", self.err(p))

    def test_cell_without_ref_ok(self):
        p = self.raw_xlsx("n.xlsx", '<worksheet NS><sheetData><row><c t="inlineStr"><is><t>a</t></is></c><c t="inlineStr"><is><t>b</t></is></c></row><row><c><v>1</v></c><c><v>2</v></c></row></sheetData></worksheet>')
        h, rows = sc.read_table(p)
        self.assertEqual((h, rows[0]["b"]), (["a", "b"], "2"))

    def test_sst_index_out_of_range_and_non_numeric(self):
        sst = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si></sst>'
        for bad in ("5", "x", "-1"):
            p = self.raw_xlsx("s.xlsx", f'<worksheet NS><sheetData><row r="1"><c r="A1" t="s"><v>{bad}</v></c></row></sheetData></worksheet>', sst)
            self.assertIn("damaged", self.err(p), bad)

    def test_broken_xml_and_not_zip(self):
        p = self.raw_xlsx("x.xlsx", "<worksheet><sheetData><row>")
        self.assertIn("damaged", self.err(p))
        Path(self.d + "/z.xlsx").write_bytes(b"not a zip")
        self.assertIn("not a valid", self.err(self.d + "/z.xlsx"))

    def test_doctype_refused(self):
        p = self.raw_xlsx("d.xlsx", '<!DOCTYPE x [<!ENTITY a "aaaa">]><worksheet NS><sheetData/></worksheet>')
        self.assertIn("DOCTYPE", self.err(p))

    def test_utf16_csv_with_bom(self):
        Path(self.d + "/u.csv").write_bytes("a,b\nمرحبا,2\n".encode("utf-16"))
        h, rows = sc.read_table(self.d + "/u.csv")
        self.assertEqual(rows[0]["a"], "مرحبا")

    def test_nul_bytes_refused(self):
        Path(self.d + "/n.csv").write_bytes(b"a,b\n1\x00,2\n")
        self.assertIn("binary", self.err(self.d + "/n.csv"))

    def test_cp1256_late_bad_byte_no_duplicate_rows(self):
        body = "a,b\n" + "1,2\n" * 20000 + "مرحبا,3\n"
        Path(self.d + "/l.csv").write_bytes(body.encode("cp1256"))
        h, rows = sc.read_table(self.d + "/l.csv")
        self.assertEqual(len(rows), 20001)
        self.assertEqual(rows[-1]["a"], "مرحبا")

    def test_header_reader_shares_logic(self):
        Path(self.d + "/t.csv").write_bytes("اسم;سعر\n".encode("cp1256"))
        self.assertEqual(sc.read_header(self.d + "/t.csv"), ["اسم", "سعر"])
        Path(self.d + "/e.csv").write_text("", encoding="utf-8")
        with self.assertRaises(sc.UserError):
            sc.read_header(self.d + "/e.csv")


class MapErrors(unittest.TestCase):
    def run_map(self, mutate, cmd="recon"):
        d = tempfile.mkdtemp()
        m = LJ(S("examples/recon_map.json" if cmd == "recon" else "examples/catalog_map.json"))
        m = mutate(m)
        WJ(d + "/m.json", m)
        if cmd == "recon":
            args = ["recon", "--orders", S("sample/orders.csv"), "--invoices", S("sample/invoices.csv")]
        else:
            args = ["catalog", "--supplier", S("sample/supplier.csv"), "--template", S("sample/salla_template_example.csv")]
        return sc.main(args + ["--map", d + "/m.json", "--out", d])

    def test_bad_maps_all_exit_2(self):
        cases = [lambda m: {k: v for k, v in m.items() if k != "orders"},
                 lambda m: {**m, "orders": {"id": "order_number"}},
                 lambda m: {**m, "orders": "x"},
                 lambda m: {**m, "tolerance": "abc"},
                 lambda m: {**m, "tolerance": "-1"},
                 lambda m: {**m, "tolerance": "NaN"},
                 lambda m: {**m, "cancelled_statuses": "ملغي"},
                 lambda m: [1, 2]]
        for i, f in enumerate(cases):
            self.assertEqual(self.run_map(f), 2, i)

    def test_bad_catalog_maps_exit_2(self):
        cases = [lambda m: {k: v for k, v in m.items() if k != "columns"},
                 lambda m: {**m, "columns": []},
                 lambda m: {**m, "required": "اسم المنتج"},
                 lambda m: {**m, "fixed": 5}]
        for i, f in enumerate(cases):
            self.assertEqual(self.run_map(f, "catalog"), 2, i)

    def test_invalid_json(self):
        d = tempfile.mkdtemp()
        Path(d + "/m.json").write_text("{nope", encoding="utf-8")
        self.assertEqual(sc.main(["recon", "--orders", S("sample/orders.csv"), "--invoices", S("sample/invoices.csv"),
                                  "--map", d + "/m.json", "--out", d]), 2)


class Polish(unittest.TestCase):
    def test_clip(self):
        self.assertEqual(sc.clip("abc"), "abc")
        c = sc.clip("x" * 1000)
        self.assertLess(len(c), 260)
        self.assertIn("800 more characters", c)
        self.assertNotIn("\n", sc.clip("a\nb\x00c"))

    def test_long_values_clipped_in_details_and_errors(self):
        d = tempfile.mkdtemp()
        Path(d + "/o.csv").write_text("order_number,created,total_amount,status\n1,x," + "9" * 5000 + "x,ok\n", encoding="utf-8")
        Path(d + "/i.csv").write_text("invoice_no,store_order_ref,invoice_date,grand_total\nA,1,x,10\n", encoding="utf-8")
        sc.main(["recon", "--orders", d + "/o.csv", "--invoices", d + "/i.csv", "--map", S("examples/recon_map.json"), "--out", d])
        for f in rd(d + "/findings.csv"):
            self.assertLess(len(f["detail"]), 450)
        m = LJ(S("examples/recon_map.json")); m["orders"]["total"] = "c" * 5000
        WJ(d + "/m.json", m)
        with self.assertRaises(sc.UserError) as cm:
            sc.recon(type("A", (), dict(orders=d + "/o.csv", invoices=d + "/i.csv", map=d + "/m.json", out=d)))
        self.assertLess(len(str(cm.exception)), 900)

    def test_late_doctype_refused(self):
        d = tempfile.mkdtemp()
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        filler = "<!-- " + "x" * 100000 + " -->"
        with zipfile.ZipFile(d + "/l.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><sheetData/>{filler}<!DOCTYPE x></worksheet>")
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(d + "/l.xlsx")
        self.assertIn("DOCTYPE", str(cm.exception))

    def test_doctype_split_across_chunks(self):
        d = tempfile.mkdtemp()
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        pad = "x" * (65536 - len(f"<worksheet {ns}><!--  -->") - 4)
        with zipfile.ZipFile(d + "/s.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><!-- {pad} --><!ENTITY a 'b'><sheetData/></worksheet>")
        with self.assertRaises(sc.UserError):
            sc.read_table(d + "/s.xlsx")


class V014(unittest.TestCase):
    def go(self, orders, invoices):
        d = tempfile.mkdtemp()
        Path(d + "/o.csv").write_text("order_number,created,total_amount,status\n" + orders, encoding="utf-8")
        Path(d + "/i.csv").write_text("invoice_no,store_order_ref,invoice_date,grand_total\n" + invoices, encoding="utf-8")
        sc.main(["recon", "--orders", d + "/o.csv", "--invoices", d + "/i.csv", "--map", S("examples/recon_map.json"), "--out", d])
        return rd(d + "/findings.csv")

    def test_m3_negative_forms(self):
        for s, want in [("(500)", "-500"), ("\u2212500", "-500"), ("-500", "-500"), ("SAR (1,299.00)", "-1299.00"), ("500", "500")]:
            self.assertEqual(sc.num(s), Decimal(want), s)
        for s in ["NaN", "Infinity", "()"]:
            self.assertIsNone(sc.num(s), s)

    def test_m3_bracket_total_is_a_mismatch_not_a_match(self):
        f = self.go("1,x,500,ok\n", "A,1,x,(500)\n")
        self.assertEqual([x["finding"] for x in f], ["amount_mismatch"])

    def test_l5_float_ized_refs(self):
        for ref in ("1001.0", "1001", "1,001", "\u0661\u0660\u0660\u0661\u066b\u0660"):
            self.assertEqual(sc.key(ref), "1001", ref)
        self.assertEqual(sc.key("INV1001.0"), "inv|1001")  # letters are kept now
        self.assertEqual(sc.key("0"), "0")
        self.assertEqual(self.go("1001,x,10,ok\n", "A,1001.0,x,10\n"), [])

    def test_prefixed_refs_never_merge_across_files(self):
        # Pally: "INV-1001-2002" and "2002" shared one key. Now the invoice is an orphan, not a false match.
        f = self.go("2002,x,10,ok\n", "A,INV-1001-2002,x,10\n")
        self.assertEqual({x["finding"] for x in f}, {"orphan_invoice", "missing_invoice"})

    def test_same_key_different_spelling_flagged_ambiguous(self):
        f = self.go("1001,x,10,ok\n", "A,#1001,x,10\nB,1001,x,10\n")
        self.assertIn("ambiguous_ref", {x["finding"] for x in f})

    def test_output_never_overwrites_input(self):
        d = tempfile.mkdtemp()
        Path(d + "/o.csv").write_text("order_number,created,total_amount,status\n1,x,10,ok\n", encoding="utf-8")
        Path(d + "/i.csv").write_text("invoice_no,store_order_ref,invoice_date,grand_total\nA,1,x,10\n", encoding="utf-8")
        os.link(d + "/o.csv", d + "/findings.csv")
        rc = sc.main(["recon", "--orders", d + "/o.csv", "--invoices", d + "/i.csv", "--map", S("examples/recon_map.json"), "--out", d])
        self.assertEqual(rc, 2)
        self.assertEqual(Path(d + "/o.csv").read_text(encoding="utf-8"), "order_number,created,total_amount,status\n1,x,10,ok\n")

    def test_formula_like_header_guarded(self):
        d = tempfile.mkdtemp()
        Path(d + "/o.csv").write_text('=CMD,x,10,ok\n', encoding="utf-8")
        Path(d + "/i.csv").write_text("invoice_no,store_order_ref,invoice_date,grand_total\nA,1,x,10\n", encoding="utf-8")
        # header of orders is replaced below; instead check findings.csv header via a crafted input is awkward,
        # so verify write_csv directly
        import io as _io
        sc.write_csv(d + "/t.csv", ["=HYPERLINK", "b"], [])
        with open(d + "/t.csv", encoding="utf-8-sig") as fh:
            first = next(csv.reader(fh))
        self.assertTrue(first[0].startswith("'=HYPERLINK"), first)

    def test_first_sheet_is_tab_order_not_filename_order(self):
        d = tempfile.mkdtemp()
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        rel = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        rid = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        p = d + "/o.xlsx"
        hdr = "".join(f'<c r="{c}1" t="inlineStr"><is><t>{v}</t></is></c>'
                      for c, v in zip("ABCD", ["order_number", "created", "total_amount", "status"]))
        row = "".join(f'<c r="{c}2" t="inlineStr"><is><t>{v}</t></is></c>'
                      for c, v in zip("ABCD", ["1", "x", "10", "ok"]))
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("xl/workbook.xml", f'<workbook {ns} {rid}><sheets>'
                       '<sheet name="First" sheetId="1" r:id="rId1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships {rel}>'
                       '<Relationship Id="rId1" Target="worksheets/sheet2.xml"/></Relationships>')
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><sheetData></sheetData></worksheet>")
            z.writestr("xl/worksheets/sheet2.xml",
                       f"<worksheet {ns}><sheetData><row r='1'>{hdr}</row><row r='2'>{row}</row></sheetData></worksheet>")
        Path(d + "/i.csv").write_text("invoice_no,store_order_ref,invoice_date,grand_total\nA,1,x,10\n", encoding="utf-8")
        rc = sc.main(["recon", "--orders", p, "--invoices", d + "/i.csv", "--map", S("examples/recon_map.json"), "--out", d])
        self.assertEqual(rc, 0)
        self.assertEqual(rd(d + "/findings.csv"), [])

    def test_l6_empty_refs_do_not_collide(self):
        f = self.go(",x,10,ok\n,x,20,ok\n1,x,5,ok\n", "A,,x,10\nB,,x,20\nC,1,x,5\n")
        self.assertEqual(sorted(x["finding"] for x in f), ["missing_reference"] * 4)

    def test_info_echoed_columns_clipped(self):
        big = "z" * 3000
        f = self.go(f"1,x,10,{big}\n", f"{big},1,x,{big}\n")
        for x in f:
            for c in ("order_id", "order_total", "order_status", "invoice_number", "invoice_total"):
                self.assertLess(len(x[c]), 120, c)

    def test_negative_price_goes_to_review(self):
        d = tempfile.mkdtemp()
        Path(d + "/s.csv").write_text("Item,Category,Price (SAR),Cost,Code,Photo,Details\nA,kitchen,(50),1,A1,https://x.io/a.jpg,d\n", encoding="utf-8")
        sc.main(["catalog", "--supplier", d + "/s.csv", "--template", S("sample/salla_template_example.csv"),
                 "--map", S("examples/catalog_map.json"), "--out", d])
        self.assertIn("is negative", rd(d + "/needs_review.csv")[0]["issues"])


class WorkedExample(unittest.TestCase):
    def test_committed_output_matches_fresh_run(self):
        d = tempfile.mkdtemp()
        sc.main(["recon", "--orders", S("sample/orders.csv"), "--invoices", S("sample/invoices.csv"),
                 "--map", S("examples/recon_map.json"), "--out", d + "/r"])
        sc.main(["catalog", "--supplier", S("sample/supplier.csv"), "--template", S("sample/salla_template_example.csv"),
                 "--map", S("examples/catalog_map.json"), "--out", d + "/c"])
        for sub, name in (("r", "recon"), ("c", "catalog")):
            for f in os.listdir(d + "/" + sub):
                self.assertEqual(Path(d, sub, f).read_bytes(), Path(S("examples/output"), name, f).read_bytes(), f)

    def test_readme_numbers(self):
        txt = Path(S("README.md")).read_text(encoding="utf-8")
        for needle in ("62 orders and 54 invoices", "2 ready for import, 4 need a decision"):
            self.assertIn(needle, txt)


class Round4(unittest.TestCase):
    MAP = {"orders": {"id": "id", "total": "total", "status": "st"}, "invoices": {"order_ref": "ref", "number": "number", "total": "total"}}

    def _go(self, orders, invs):
        d = tempfile.mkdtemp()
        o, i, m, out = d + "/o.csv", d + "/i.csv", d + "/m.json", d + "/out"
        for pth, txt in ((o, orders), (i, invs)):
            with open(pth, "w", encoding="utf-8") as f:
                f.write(txt)
        with open(m, "w") as f:
            json.dump(self.MAP, f)
        sc.main(["recon", "--orders", o, "--invoices", i, "--map", m, "--out", out])
        with open(out + "/findings.csv", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        with open(out + "/summary.md", encoding="utf-8") as f:
            return rows, f.read()

    def test_same_key_two_spellings_in_one_file_flagged_not_compared(self):
        rows, _ = self._go("id,total,st\nINV-001-002,100,paid\n", "ref,number,total\nINV-1-2,A,90\nINV-001-002,B,100\n")
        kinds = {r["finding"] for r in rows}
        self.assertIn("ambiguous_ref", kinds)
        self.assertNotIn("amount_mismatch", kinds)

    def test_cross_file_spelling_difference_still_compared(self):
        rows, _ = self._go("id,total,st\nINV-001-002,100,paid\n", "ref,number,total\nINV-1-2,A,90\n")
        self.assertEqual([r["finding"] for r in rows], ["amount_mismatch"])
        rows, _ = self._go("id,total,st\nINV-001-002,100,paid\n", "ref,number,total\nINV-1-2,A,100\n")
        self.assertEqual(rows, [])

    def test_two_invoices_one_order_no_amount_guess(self):
        rows, _ = self._go("id,total,st\nA1,100,paid\n", "ref,number,total\nA1,X,40\nA1,Y,60\n")
        self.assertEqual({r["finding"] for r in rows}, {"duplicate_invoice"})

    def test_blank_total_is_unknown(self):
        rows, _ = self._go("id,total,st\nA1,100,paid\n", "ref,number,total\nA1,X,\n")
        self.assertIn("unknown", rows[0]["detail"])

    def test_uncached_formula_warns_in_summary(self):
        d = tempfile.mkdtemp(); p = d + "/o.xlsx"
        ns = "xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'"
        sheet = (f"<worksheet {ns}><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>id</t></is></c><c r='B1' t='inlineStr'><is><t>total</t></is></c><c r='C1' t='inlineStr'><is><t>st</t></is></c></row>"
                 "<row r='2'><c r='A2' t='inlineStr'><is><t>A1</t></is></c><c r='B2'><f>50*2</f></c><c r='C2' t='inlineStr'><is><t>paid</t></is></c></row></sheetData></worksheet>")
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", sheet)
        i, m, out = d + "/i.csv", d + "/m.json", d + "/out"
        with open(i, "w") as f:
            f.write("ref,number,total\nA1,X,100\n")
        with open(m, "w") as f:
            json.dump(self.MAP, f)
        sc.main(["recon", "--orders", p, "--invoices", i, "--map", m, "--out", out])
        with open(out + "/summary.md", encoding="utf-8") as f:
            self.assertIn("no saved result", f.read())


class NumForms(unittest.TestCase):
    _num = staticmethod(sc.num)
    def test_exponent_hex_underscore_are_unreadable(self):
        for bad in ("1e3", "1E+03", "1e-2", "0x10", "0X1F", "1_000", "5 e 3", "1\uff453", "1\u04353", "2\u00d7 3"):
            self.assertIsNone(sc.num(bad), bad)

    def test_label_strip_and_single_number(self):
        from decimal import Decimal
        # label punctuation and one label are fine
        for good, want in (("EGP. 100", "100"), ("EGP.1000", "1000"), ("100 \u062c.\u0645", "100"),
                           ("SAR 1,234.50", "1234.50"), ("1\u00a0234,50", "1234.50"), ("1.234,50", "1234.50"),
                           ("Total: 100", "100"), ("\u22125", "-5")):
            self.assertEqual(self._num(good), Decimal(want), good)
        # two separate numbers are unreadable, never merged or guessed
        for bad in ("Qty 2 Total 100", "1 \u062c.\u0645 000", "5 - 3", "1 23", "Qty 2 100", "12 3 4", "50 CR", "50 DR", "50 cr.", "CR 50", "(50 CR)", "#12 150", "100 200", "10 100", "12 100 pcs", "EGP 1 234 SAR"):
            self.assertIsNone(self._num(bad), bad)
        # space-grouped thousands read as one number
        for good, want in (("1 000", "1000"), ("1 234,50", "1234.50"), ("12 345,67", "12345.67"), ("1 234 567,89", "1234567.89"),
                           ("EGP 1 234", "1234"), ("1\u202f234", "1234"), ("1\u2009234", "1234"), ("1 234,50 \u0631.\u0633", "1234.50"),
                           ("\u0661 \u0662\u0663\u0664", "1234")):
            self.assertEqual(self._num(good), Decimal(want), good)

    def test_currency_labels_and_normal_amounts_still_read(self):
        from decimal import Decimal
        for good, want in (("EGP 100", "100"), ("100 EGP", "100"), ("1,234.50", "1234.50"), ("LE 75.5", "75.5"), ("(500)", "-500"), ("٣٥٠", "350")):
            self.assertEqual(sc.num(good), Decimal(want), good)


class CiPinned(unittest.TestCase):
    def test_workflow_actions_pinned_to_sha(self):
        with open(os.path.join(ROOT, ".github", "workflows", "ci.yml"), encoding="utf-8") as f:
            uses = re.findall(r"uses:\s*(\S+)", f.read())
        self.assertTrue(uses)
        for u in uses:
            self.assertRegex(u, r"@[0-9a-f]{40}$")


class ReaderEdges(unittest.TestCase):
    def read(self, text):
        d = tempfile.mkdtemp()
        p = os.path.join(d, "x.csv")
        Path(p).write_text(text, encoding="utf-8")
        return p

    def test_duplicate_column_names_refused(self):
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(self.read("a,a\n1,2\n"))
        self.assertIn("appears more than once", str(cm.exception))

    def test_one_blank_column_name_ok_two_refused(self):
        h, rows = sc.read_table(self.read("a,\n1,2\n"))
        self.assertEqual(rows[0][""], "2")
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(self.read(",,x\n1,2,3\n"))
        self.assertIn("no name", str(cm.exception))

    def test_column_named_like_internal_keys_keeps_user_data(self):
        h, rows = sc.read_table(self.read("_row,_name,_norm,_id\nx,y,z,w\n"))
        self.assertEqual([rows[0][k] for k in h], ["x", "y", "z", "w"])
        self.assertEqual(rows[0]["\x00row"], 2)


class MetaBomb(unittest.TestCase):
    def _xlsx(self, workbook_xml):
        d = tempfile.mkdtemp()
        p = d + "/b.xlsx"
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", workbook_xml)
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>a</t></is></c></row></sheetData></worksheet>")
        return p

    def test_workbook_xml_bomb_refused_not_read(self):
        # cyber: a tiny xlsx whose workbook.xml inflates to hundreds of MB used to be read whole
        p = self._xlsx("<workbook>" + "<!-- -->" * 700000 + "</workbook>")
        self.assertLess(os.path.getsize(p), 100000)
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(p)
        self.assertIn("larger than", str(cm.exception))

    def test_workbook_xml_doctype_refused(self):
        p = self._xlsx('<!DOCTYPE x [<!ENTITY a "b">]><workbook/>')
        with self.assertRaises(sc.UserError):
            sc.read_table(p)

    def test_unresolved_first_tab_is_an_error_not_a_guess(self):
        p = self._xlsx("<workbook/>")  # a workbook.xml with no tab list: refuse, do not guess
        with self.assertRaises(sc.UserError):
            sc.read_table(p)
        # several sheets and no usable tab list: refuse
        d = tempfile.mkdtemp()
        q = d + "/two.xlsx"
        sh = "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>%s</t></is></c></row></sheetData></worksheet>"
        with zipfile.ZipFile(q, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
            z.writestr("xl/worksheets/sheet1.xml", sh % "one")
            z.writestr("xl/worksheets/sheet2.xml", sh % "two")
        with self.assertRaises(sc.UserError) as cm:
            sc.read_table(q)
        self.assertIn("first tab", str(cm.exception))

    def test_first_tab_follows_workbook_order_and_dangling_rel_errors(self):
        d = tempfile.mkdtemp()
        ns = "xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'"
        sh = "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>%s</t></is></c></row></sheetData></worksheet>"
        def build(path, target):
            with zipfile.ZipFile(path, "w") as z:
                z.writestr("xl/workbook.xml", f"<workbook {ns}><sheets><sheet name='First' sheetId='1' r:id='rId9'/></sheets></workbook>")
                z.writestr("xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId9' Target='%s'/></Relationships>" % target)
                z.writestr("xl/worksheets/sheet1.xml", sh % "wrong")
                z.writestr("xl/worksheets/sheet2.xml", sh % "right")
        ok = d + "/ok.xlsx"; build(ok, "worksheets/sheet2.xml")
        h, _ = sc.read_table(ok)
        self.assertEqual(h, ["right"])
        bad = d + "/bad.xlsx"; build(bad, "worksheets/sheet9.xml")
        with self.assertRaises(sc.UserError):
            sc.read_table(bad)


class TextBudget(unittest.TestCase):
    def test_text_budget_refuses_huge_file(self):
        d = tempfile.mkdtemp(); p = d + "/w.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("name\n" + "ابجد هوز\n" * 1000)
        keep = sc.MAX_DATA_MB
        sc.MAX_DATA_MB = 0.001
        try:
            with self.assertRaises(sc.UserError):
                sc.read_table(p)
        finally:
            sc.MAX_DATA_MB = keep


if __name__ == "__main__":
    unittest.main()
