"""Unit tests for excel-csv-cleaner-umkm. Run: python -m unittest discover -s tests -v"""
import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import cleaner  # noqa: E402

SAMPLE = os.path.join(ROOT, "samples", "pesanan-berantakan.csv")


class PhoneTests(unittest.TestCase):
    def test_phone_formats(self):
        for raw in ["081234567890", "+62 812-3456-7890", "0812-3456-7890", "6281234567890", "81234567890",
                    " 0812 3456 7890 ", "(0812) 3456 7890", "620812345678 90".replace(" ", "")]:
            self.assertEqual(cleaner.normalize_phone(raw), ("6281234567890", None), raw)

    def test_invalid_phones(self):
        self.assertIsNotNone(cleaner.normalize_phone("0812-777")[1])
        self.assertIsNotNone(cleaner.normalize_phone("telp kantor")[1])
        self.assertIsNotNone(cleaner.normalize_phone("0215551234")[1])
        self.assertEqual(cleaner.normalize_phone(""), ("", None))


class PriceTests(unittest.TestCase):
    def test_rupiah_strings(self):
        cases = {"Rp. 75.000,-": 75000, "75k": 75000, "75,000": 75000, "75.000": 75000, "Rp 1.250.000": 1250000,
                 "1,5jt": 1500000, "2rb": 2000, "150000": 150000, "12,5rb": 12500, "1.234.567": 1234567}
        for raw, expected in cases.items():
            self.assertEqual(cleaner.parse_rupiah(raw)[0], expected, raw)

    def test_unreadable_price(self):
        self.assertIsNotNone(cleaner.parse_rupiah("tiga puluh ribu")[1])
        self.assertEqual(cleaner.parse_rupiah(""), (None, None))


class TextDateTests(unittest.TestCase):
    def test_names_and_text(self):
        self.assertEqual(cleaner.title_name("  budi   santoso "), "Budi Santoso")
        self.assertEqual(cleaner.title_name("SARI WULANDARI"), "Sari Wulandari")
        self.assertEqual(cleaner.title_name("pt maju jaya"), "PT Maju Jaya")

    def test_dates(self):
        self.assertEqual(cleaner.parse_date("01/01/2027")[0], "2027-01-01")
        self.assertEqual(cleaner.parse_date("2 Januari 2027")[0], "2027-01-02")
        self.assertEqual(cleaner.parse_date("03-01-2027")[0], "2027-01-03")
        self.assertEqual(cleaner.parse_date("2027-01-08")[0], "2027-01-08")
        self.assertIsNotNone(cleaner.parse_date("32/01/2027")[1])

    def test_email(self):
        self.assertEqual(cleaner.normalize_email(" Budi.Santoso@Email.com "), ("budi.santoso@email.com", None))
        self.assertIsNotNone(cleaner.normalize_email("dewi@@example")[1])


class PipelineTests(unittest.TestCase):
    def test_detect_columns_semicolon_csv(self):
        headers, rows = cleaner.read_table(SAMPLE)
        self.assertEqual(len(rows), 13)
        m = cleaner.detect_columns(headers)
        self.assertEqual(m["phone"], "No. WhatsApp")
        self.assertEqual(m["price"], "Total Harga")
        self.assertEqual(m["name"], "Nama Pelanggan")

    def test_full_clean(self):
        headers, rows = cleaner.read_table(SAMPLE)
        res = cleaner.clean_rows(headers, rows)
        s = res["summary"]
        self.assertEqual(s["rows_input"], 13)
        self.assertEqual(s["rows_clean"], 7)
        self.assertEqual(s["rows_duplicate"], 1)
        self.assertEqual(s["rows_invalid"], 5)
        budi = res["rows"][0]
        self.assertEqual(budi["Nama Pelanggan"], "Budi Santoso")
        self.assertEqual(budi["No. WhatsApp"], "6281234567890")
        self.assertEqual(budi["Total Harga"], "30000")
        self.assertEqual(budi["Email"], "budi.santoso@email.com")
        self.assertEqual(budi["telepon_asli"], "0812-3456-7890")
        reasons = " | ".join(e["alasan"] for e in res["errors"])
        for needle in ["email tidak valid", "panjang nomor", "duplikat", "nama kosong", "jumlah tidak valid", "tanggal tidak dikenali"]:
            self.assertIn(needle, reasons)

    def test_dedupe_by_phone(self):
        headers, rows = cleaner.read_table(SAMPLE)
        res = cleaner.clean_rows(headers, rows, dedupe_by=["phone"])
        self.assertEqual(res["summary"]["rows_duplicate"], 2)
        self.assertEqual(res["summary"]["rows_clean"], 6)

    def test_keep_invalid_marks_rows(self):
        headers, rows = cleaner.read_table(SAMPLE)
        res = cleaner.clean_rows(headers, rows, keep_invalid=True)
        self.assertEqual(len(res["rows"]), 12)
        self.assertTrue(any(r.get("_masalah") for r in res["rows"]))

    def test_comma_csv_and_xlsx(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "a.csv")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write("nama,telepon,harga\nani,0812-1111-2222,\"Rp 20.000\"\n")
            headers, rows = cleaner.read_table(p)
            self.assertEqual(headers, ["nama", "telepon", "harga"])
            res = cleaner.clean_rows(headers, rows)
            self.assertEqual(res["rows"][0]["telepon"], "6281211112222")
            try:
                import openpyxl
            except ImportError:
                return
            xp = os.path.join(tmp, "a.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["Nama", "No HP", "Harga"])
            ws.append(["ani", "0812-1111-2222", "Rp 20.000"])
            wb.save(xp)
            headers, rows = cleaner.read_table(xp)
            res = cleaner.clean_rows(headers, rows)
            self.assertEqual(res["rows"][0]["No HP"], "6281211112222")
            self.assertEqual(res["rows"][0]["Harga"], "20000")


class CliTests(unittest.TestCase):
    def test_cli_outputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = subprocess.run([sys.executable, os.path.join(ROOT, "cleaner.py"), SAMPLE, "--outdir", tmp],
                               capture_output=True, text=True)
            self.assertEqual(p.returncode, 0, p.stderr)
            with open(os.path.join(tmp, "pesanan-berantakan-ringkasan.json"), encoding="utf-8") as fh:
                summary = json.load(fh)
            self.assertEqual(summary["rows_clean"], 7)
            with open(os.path.join(tmp, "pesanan-berantakan-bersih.csv"), encoding="utf-8-sig") as fh:
                rows = list(csv.DictReader(fh))
            self.assertEqual(len(rows), 7)
            self.assertTrue(all(r["No. WhatsApp"].startswith("628") or r["No. WhatsApp"] == "" for r in rows))
            with open(os.path.join(tmp, "pesanan-berantakan-error.csv"), encoding="utf-8-sig") as fh:
                errs = list(csv.DictReader(fh))
            self.assertEqual(len(errs), 6)

    def test_cli_bad_map_and_missing_file(self):
        p = subprocess.run([sys.executable, os.path.join(ROOT, "cleaner.py"), SAMPLE, "--map", "phone=Tidak Ada"],
                           capture_output=True, text=True)
        self.assertEqual(p.returncode, 1)
        p = subprocess.run([sys.executable, os.path.join(ROOT, "cleaner.py"), "/tidak/ada.csv"],
                           capture_output=True, text=True)
        self.assertEqual(p.returncode, 1)


if __name__ == "__main__":
    unittest.main()
