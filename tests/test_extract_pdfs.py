import tempfile
import unittest
from pathlib import Path

from extract_pdfs import export_xlsx, normalize_date, parse_records


class TestPdfExtractor(unittest.TestCase):
    def test_normalize_date_formats(self) -> None:
        self.assertEqual(normalize_date("12/04/2026"), "2026-12-04")
        self.assertEqual(normalize_date("Dec 05, 2026"), "2026-12-05")
        self.assertEqual(normalize_date("07-12-2026"), "2026-12-07")
        self.assertEqual(normalize_date("2026/12/06"), "2026-12-06")

    def test_parse_masked_invoices_and_flag_missing(self) -> None:
        sample = Path(__file__).resolve().parent.parent / "sample_data" / "raw_invoices.txt"
        records = parse_records(sample.read_text(encoding="utf-8"))
        self.assertEqual(len(records), 5)
        self.assertEqual(records[0]["ref_id"], "#2026-08**")
        self.assertEqual(records[0]["counterparty"], "Ac** Su**** Co.")
        self.assertEqual(records[2]["audit_status"], "Review Needed")
        self.assertAlmostEqual(sum(r["amount_usd"] for r in records), 5287.85, places=2)

    def test_export_xlsx_creates_styled_workbook(self) -> None:
        records = [{"ref_id": "#2026-08**", "counterparty": "Ac** Su**** Co.", "date": "2026-12-04", "amount_usd": 583.20, "audit_status": "Verified"}]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.xlsx"
            export_xlsx(records, out)
            self.assertTrue(out.exists())
            self.assertGreater(out.stat().st_size, 1000)


if __name__ == "__main__":
    unittest.main()
