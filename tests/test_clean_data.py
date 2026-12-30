import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

import clean_data  # noqa: E402


class TestCleanData(unittest.TestCase):
    def test_header_normalization(self) -> None:
        self.assertEqual(clean_data.normalize_header("Full Name"), "name")
        self.assertEqual(clean_data.normalize_header("E-mail Address"), "email")
        self.assertEqual(clean_data.normalize_header("Deal Value"), "amount")
        self.assertEqual(clean_data.normalize_header("created_at"), "date")
        self.assertEqual(clean_data.normalize_header("Custom Region"), "custom_region")

    def test_clean_email(self) -> None:
        email, err = clean_data.clean_email("  Alice.Smith@EXAMPLE.COM ")
        self.assertEqual(email, "alice.smith@example.com")
        self.assertIsNone(err)

        _, err_bad = clean_data.clean_email("bad@@example.com")
        self.assertIsNotNone(err_bad)

        _, err_empty = clean_data.clean_email("")
        self.assertEqual(err_empty, "Missing email")

    def test_clean_phone(self) -> None:
        self.assertEqual(clean_data.clean_phone("415.555.0199"), ("(415) 555-0199", None))
        self.assertEqual(clean_data.clean_phone("+1 212-555-0188"), ("+1 (212) 555-0188", None))
        self.assertEqual(clean_data.clean_phone("+44 20 7946 0958"), ("+442079460958", None))
        _, err = clean_data.clean_phone("12345")
        self.assertIsNotNone(err)

    def test_clean_amount(self) -> None:
        self.assertEqual(clean_data.clean_amount('"$1,250.50"'.strip('"')), (Decimal("1250.50"), None))
        self.assertEqual(clean_data.clean_amount("USD 900"), (Decimal("900.00"), None))
        self.assertEqual(clean_data.clean_amount("N/A"), (None, None))
        _, err = clean_data.clean_amount("abc")
        self.assertIsNotNone(err)

    def test_clean_date(self) -> None:
        self.assertEqual(clean_data.clean_date("2026-01-04"), ("2026-01-04", None))
        self.assertEqual(clean_data.clean_date("25-01-2026"), ("2026-01-25", None))
        self.assertEqual(clean_data.clean_date("01/15/2026"), ("2026-01-15", None))
        self.assertEqual(clean_data.clean_date("Jan 20 2026"), ("2026-01-20", None))
        _, err = clean_data.clean_date("not-a-date")
        self.assertIsNotNone(err)

    def test_process_sample_data_end_to_end(self) -> None:
        sample_dir = PROJECT_ROOT / "sample_data"
        files = clean_data.gather_input_files([str(sample_dir)])
        result = clean_data.process_files(files)
        stats = result["stats"]

        self.assertEqual(stats["files_processed"], 2)
        self.assertEqual(stats["raw_rows"], 18)
        self.assertEqual(stats["blank_rows_removed"], 2)
        self.assertEqual(stats["duplicates_removed"], 3)
        self.assertEqual(stats["invalid_rows"], 3)
        self.assertEqual(stats["clean_rows"], 10)
        self.assertEqual(stats["total_amount"], Decimal("17551.75"))
        # Alphabetical order processes leads_feb.csv first, keeping Bob Smith's $950.00 record
        bob = next(r for r in result["cleaned"] if r["email"] == "bob.smith@example.com")
        self.assertEqual(bob["amount"], Decimal("950.00"))
        self.assertEqual(bob["source_file"], "leads_feb.csv")
        self.assertEqual(next(r for r in result["cleaned"] if r["email"] == "liam.neeson@example.co.uk")["company"], "Taken Ltd")

        with tempfile.TemporaryDirectory() as tmp:
            written = clean_data.write_csv_outputs(result, Path(tmp))
            self.assertEqual(len(written), 4)
            for path in written:
                self.assertTrue(path.exists())


if __name__ == "__main__":
    unittest.main()
