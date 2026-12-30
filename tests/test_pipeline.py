"""Tests for the whole flow, on invented reports in a temporary folder.

    python -m unittest discover tests
"""
import base64
import os
import random
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
TEMP = tempfile.TemporaryDirectory()
os.environ["PIPELINE_HOME"] = TEMP.name

from openpyxl import load_workbook  # noqa: E402

import config  # noqa: E402
import mailbox  # noqa: E402
import main  # noqa: E402
import make_sample_reports as sample  # noqa: E402
import reports  # noqa: E402


def table(path, sheet=None):
    book = load_workbook(path, read_only=True)
    rows = list((book[sheet] if sheet else book.active).iter_rows(values_only=True))
    book.close()
    return [dict(zip(rows[0], row)) for row in rows[1:]]


class PipelineTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(dir=TEMP.name)
        self.addCleanup(folder.cleanup)
        home = Path(folder.name)
        for name in ("RECEIVED_DIR", "MASTER_FILE", "DASHBOARD_FILE", "CLEAN_FILE", "VIEW_FILE", "BACKUP_DIR", "DATABASE_FILE", "LOG_FILE"):
            patch = mock.patch.object(config, name, home / getattr(config, name).relative_to(config.HOME))
            patch.start()
            self.addCleanup(patch.stop)
        config.RECEIVED_DIR.mkdir()
        rng = random.Random(1)
        self.places = sample.build_network(rng)
        self.days = [sample.make_report(rng, sample.FIRST_DAY.replace(day=d), self.places) for d in (1, 2)]

    def drop(self, name, rows):
        sample.save(config.RECEIVED_DIR / name, rows)
        main.check(with_email=False)

    def names(self):
        return sorted(p.name for p in config.RECEIVED_DIR.iterdir())

    def test_file_is_renamed_by_the_date_inside_it(self):
        self.drop("whatever.xlsx", self.days[0])
        self.assertEqual(self.names(), ["01-06-2026.xlsx"])
        self.assertEqual({r["Source File Name"] for r in table(config.MASTER_FILE)}, {"01-06-2026.xlsx"})

    def test_exact_copy_is_not_added(self):
        self.drop("a.xlsx", self.days[0])
        self.drop("b.xlsx", self.days[0])
        self.assertEqual(len(table(config.MASTER_FILE)), len(self.days[0]))
        main.check(with_email=False)  # And nothing is added later either
        self.assertEqual(len(table(config.MASTER_FILE)), len(self.days[0]))

    def test_corrected_report_wins(self):
        self.drop("a.xlsx", self.days[0])
        fixed = [list(row) for row in self.days[0]]
        code, column = fixed[0][5], sample.COLUMNS.index("Counter_Cases")
        for row in fixed:
            if row[5] == code:
                row[column] = "777"
        self.drop("b.xlsx", fixed)
        self.assertEqual(self.names(), ["01-06-2026.xlsx", "01-06-2026_01.xlsx"])
        self.assertEqual(len(table(config.MASTER_FILE)), 2 * len(fixed))
        counter = {r["Location Code"]: r["Counter Sales Cases"] for r in table(config.CLEAN_FILE, "Locations")}
        self.assertEqual(counter[code], 777)
        self.assertEqual(len(counter), len(self.places))

    def test_figures_are_numbers_and_codes_stay_text(self):
        self.days[0][0][5] = "2002929"
        self.drop("a.xlsx", self.days[0])
        row = table(config.MASTER_FILE)[0]
        self.assertEqual(row["Location_Code"], "2002929")
        self.assertIsInstance(row["Visits"], int)

    def test_cleaning_keeps_every_case_and_counts_counter_sales_once(self):
        for i, rows in enumerate(self.days):
            self.drop(f"{i}.xlsx", rows)
        col, raw = sample.COLUMNS.index, [r for rows in self.days for r in rows]
        sold = sum(float(r[col("Order_Cases")]) + float(r[col("Invoice_Cases")]) for r in raw)
        counter = sum({(r[0], r[5]): float(r[col("Counter_Cases")]) for r in raw}.values())
        self.assertAlmostEqual(sum(r["Cases Sold"] for r in table(config.CLEAN_FILE, "Routes")), sold, places=2)
        self.assertAlmostEqual(sum(r["Counter Sales Cases"] for r in table(config.CLEAN_FILE, "Locations")), counter, places=2)
        self.assertGreater(sum(float(r[col("Counter_Cases")]) for r in raw), counter)  # What a plain SUM would give

    def test_names_are_tidied(self):
        self.drop("a.xlsx", self.days[0])
        names = {r["Team Leader"] for r in table(config.CLEAN_FILE, "Routes")}
        real = {f"STL - {p['leader']}" for p in self.places}
        self.assertLessEqual(names, real | {"Not assigned"})

    def test_other_columns_are_refused_and_the_master_is_safe(self):
        self.drop("a.xlsx", self.days[0])
        before = config.MASTER_FILE.read_bytes()
        with mock.patch.object(sample, "COLUMNS", ["Something"] + sample.COLUMNS[1:]):
            self.drop("02-06-2026.xlsx", self.days[1])
        self.assertEqual(config.MASTER_FILE.read_bytes(), before)

    def test_full_sheet_is_refused_and_the_master_is_safe(self):
        self.drop("a.xlsx", self.days[0])
        before = config.MASTER_FILE.read_bytes()
        with mock.patch.object(config, "MAX_ROWS", len(self.days[0]) + 5):
            self.drop("b.xlsx", self.days[1])
        self.assertEqual(config.MASTER_FILE.read_bytes(), before)
        main.check(with_email=False)  # Tried again, and added once there is room
        self.assertEqual(len(table(config.MASTER_FILE)), len(self.days[0]) + len(self.days[1]))

    def test_email_attachment_is_saved_once(self):
        sample.save(Path(TEMP.name) / "mail.xlsx", self.days[0])
        content = base64.b64encode((Path(TEMP.name) / "mail.xlsx").read_bytes()).decode()
        inbox = [{"id": str(i), "subject": s, "hasAttachments": True, "receivedDateTime": f"2026-06-0{i}T08:00:00Z"}
                 for i, s in enumerate(["Daily sales report", "FW: RE: daily sales report", "Lunch?"], 1)]

        def fake_get(url, token, params=None):
            if url.endswith("/inbox/messages"):
                return {"value": inbox}
            if url.endswith("/attachments"):
                return {"value": [{"id": "att" + url.split("/")[-2], "name": "report.xlsx"}]}
            return {"contentBytes": content}

        with mock.patch.object(mailbox, "access_token", return_value="x"), mock.patch.object(mailbox, "graph_get", fake_get):
            main.check()
            main.check()
        self.assertEqual(self.names(), ["01-06-2026.xlsx"])
        self.assertEqual(len(table(config.MASTER_FILE)), len(self.days[0]))

    def test_email_problem_does_not_stop_the_folder(self):
        sample.save(config.RECEIVED_DIR / "a.xlsx", self.days[0])
        with mock.patch.object(mailbox, "access_token", side_effect=RuntimeError("no internet")):
            self.assertFalse(main.check())
        self.assertEqual(len(table(config.MASTER_FILE)), len(self.days[0]))


if __name__ == "__main__":
    unittest.main()
