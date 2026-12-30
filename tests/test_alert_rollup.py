"""CLI coverage for the workbook's automated alert rollup formulas."""

import datetime as dt
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook


REPO = Path(__file__).resolve().parents[1]
TREE_BUILDER = REPO / "scripts" / "build_tree.py"
WORKBOOK_BUILDER = REPO / "scripts" / "make_workbook.py"


class AlertRollupTests(unittest.TestCase):
    def test_cli_builds_monthly_type_formulas_from_communications(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "records.txt"
            tree = root / "tree"
            book_path = root / "alerts.xlsx"
            config_path = root / "config.json"
            records = [
                # One day before the configured period is excluded by the workbook.
                "2024-12-14||alerts|Build failure|robot|outside before start",
                "2024-12-15||alerts|Build failure|robot|included at start",
                "2024-12-20||alerts|Build failure|robot|repeat of same type",
                "2024-12-31||alerts|Security notice|robot|included at December end",
                # January has no alerts, between two active months.
                "2025-02-01||alerts|Build failure|robot|included at February start",
                "2025-02-15||alerts|Security notice|robot|included at period end",
                "2025-02-16||alerts|Security notice|robot|outside after end",
                # Ordinary mail with matching text must not be counted as an alert.
                "2025-01-10||staff|mail|sender|Build failure",
            ]
            source.write_text("\n".join(records) + "\n", encoding="utf-8")
            built = subprocess.run(
                [
                    sys.executable,
                    str(TREE_BUILDER),
                    "--in",
                    str(source),
                    "--out",
                    str(tree),
                    "--start",
                    "2024-12-01",
                ],
                check=False,
                capture_output=True,
                text=True,
            )
            self.assertEqual(built.returncode, 0, built.stderr)

            config = {
                "org": {"name": "Synthetic"},
                "tree_root": str(tree),
                "output_xlsx": str(book_path),
                "period": {"start": "2024-12-15", "end": "2025-02-15"},
                "alerts": {"sender_label": "robot"},
                "me": {"teams_names": [], "mail_markers": []},
                "billing": {"email_actual_min": 5, "session_gap_min": 20},
                "tasks_file": "tasks.json",
                "meetings_file": "meetings.json",
            }
            (root / "tasks.json").write_text("[]", encoding="utf-8")
            (root / "meetings.json").write_text("[]", encoding="utf-8")
            config_path.write_text(json.dumps(config), encoding="utf-8")
            made = subprocess.run(
                [sys.executable, str(WORKBOOK_BUILDER), "--config", str(config_path)],
                check=False,
                capture_output=True,
                text=True,
            )
            self.assertEqual(made.returncode, 0, made.stderr)
            self.assertTrue(book_path.is_file())

            # Values below are actual evidence rows read back from the saved workbook.
            wb = load_workbook(book_path, data_only=False)
            comms = wb["Communications"]
            rollup = wb["Alert Rollup"]
            summary = wb["Summary"]
            self.assertEqual(
                [rollup.cell(1, c).value for c in range(1, 6)],
                ["Alert type", "Dec 2024", "Jan 2025", "Feb 2025", "Total"],
            )
            self.assertEqual([rollup.cell(r, 1).value for r in (2, 3)], ["Build failure", "Security notice"])

            # Build expected counts from the in-period Communications evidence using independently
            # derived Python dates, not from workbook COUNTIFS formulas.
            start = dt.date(2024, 12, 15)
            end = dt.date(2025, 2, 15)
            kinds = ("Build failure", "Security notice")
            months = ((2024, 12), (2025, 1), (2025, 2))
            comm_rows = []
            for r in range(2, comms.max_row + 1):
                date_value = comms.cell(r, 1).value
                if not isinstance(date_value, (dt.date, dt.datetime)):
                    continue
                day = date_value.date() if isinstance(date_value, dt.datetime) else date_value
                comm_rows.append((r, day, comms.cell(r, 4).value, comms.cell(r, 6).value))
            evidence = [(day, label) for _, day, category, label in comm_rows if start <= day <= end and category == "Alert / system"]
            expected = {
                kind: [sum(1 for day, label in evidence if label == kind and (day.year, day.month) == month) for month in months]
                for kind in kinds
            }
            self.assertEqual(expected, {"Build failure": [2, 0, 1], "Security notice": [1, 0, 1]})
            self.assertEqual(len(evidence), 5)
            self.assertEqual(set(label for _, label in evidence), set(kinds))
            self.assertTrue(any(category == "Staff" and label == "Build failure" for _, _, category, label in comm_rows))

            # Formula assertions: each monthly COUNTIFS must use Communications F for type,
            # D for automated category, A for both independently computed inclusive date bounds,
            # and the corresponding Alert Rollup type row. Openpyxl does not evaluate formulas.
            excel_epoch = dt.datetime(1899, 12, 30)
            last_comm_row = max(r for r, _, _, _ in comm_rows)
            for row, kind in ((2, "Build failure"), (3, "Security notice")):
                self.assertEqual(rollup.cell(row, 1).value, kind)
                for col, (year, month) in enumerate(months, 2):
                    first = dt.date(year, month, 1)
                    last = dt.date(year, month, (dt.date(year + (month == 12), month % 12 + 1, 1) - dt.timedelta(days=1)).day)
                    lower = (dt.datetime.combine(first, dt.time()) - excel_epoch).days
                    upper = (dt.datetime.combine(last, dt.time()) - excel_epoch).days
                    formula = rollup.cell(row, col).value
                    self.assertEqual(
                        formula,
                        f'=COUNTIFS(Communications!$F$2:$F${last_comm_row},$A{row},Communications!$D$2:$D${last_comm_row},"Alert / system",Communications!$A$2:$A${last_comm_row},">={lower}",Communications!$A$2:$A${last_comm_row},"<={upper}")',
                    )
                self.assertEqual(rollup.cell(row, 5).value, f"=SUM(B{row}:D{row})")

            # Evidence grid totals are independently derived; formula ranges are structural checks.
            self.assertEqual([sum(expected[kind][i] for kind in kinds) for i in range(3)], [3, 0, 2])
            self.assertEqual([sum(expected[kind]) for kind in kinds], [3, 2])
            self.assertEqual(sum(sum(expected[kind]) for kind in kinds), 5)
            # Formula assertions for the per-month totals row and grand-total range.
            self.assertEqual([rollup.cell(4, c).value for c in range(1, 6)], ["Total", "=SUM(B2:B3)", "=SUM(C2:C3)", "=SUM(D2:D3)", "=SUM(E2:E3)"])
            # Summary evidence count formula points at Communications category and its note names the rollup.
            summary_alert_row = next(r for r in range(1, summary.max_row + 1) if summary.cell(r, 1).value == "Evidence: automated alerts / system mail")
            self.assertEqual(summary.cell(summary_alert_row, 2).value, f'=COUNTIFS(Communications!C2:C{last_comm_row},"Email",Communications!D2:D{last_comm_row},"Alert / system")')
            self.assertEqual(summary.cell(summary_alert_row, 3).value, "Alert Rollup tab by type and month")
            wb.close()


if __name__ == "__main__":
    unittest.main()
