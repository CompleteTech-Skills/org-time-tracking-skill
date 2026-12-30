"""Regression coverage for empty and populated workbook total ranges."""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
MAKE_WORKBOOK = ROOT / "scripts" / "make_workbook.py"


def _build(workdir: Path, *, populated: bool) -> Path:
    tree = workdir / "tree"
    (tree / "staff" / "2026-07").mkdir(parents=True)
    (tree / "staff" / "2026-07" / "31.md").write_text(
        "# staff - 2026-07-31\n\n## mail\n- **Outside Sender**: Received-only update\n",
        encoding="utf-8",
    )
    if populated:
        (tree / "alerts" / "2026-07").mkdir(parents=True)
        (tree / "alerts" / "2026-07" / "31.md").write_text(
            "# alerts - 2026-07-31\n\n## CPU alert\n- **-**: July event\n",
            encoding="utf-8",
        )
        (tree / "alerts" / "2026-08").mkdir(parents=True)
        (tree / "alerts" / "2026-08" / "01.md").write_text(
            "# alerts - 2026-08-01\n\n## CPU alert\n- **-**: August event\n",
            encoding="utf-8",
        )
    tasks = []
    if populated:
        tasks = [
            {"task": "July task", "raised": "2026-07-31", "status": "Open", "low_h": 1, "high_h": 3},
            {"task": "August task", "raised": "2026-08-01", "status": "Done", "low_h": 2, "high_h": 4},
        ]
    (workdir / "tasks.json").write_text(json.dumps(tasks), encoding="utf-8")
    (workdir / "meetings.json").write_text("[]", encoding="utf-8")
    config = {
        "tree_root": "tree", "output_xlsx": "out.xlsx",
        "period": {"start": "2026-07-31", "end": "2026-08-01"},
        "me": {"teams_names": [], "mail_markers": ["Me"]},
        "tasks_file": "tasks.json", "meetings_file": "meetings.json",
    }
    (workdir / "config.json").write_text(json.dumps(config), encoding="utf-8")
    subprocess.run([sys.executable, str(MAKE_WORKBOOK), "--config", "config.json"], cwd=workdir,
                   check=True, capture_output=True, text=True)
    return workdir / "out.xlsx"


def _row(ws, label: str) -> int:
    return next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == label)


class EmptyWorkbookTotalsTests(unittest.TestCase):
    def test_empty_groups_have_zero_ranges_and_valid_reconciliation_links(self):
        with tempfile.TemporaryDirectory() as td:
            wb = load_workbook(_build(Path(td), populated=False), data_only=False)
            tasks = wb["Tasks"]
            # Header row 1, total row 2; an empty range must not include itself or the header.
            self.assertEqual(tasks["G2"].value, "=0")
            self.assertEqual(tasks["H2"].value, "=0")
            self.assertEqual(tasks["I2"].value, "=0")
            summary = wb["Summary"]
            task_metric = _row(summary, "Tasks identified")
            self.assertEqual(summary.cell(task_metric, 2).value, "=0")
            alert = wb["Alert Rollup"]
            self.assertEqual(alert["A2"].value, "Total")
            self.assertEqual(alert["B2"].value, "=0")
            self.assertEqual(alert["C2"].value, "=0")
            self.assertEqual(alert["D2"].value, "=0")
            detail = wb["Day Detail"]
            total = _row(detail, "Total")
            self.assertEqual(detail.cell(total, 7).value, "=0")
            dt = wb["Daily Time"]
            dt_total, dt_check = _row(dt, "Total"), _row(dt, "Check vs Time Spent")
            dd_check = _row(detail, "Check vs Daily Time")
            daily_check_formula = dt.cell(dt_check, 8).value
            self.assertIn("'Time Spent'!D9", daily_check_formula)
            self.assertIn("'Time Spent'!D7", daily_check_formula)
            self.assertEqual(detail.cell(dd_check, 7).value, f"='Daily Time'!H{dt_total}")

    def test_populated_task_and_alert_totals_cover_data_rows_across_months(self):
        with tempfile.TemporaryDirectory() as td:
            wb = load_workbook(_build(Path(td), populated=True), data_only=False)
            tasks = wb["Tasks"]
            self.assertEqual(tasks["I2"].value, "=AVERAGE(G2:H2)")
            self.assertEqual(tasks["I3"].value, "=AVERAGE(G3:H3)")
            self.assertEqual(tasks["G4"].value, "=SUM(G2:G3)")
            self.assertEqual(tasks["H4"].value, "=SUM(H2:H3)")
            self.assertEqual(tasks["I4"].value, "=SUM(I2:I3)")
            summary = wb["Summary"]
            self.assertEqual(summary.cell(_row(summary, "Estimated task effort, likely (h)"), 2).value, "=Tasks!I4")
            self.assertEqual(summary.cell(_row(summary, "Tasks identified"), 2).value, "=COUNTA(Tasks!B2:B3)")
            alert = wb["Alert Rollup"]
            self.assertEqual([alert.cell(1, c).value for c in range(1, 5)], ["Alert type", "Jul 2026", "Aug 2026", "Total"])
            self.assertEqual(alert["B2"].value.count("Communications!"), 4)
            self.assertEqual(alert["C2"].value.count("Communications!"), 4)
            self.assertEqual(alert["D2"].value, "=SUM(B2:C2)")
            self.assertEqual(alert["B3"].value, "=SUM(B2:B2)")
            self.assertEqual(alert["C3"].value, "=SUM(C2:C2)")
            self.assertEqual(alert["D3"].value, "=SUM(D2:D2)")

    @unittest.skipUnless(shutil.which("libreoffice") or shutil.which("soffice"),
                         "LibreOffice unavailable; formula structure is inspected separately")
    def test_libreoffice_recalculated_empty_and_populated_totals(self):
        soffice = shutil.which("libreoffice") or shutil.which("soffice")
        for populated, expected in ((False, (0, 0, 0)), (True, (3, 7, 5))):
            with self.subTest(populated=populated), tempfile.TemporaryDirectory() as td:
                d = Path(td)
                xlsx = _build(d, populated=populated)
                out = d / "recalc"
                out.mkdir()
                subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(xlsx)],
                               check=True, capture_output=True, text=True)
                wb = load_workbook(out / xlsx.name, data_only=True)
                self.assertEqual((wb["Tasks"]["G4" if populated else "G2"].value,
                                  wb["Tasks"]["H4" if populated else "H2"].value,
                                  wb["Tasks"]["I4" if populated else "I2"].value), expected)


if __name__ == "__main__":
    unittest.main()
