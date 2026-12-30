#!/usr/bin/env python3
"""Tests for build_report.py input validation, cached-value checks, and path resolution."""
from __future__ import annotations

import datetime as dt
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "build_report.py"
REQUIRED_SHEETS = ("Summary", "Time Spent", "Daily Time", "Meetings", "Tasks", "Teams Sessions")


def make_workbook(
    path: Path,
    *,
    drop_sheet: str | None = None,
    daily_helper_heading: str = "helper: meeting min (logged)",
    total_d7: object = 0,
) -> None:
    """Create a minimal synthetic workbook compatible with build_report.py."""
    wb = Workbook()
    default = wb.active
    wb.remove(default)

    for name in REQUIRED_SHEETS:
        if name == drop_sheet:
            continue
        wb.create_sheet(name)

    if "Time Spent" in wb.sheetnames:
        ts = wb["Time Spent"]
        for row, label in enumerate(("Teams", "Email", "Meetings", "Top-up", "Unconfirmed"), start=2):
            ts.cell(row=row, column=1, value=label)
        ts["D7"] = total_d7

    if "Daily Time" in wb.sheetnames:
        dt_ws = wb["Daily Time"]
        dt_ws.cell(row=1, column=1, value="Date")
        dt_ws.cell(row=1, column=11, value=daily_helper_heading)
        dt_ws.cell(row=2, column=1, value=dt.date(2026, 7, 1))
        for col in (3, 4, 7, 11, 13, 14, 16):
            dt_ws.cell(row=2, column=col, value=0)

    if "Meetings" in wb.sheetnames:
        mws = wb["Meetings"]
        mws.append(["Date", "Meeting", "Status", "Teams actual (min)", "Evidence"])

    if "Tasks" in wb.sheetnames:
        tws = wb["Tasks"]
        tws.append(["#", "Task", "Status", "Raised", "Est. low (h)", "Est. high (h)", "Est. likely (h)"])

    if "Teams Sessions" in wb.sheetnames:
        sws = wb["Teams Sessions"]
        sws.append(["Date"])

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def make_config(config_dir: Path, output_xlsx: str = "book.xlsx") -> Path:
    """Write a minimal neutral config JSON and return its path."""
    cfg = {
        "org": {"name": "Northwind Trading Co.", "domain": "northwind.example"},
        "output_xlsx": output_xlsx,
        "period": {"start": "2026-07-01", "end": "2026-07-31", "timezone": "America/New_York"},
        "branding": {"preset": "neutral"},
        "style": {"theme": "auto"},
    }
    config_dir.mkdir(parents=True, exist_ok=True)
    cfg_path = config_dir / "config.json"
    cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
    return cfg_path


def run_cli(
    caller_dir: Path,
    config_path: Path,
    *,
    workbook: Path | None = None,
    out: Path | None = None,
) -> subprocess.CompletedProcess[str]:
    caller_dir.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, str(SCRIPT), "--config", str(config_path)]
    if workbook is not None:
        cmd.extend(["--workbook", str(workbook)])
    if out is not None:
        cmd.extend(["--out", str(out)])
    return subprocess.run(cmd, cwd=caller_dir, capture_output=True, text=True)


class ReportInputsTests(unittest.TestCase):
    def test_missing_required_sheet_fails_and_preserves_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            cfg_path = make_config(config_dir)
            wb_path = config_dir / "book.xlsx"
            out_path = config_dir / "book_report.html"
            sentinel = "<html>existing output must remain untouched</html>"
            out_path.write_text(sentinel, encoding="utf-8")

            make_workbook(wb_path, drop_sheet="Meetings", total_d7=60)
            res = run_cli(caller, cfg_path)

            self.assertNotEqual(res.returncode, 0)
            combined = res.stdout + res.stderr
            self.assertIn("Meetings", combined)
            self.assertIn("scripts/make_workbook.py", combined)
            self.assertEqual(out_path.read_text(encoding="utf-8"), sentinel)

    def test_unrecognized_daily_time_heading_fails_and_preserves_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            cfg_path = make_config(config_dir)
            wb_path = config_dir / "book.xlsx"
            out_path = config_dir / "book_report.html"
            sentinel = "<html>keep previous report</html>"
            out_path.write_text(sentinel, encoding="utf-8")

            make_workbook(wb_path, daily_helper_heading="something else", total_d7=60)
            res = run_cli(caller, cfg_path)

            self.assertNotEqual(res.returncode, 0)
            combined = res.stdout + res.stderr
            self.assertIn("Daily Time", combined)
            self.assertIn("make_workbook.py", combined)
            self.assertEqual(out_path.read_text(encoding="utf-8"), sentinel)

    def test_unevaluated_formula_in_d7_fails_and_preserves_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            cfg_path = make_config(config_dir)
            wb_path = config_dir / "book.xlsx"
            out_path = config_dir / "book_report.html"
            sentinel = "<html>preserve prior report</html>"
            out_path.write_text(sentinel, encoding="utf-8")

            make_workbook(wb_path, total_d7="=SUM(D2:D6)")
            res = run_cli(caller, cfg_path)

            self.assertNotEqual(res.returncode, 0)
            combined = res.stdout + res.stderr
            self.assertIn("no cached values", combined)
            self.assertIn("recalculate", combined.lower())
            self.assertIn("scripts/recalc_excel.ps1", combined)
            self.assertEqual(out_path.read_text(encoding="utf-8"), sentinel)

    def test_numeric_zero_in_d7_succeeds_with_whole_period_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            cfg_path = make_config(config_dir)
            wb_path = config_dir / "book.xlsx"
            out_path = config_dir / "book_report.html"

            make_workbook(wb_path, total_d7=0)
            res = run_cli(caller, cfg_path)

            self.assertEqual(res.returncode, 0, msg=res.stdout + res.stderr)
            self.assertTrue(out_path.is_file())
            html = out_path.read_text(encoding="utf-8")
            self.assertIn(
                "Total billed time for the whole period (logged basis): 0:00 h:mm.",
                html,
            )

    def test_config_relative_default_output_from_outside_config_dir(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            cfg_path = make_config(config_dir, output_xlsx="nested/synthetic.xlsx")
            wb_path = config_dir / "nested" / "synthetic.xlsx"
            expected_out = config_dir / "nested" / "synthetic_report.html"

            make_workbook(wb_path, total_d7=90)
            res = run_cli(caller, cfg_path)

            self.assertEqual(res.returncode, 0, msg=res.stdout + res.stderr)
            self.assertTrue(expected_out.is_file())
            self.assertFalse((caller / "nested" / "synthetic_report.html").exists())
            self.assertIn(
                "Total billed time for the whole period (logged basis): 1:30 h:mm.",
                expected_out.read_text(encoding="utf-8"),
            )

    def test_explicit_workbook_and_output_overrides(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            caller = root / "caller"
            config_dir = root / "config"
            override_dir = root / "override"
            cfg_path = make_config(config_dir, output_xlsx="missing-default.xlsx")
            wb_override = override_dir / "custom.xlsx"
            out_override = override_dir / "custom.html"

            make_workbook(wb_override, total_d7=125)
            res = run_cli(caller, cfg_path, workbook=wb_override, out=out_override)

            self.assertEqual(res.returncode, 0, msg=res.stdout + res.stderr)
            self.assertTrue(out_override.is_file())
            self.assertFalse((config_dir / "missing-default_report.html").exists())
            self.assertIn(
                "Total billed time for the whole period (logged basis): 2:05 h:mm.",
                out_override.read_text(encoding="utf-8"),
            )


if __name__ == "__main__":
    unittest.main()
