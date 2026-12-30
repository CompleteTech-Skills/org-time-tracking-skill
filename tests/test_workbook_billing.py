#!/usr/bin/env python3
"""Billing formula and dependency tests for scripts/make_workbook.py.

Generates temporary synthetic workbooks with nondefault billing parameters and verifies
structural formulas, cross-sheet dependencies through Time Spent, Daily Time, and both
reconciliation rows, plus optional LibreOffice recalculation when available locally.
"""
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
BUILD_TREE = ROOT / "scripts" / "build_tree.py"
MAKE_WORKBOOK = ROOT / "scripts" / "make_workbook.py"

EXPECTED_ORDER = [
    "Summary",
    "Time Spent",
    "Calendar View",
    "Daily Time",
    "Day Detail",
    "Meetings",
    "Teams Sessions",
    "Teams Messages",
    "Tasks",
    "Communications",
    "Alert Rollup",
]

SYNTHETIC_LINES = """\
2026-08-03||staff|mail|Pat Example|Status note sent
2026-08-03|09:00|teams|Project alpha|Alex|Quick check?
2026-08-03|09:02|teams|Project alpha|Pat|On it.
2026-08-04|10:00|teams|Project alpha|Alex|Morning sync?
2026-08-04|10:15|teams|Project alpha|Pat|Ready.
2026-08-05|11:00|teams|Project alpha|Alex|Afternoon?
2026-08-05|11:01|teams|Project alpha|Pat|Sure.
2026-08-07|14:00|teams|No meeting day|Alex|Just a chat
2026-08-07|14:05|teams|No meeting day|Pat|Got it.
"""

SYNTHETIC_MEETINGS = [
    # Short card on a day with conversation (actual_min < min_lapse_min)
    {
        "title": "Quick standup",
        "group": "work",
        "start": "09:30",
        "end": "09:45",
        "dates": ["2026-08-03"],
        "actual_min": 5,
        "evidence": "Teams card: 5m",
    },
    # Cancelled meeting on a day with conversation
    {
        "title": "Cancelled review",
        "group": "work",
        "start": "11:00",
        "end": "11:30",
        "dates": ["2026-08-03"],
        "status": "Cancelled",
        "evidence": "Cancelled email",
    },
    # Multiple meetings on the same day: one with card, one conversation-only
    {
        "title": "Morning sync",
        "group": "work",
        "start": "10:00",
        "end": "10:30",
        "dates": ["2026-08-04"],
        "actual_min": 25,
        "evidence": "Teams card: 25m",
    },
    {
        "title": "Design review",
        "group": "work",
        "start": "14:00",
        "end": "15:00",
        "dates": ["2026-08-04"],
        "evidence": "Calendar",
    },
    # Card recorded on a day with no Teams conversation
    {
        "title": "Ghost call",
        "group": "work",
        "start": "13:00",
        "end": "13:30",
        "dates": ["2026-08-06"],
        "actual_min": 18,
        "evidence": "Teams card: 18m",
    },
    # Unconfirmed recurring item
    {
        "title": "Personal block",
        "group": "unconfirmed",
        "start": "17:00",
        "end": "17:45",
        "dates": ["2026-08-05"],
        "evidence": "Calendar",
    },
]

SYNTHETIC_TASKS = [
    {
        "task": "Sample task",
        "source": "Teams",
        "requested_by": "Alex",
        "raised": "2026-08-03",
        "status": "Open",
        "low_h": 1,
        "high_h": 3,
        "basis": "estimate",
        "evidence": "Requested",
    }
]


def _build_workbook(workdir: Path, **billing_overrides):
    billing = {
        "min_lapse_min": 20,
        "increment_min": 10,
        "email_actual_min": 7,
        "session_gap_min": 15,
        "session_padding_min": 3,
        "meeting_day_min": 120,
        "meeting_basis": "Best case",
        "include_unconfirmed": "Yes",
        **billing_overrides,
    }
    config = {
        "org": {"name": "Example Org", "domain": "example.org"},
        "tree_root": "./tree",
        "output_xlsx": "./out.xlsx",
        "period": {"start": "2026-08-03", "end": "2026-08-07", "timezone": "UTC"},
        "me": {
            "teams_names": ["Pat"],
            "mail_markers": ["Pat Example"],
            "draft_prefix": "[Draft]",
            "calendar_subject_prefixes": ["Meeting"],
        },
        "alerts": {"sender_label": "alerts@example.org"},
        "billing": billing,
        "meetings": {
            "work_group_label": "Example Org work",
            "unconfirmed_group_label": "Unconfirmed (personal?)",
            "held_rule": "teams_conversation_same_day",
        },
        "meetings_file": "meetings.json",
        "tasks_file": "tasks.json",
        "branding": {"preset": "neutral"},
        "style": {"font": "", "calendar_color_scale": {"mid_min": 60, "max_min": 240}, "minute_unit": "m", "theme": "auto"},
    }
    (workdir / "lines.txt").write_text(SYNTHETIC_LINES, encoding="utf-8")
    (workdir / "meetings.json").write_text(json.dumps(SYNTHETIC_MEETINGS), encoding="utf-8")
    (workdir / "tasks.json").write_text(json.dumps(SYNTHETIC_TASKS), encoding="utf-8")
    (workdir / "config.json").write_text(json.dumps(config), encoding="utf-8")

    subprocess.run(
        [sys.executable, str(BUILD_TREE), "--in", "lines.txt", "--out", "tree", "--start", "2026-08-03", "--tz", "UTC"],
        cwd=workdir,
        check=True,
        capture_output=True,
        text=True,
    )
    subprocess.run(
        [sys.executable, str(MAKE_WORKBOOK), "--config", "config.json"],
        cwd=workdir,
        check=True,
        capture_output=True,
        text=True,
    )
    return workdir / "out.xlsx"


def _row_by_label(ws, label: str, col: int = 1) -> int:
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=col).value == label:
            return r
    raise AssertionError(f"Label {label!r} not found in column {col} of {ws.title!r}")


class WorkbookBillingFormulaTests(unittest.TestCase):
    def test_nondefault_parameters_and_formula_dependencies(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = _build_workbook(Path(td))
            wb = load_workbook(xlsx, data_only=False)

            # Tab names and order preserved
            self.assertEqual(wb.sheetnames, EXPECTED_ORDER)

            # Nondefault parameters on Time Spent and Teams Sessions
            ts = wb["Time Spent"]
            self.assertEqual(ts["I1"].value, "Yes")
            self.assertEqual(ts["I2"].value, "Best case")
            self.assertEqual(ts["I3"].value, 20)
            self.assertEqual(ts["I4"].value, 10)
            self.assertEqual(ts["I7"].value, 120)
            self.assertEqual(ts["C3"].value, 7)
            self.assertEqual(ts["I5"].value, "=CEILING(MAX(C3,I3),I4)")

            sessions = wb["Teams Sessions"]
            self.assertEqual(sessions["K1"].value, 15)
            self.assertEqual(sessions["K2"].value, 3)

            # Teams Sessions: whole-minute rounding before padding, then min and increment
            session_rows = [r for r in range(2, sessions.max_row + 1) if hasattr(sessions.cell(row=r, column=1).value, "date")]
            self.assertEqual(len(session_rows), 4)
            for r in session_rows:
                self.assertEqual(sessions.cell(row=r, column=7).value, f"=ROUND((D{r}-C{r})*1440,0)+$K$2")
                self.assertEqual(
                    sessions.cell(row=r, column=8).value,
                    f"=CEILING(MAX(G{r},'Time Spent'!$I$3),'Time Spent'!$I$4)",
                )
            sessions_total_row = _row_by_label(sessions, "Total")

            # Meetings: statuses, elapsed minutes, eligibility, and per-lapse rounding
            meetings = wb["Meetings"]
            by_title = {}
            for r in range(2, meetings.max_row + 1):
                dt_val = meetings.cell(row=r, column=1).value
                if not hasattr(dt_val, "date"):
                    continue
                title = meetings.cell(row=r, column=3).value
                by_title[title] = r
                self.assertEqual(meetings.cell(row=r, column=7).value, f"=ROUND((F{r}-E{r})*1440,0)")
                self.assertEqual(
                    meetings.cell(row=r, column=11).value,
                    f'=IF(AND(D{r}="Example Org work",LEFT(H{r},4)="Held",I{r}<>""),CEILING(MAX(I{r},\'Time Spent\'!$I$3),\'Time Spent\'!$I$4),0)',
                )
                self.assertEqual(
                    meetings.cell(row=r, column=12).value,
                    f'=IF(D{r}<>"Example Org work",0,IF(OR(H{r}="Cancelled",H{r}="Likely not held (chat)"),0,'
                    f'IF(I{r}<>"",CEILING(MAX(I{r},\'Time Spent\'!$I$3),\'Time Spent\'!$I$4),'
                    f'CEILING(MAX(G{r},\'Time Spent\'!$I$3),\'Time Spent\'!$I$4))))',
                )
                self.assertEqual(
                    meetings.cell(row=r, column=13).value,
                    f'=IF(AND(D{r}="Example Org work",LEFT(H{r},4)="Held"),1,0)',
                )
                self.assertEqual(meetings.cell(row=r, column=14).value, f"=IF(L{r}>0,1,0)")

            self.assertTrue(meetings.cell(row=by_title["Quick standup"], column=8).value.startswith("Held (Teams record"))
            self.assertEqual(meetings.cell(row=by_title["Quick standup"], column=9).value, 5)
            self.assertEqual(meetings.cell(row=by_title["Cancelled review"], column=8).value, "Cancelled")
            self.assertTrue(meetings.cell(row=by_title["Morning sync"], column=8).value.startswith("Held (Teams record"))
            self.assertTrue(meetings.cell(row=by_title["Design review"], column=8).value.startswith("Held (conversation"))
            self.assertTrue(meetings.cell(row=by_title["Ghost call"], column=8).value.startswith("Not held"))
            self.assertEqual(meetings.cell(row=by_title["Ghost call"], column=9).value, 18)
            self.assertEqual(meetings.cell(row=by_title["Personal block"], column=4).value, "Unconfirmed (personal?)")

            nm = max(by_title.values())
            daily = wb["Daily Time"]
            day_rows = {
                daily.cell(row=r, column=1).value.date().isoformat(): r
                for r in range(2, daily.max_row + 1)
                if hasattr(daily.cell(row=r, column=1).value, "date")
            }
            self.assertIn("2026-08-07", day_rows)  # day without meetings
            nd = max(day_rows.values())

            # Time Spent cross-sheet dependencies
            self.assertEqual(ts["D2"].value, f"='Teams Sessions'!H{sessions_total_row}")
            self.assertEqual(ts["D3"].value, "=B3*$I$5")
            self.assertEqual(ts["D4"].value, f"=SUM(Meetings!K2:K{nm})")
            self.assertEqual(ts["D5"].value, f"=SUM('Daily Time'!M2:M{nd})")
            self.assertEqual(ts["B5"].value, f'=COUNTIFS(\'Daily Time\'!M2:M{nd},">0")')
            self.assertIn('IF($I$1="Yes"', ts["D6"].value)
            self.assertIn(f"SUMIFS(Meetings!G2:G{nm}", ts["D6"].value)
            self.assertEqual(ts["D7"].value, "=SUM(D2:D6)")
            self.assertEqual(ts["D8"].value, f"=SUM(Meetings!L2:L{nm})+SUM('Daily Time'!P2:P{nd})")
            self.assertEqual(ts["D9"].value, "=D2+D3+D8+D6")
            summary = wb["Summary"]
            meeting_tile = next(r for r in range(1, summary.max_row + 1) if summary.cell(r, 1).value == "Days with an actual meeting (day minimum applies)")
            self.assertEqual(summary.cell(meeting_tile, 2).value, f'=COUNTIFS(\'Daily Time\'!L2:L{nd},">0")')

            # Daily Time dependencies: basis switch, unconfirmed toggle, separate logged & best-case top-ups
            for r in day_rows.values():
                self.assertIn("*'Time Spent'!$I$5", daily.cell(row=r, column=4).value)
                self.assertEqual(daily.cell(row=r, column=5).value, f"=IF('Time Spent'!$I$2=\"Best case\",N{r},K{r})")
                self.assertEqual(daily.cell(row=r, column=6).value, f"=IF('Time Spent'!$I$2=\"Best case\",P{r},M{r})")
                self.assertTrue(daily.cell(row=r, column=7).value.startswith("=IF('Time Spent'!$I$1=\"Yes\","))
                self.assertEqual(daily.cell(row=r, column=13).value, f"=IF(L{r}>0,MAX(0,'Time Spent'!$I$7-K{r}),0)")
                self.assertEqual(daily.cell(row=r, column=16).value, f"=IF(O{r}>0,MAX(0,'Time Spent'!$I$7-N{r}),0)")

            # Reconciliation row 1: Daily Time vs Time Spent
            dt_total_row = _row_by_label(daily, "Total")
            dt_check_row = _row_by_label(daily, "Check vs Time Spent")
            self.assertEqual(
                daily.cell(row=dt_check_row, column=8).value,
                "=IF('Time Spent'!$I$2=\"Best case\",'Time Spent'!D9,'Time Spent'!D7)",
            )
            self.assertEqual(
                daily.cell(row=dt_check_row, column=9).value,
                f'=IF(ROUND(H{dt_total_row}-H{dt_check_row},0)=0,"ties","MISMATCH")',
            )

            # Reconciliation row 2: Day Detail vs Daily Time
            detail = wb["Day Detail"]
            dd_total_row = _row_by_label(detail, "Total")
            dd_check_row = _row_by_label(detail, "Check vs Daily Time")
            self.assertEqual(detail.cell(row=dd_check_row, column=7).value, f"='Daily Time'!H{dt_total_row}")
            self.assertEqual(
                detail.cell(row=dd_check_row, column=11).value,
                f'=IF(ROUND(G{dd_total_row}-G{dd_check_row},0)=0,"ties","MISMATCH")',
            )

            # Day Detail references billing inputs for email, meetings, and unconfirmed items
            detail_formulas = [str(detail.cell(row=r, column=7).value) for r in range(2, dd_total_row)]
            self.assertIn("='Time Spent'!$I$5", detail_formulas)
            self.assertTrue(any(f.startswith("=IF('Time Spent'!$I$2=\"Best case\",Meetings!L") for f in detail_formulas))
            self.assertTrue(any(f.startswith("=IF('Time Spent'!$I$1=\"Yes\",Meetings!G") for f in detail_formulas))

    def test_logged_basis_and_unconfirmed_no_settings(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = _build_workbook(Path(td), meeting_basis="Logged", include_unconfirmed="No")
            ts = load_workbook(xlsx, data_only=False)["Time Spent"]
            self.assertEqual(ts["I1"].value, "No")
            self.assertEqual(ts["I2"].value, "Logged")

    def test_libreoffice_recalculation_when_available(self):
        soffice = shutil.which("libreoffice") or shutil.which("soffice")
        if not soffice:
            self.skipTest("LibreOffice (libreoffice/soffice) not available; only structural formula checks were run")

        with tempfile.TemporaryDirectory() as td:
            d = Path(td)
            xlsx = _build_workbook(d)
            recalc_dir = d / "recalc"
            recalc_dir.mkdir()
            subprocess.run(
                [soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(recalc_dir), str(xlsx)],
                check=True,
                capture_output=True,
                text=True,
            )
            wb = load_workbook(recalc_dir / xlsx.name, data_only=True)
            ts = wb["Time Spent"]
            # Expected with min=20, inc=10, email=7, pad=3, day_min=120, Best case, Unconfirmed=Yes:
            # 4 sessions (all <=20m after +3 padding): 4 * 20 = 80
            # 1 email (7m -> 20m): 20
            # Unconfirmed 2026-08-05 (45m scheduled): 45
            # Logged meetings: Quick standup (5->20) + Morning sync (25->30) = 50
            # Logged day-min top-ups: 08-03 (120-20=100) + 08-04 (120-30=90) = 190
            # Logged total D7 = 80 + 20 + 50 + 190 + 45 = 385
            # Best-case meetings: 08-03 (20) + 08-04 (30+60=90) + 08-06 (18->20) = 130
            # Best-case day-min top-ups: 08-03 (100) + 08-04 (30) + 08-06 (100) = 230
            # Best-case D8 = 130 + 230 = 360; total D9 = 80 + 20 + 360 + 45 = 505
            self.assertEqual(ts["D2"].value, 80)
            self.assertEqual(ts["D3"].value, 20)
            self.assertEqual(ts["D4"].value, 50)
            self.assertEqual(ts["D5"].value, 190)
            self.assertEqual(ts["D6"].value, 45)
            self.assertEqual(ts["D7"].value, 385)
            self.assertEqual(ts["D8"].value, 360)
            self.assertEqual(ts["D9"].value, 505)

            daily = wb["Daily Time"]
            dt_check_row = _row_by_label(daily, "Check vs Time Spent")
            self.assertEqual(daily.cell(row=dt_check_row, column=9).value, "ties")

            detail = wb["Day Detail"]
            dd_check_row = _row_by_label(detail, "Check vs Daily Time")
            self.assertEqual(detail.cell(row=dd_check_row, column=11).value, "ties")


if __name__ == "__main__":
    unittest.main()
