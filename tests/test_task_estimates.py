#!/usr/bin/env python3
"""Focused unittest coverage verifying that task effort estimates stay separate from tracked time.

Generates temporary workbooks via the real CLI scripts (build_tree.py and make_workbook.py) using
synthetic Requested and Suggested tasks with fractional hour ranges, then inspects the Tasks tab
and tracked-time tabs structurally with openpyxl without evaluating or claiming calculated totals.
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
PY = sys.executable

LINES = """\
2026-07-01||staff|mail|Riley Chen|Weekly sync notes and open questions
2026-07-02||related|mail|Pat Example|Follow-up on licence quote
2026-07-03||alerts|CPU alert|noreply@northwind.example|CPU usage exceeds 90% threshold
2026-07-01|09:05|teams|Riley Chen (1:1)|Riley|Can you check the re-opening ticket?
2026-07-01|09:12|teams|Riley Chen (1:1)|Pat|Checking now.
2026-07-08|13:00|teams|Weekly sync|Riley|Joining the call
2026-07-08|13:04|teams|Weekly sync|Pat|Here too
"""

MEETINGS = [
    {
        "title": "Weekly sync",
        "group": "work",
        "start": "13:00",
        "end": "14:00",
        "dates": ["2026-07-01", "2026-07-08"],
        "actual_min": 45,
        "evidence": "Teams: ended after 45m",
    },
    {
        "title": "Unconfirmed block",
        "group": "unconfirmed",
        "start": "17:00",
        "end": "18:00",
        "dates": ["2026-07-02"],
    },
]

TASKS = [
    {
        "task": "Fix tickets that re-open after closing",
        "source": "Teams: Riley Chen (1:1)",
        "requested_by": "Riley Chen",
        "raised": "2026-07-01",
        "status": "Open",
        "low_h": 1.25,
        "high_h": 2.75,
        "basis": "Notification mail re-triggers workflow; multiple examples",
        "evidence": "Requested",
    },
    {
        "task": "Audit licence renewal counts",
        "source": "Email: follow-up thread",
        "requested_by": "Pat Example",
        "raised": "2026-07-02",
        "status": "In progress",
        "low_h": 0.5,
        "high_h": 1.5,
        "basis": "Cross-check active seats against quote request",
        "evidence": "Requested",
    },
    {
        "task": "Reduce alert noise",
        "source": "Email alerts: CPU alert",
        "requested_by": "-",
        "raised": "2026-07-03",
        "status": "Suggested, not requested",
        "low_h": 2.5,
        "high_h": 4.0,
        "basis": "Threshold tuning and suppression rules",
        "evidence": "Suggested",
    },
]


def _make_config(output_xlsx: str, tasks_file: str | None) -> dict:
    cfg = {
        "org": {"name": "Northwind Trading Co.", "domain": "northwind.example"},
        "tree_root": "./tree",
        "output_xlsx": output_xlsx,
        "period": {"start": "2026-07-01", "end": "2026-07-10", "timezone": "America/New_York"},
        "me": {
            "teams_names": ["Pat"],
            "mail_markers": ["Pat Example"],
            "draft_prefix": "[Draft]",
            "calendar_subject_prefixes": ["Meeting"],
        },
        "alerts": {"sender_label": "noreply@northwind.example"},
        "billing": {
            "min_lapse_min": 15,
            "increment_min": 15,
            "email_actual_min": 5,
            "session_gap_min": 20,
            "session_padding_min": 2,
            "meeting_day_min": 240,
            "meeting_basis": "Logged",
            "include_unconfirmed": "No",
        },
        "meetings": {
            "work_group_label": "Northwind work",
            "unconfirmed_group_label": "Unconfirmed (personal?)",
            "held_rule": "teams_conversation_same_day",
        },
        "meetings_file": "meetings.json",
        "branding": {"preset": "neutral"},
        "style": {
            "font": "",
            "calendar_color_scale": {"mid_min": 60, "max_min": 240},
            "minute_unit": "m",
            "theme": "auto",
        },
    }
    if tasks_file is not None:
        cfg["tasks_file"] = tasks_file
    return cfg


def _sheet_values(ws) -> list[list[object]]:
    return [[cell.value for cell in row] for row in ws.iter_rows()]


class TestTaskEstimateSeparation(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmpdir = tempfile.TemporaryDirectory()
        cls.workdir = Path(cls._tmpdir.name)
        (cls.workdir / "lines.txt").write_text(LINES, encoding="utf-8")
        (cls.workdir / "meetings.json").write_text(json.dumps(MEETINGS), encoding="utf-8")
        (cls.workdir / "tasks.json").write_text(json.dumps(TASKS), encoding="utf-8")

        cls._run_cli(
            str(ROOT / "scripts" / "build_tree.py"),
            "--in",
            "lines.txt",
            "--out",
            "tree",
            "--start",
            "2026-07-01",
            "--tz",
            "America/New_York",
        )

        (cls.workdir / "with_tasks.json").write_text(
            json.dumps(_make_config("./with_tasks.xlsx", "tasks.json")),
            encoding="utf-8",
        )
        (cls.workdir / "without_tasks.json").write_text(
            json.dumps(_make_config("./without_tasks.xlsx", None)),
            encoding="utf-8",
        )

        cls._run_cli(str(ROOT / "scripts" / "make_workbook.py"), "--config", "with_tasks.json")
        cls._run_cli(str(ROOT / "scripts" / "make_workbook.py"), "--config", "without_tasks.json")

        cls.wb_tasks = load_workbook(cls.workdir / "with_tasks.xlsx", data_only=False)
        cls.wb_none = load_workbook(cls.workdir / "without_tasks.xlsx", data_only=False)

    @classmethod
    def tearDownClass(cls) -> None:
        cls.wb_tasks.close()
        cls.wb_none.close()
        cls._tmpdir.cleanup()

    @classmethod
    def _run_cli(cls, *args: str) -> None:
        result = subprocess.run([PY, *args], cwd=cls.workdir, capture_output=True, text=True)
        if result.returncode != 0:
            raise AssertionError(f"CLI failed ({result.returncode}): {' '.join(args)}\n{result.stdout}\n{result.stderr}")

    def test_tasks_tab_attribution_evidence_inputs_and_formulas(self) -> None:
        ws = self.wb_tasks["Tasks"]
        expected_headers = [
            "#",
            "Task",
            "Source",
            "Requested by",
            "Raised",
            "Status",
            "Est. low (h)",
            "Est. high (h)",
            "Est. likely (h)",
            "Basis for estimate",
            "Evidence",
        ]
        self.assertEqual([ws.cell(row=1, column=i).value for i in range(1, 12)], expected_headers)

        seen_evidence = set()
        for row_idx, task in enumerate(TASKS, start=2):
            self.assertEqual(ws.cell(row=row_idx, column=1).value, row_idx - 1)
            self.assertEqual(ws.cell(row=row_idx, column=2).value, task["task"])
            self.assertEqual(ws.cell(row=row_idx, column=3).value, task["source"])
            self.assertEqual(ws.cell(row=row_idx, column=4).value, task["requested_by"])
            raised = ws.cell(row=row_idx, column=5).value
            self.assertTrue(hasattr(raised, "date"), f"row {row_idx} Raised cell should be a date")
            self.assertEqual(raised.date().isoformat(), task["raised"])
            self.assertEqual(ws.cell(row=row_idx, column=6).value, task["status"])

            low_cell = ws.cell(row=row_idx, column=7)
            high_cell = ws.cell(row=row_idx, column=8)
            likely_cell = ws.cell(row=row_idx, column=9)

            self.assertEqual(low_cell.value, task["low_h"])
            self.assertEqual(high_cell.value, task["high_h"])
            self.assertEqual(likely_cell.value, f"=AVERAGE(G{row_idx}:H{row_idx})")

            for editable in (low_cell, high_cell):
                self.assertEqual(editable.fill.fill_type, "solid")
                self.assertTrue((editable.fill.fgColor.rgb or "").upper().endswith("FFFF00"))
                self.assertTrue((editable.font.color.rgb or "").upper().endswith("0000FF"))
                self.assertEqual(editable.number_format, "0.0")

            self.assertNotEqual(likely_cell.fill.fill_type, "solid")
            self.assertEqual(likely_cell.number_format, "0.0")

            self.assertEqual(ws.cell(row=row_idx, column=10).value, task["basis"])
            evidence = ws.cell(row=row_idx, column=11).value
            self.assertEqual(evidence, task["evidence"])
            seen_evidence.add(evidence)

        self.assertEqual(seen_evidence, {"Requested", "Suggested"})

        last_task_row = len(TASKS) + 1
        total_row = last_task_row + 1
        self.assertEqual(ws.cell(row=total_row, column=2).value, "Total estimated effort (hours)")
        for col_idx, col_letter in ((7, "G"), (8, "H"), (9, "I")):
            cell = ws.cell(row=total_row, column=col_idx)
            self.assertEqual(cell.value, f"=SUM({col_letter}2:{col_letter}{last_task_row})")
            self.assertEqual(cell.number_format, "0.0")

        note_text = str(ws.cell(row=total_row + 2, column=2).value or "")
        self.assertIn("estimates", note_text.lower())
        self.assertIn("not tracked time", note_text.lower())
        self.assertIn("yellow cells are inputs", note_text.lower())
        self.assertIn("suggested", note_text.lower())
        self.assertIn("not requested", note_text.lower())

    def test_tracked_time_inputs_and_billing_formulas_independent_of_tasks(self) -> None:
        tracked_sheets = (
            "Time Spent",
            "Daily Time",
            "Day Detail",
            "Teams Sessions",
            "Teams Messages",
            "Meetings",
            "Calendar View",
            "Communications",
            "Alert Rollup",
        )
        for name in tracked_sheets:
            with self.subTest(sheet=name):
                self.assertEqual(
                    _sheet_values(self.wb_tasks[name]),
                    _sheet_values(self.wb_none[name]),
                    f"{name} tab changed when tasks were added",
                )
                for row in self.wb_tasks[name].iter_rows():
                    for cell in row:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            self.assertNotIn("Tasks!", cell.value, f"{name}!{cell.coordinate} should not reference Tasks")

        ts_with = self.wb_tasks["Time Spent"]
        ts_none = self.wb_none["Time Spent"]
        for ref in ("I1", "I2", "I3", "I4", "I5", "I7", "C3", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "D9"):
            self.assertEqual(ts_with[ref].value, ts_none[ref].value)

        # Verify Summary keeps billed time pointed at Time Spent and task estimates pointed at Tasks.
        summary_with = {
            row[0].value: (row[1].value, row[2].value)
            for row in self.wb_tasks["Summary"].iter_rows(min_row=6)
            if row[0].value is not None
        }
        summary_none = {
            row[0].value: (row[1].value, row[2].value)
            for row in self.wb_none["Summary"].iter_rows(min_row=6)
            if row[0].value is not None
        }

        billed_key = "My billed time (h), logged basis"
        best_case_key = "  same, best case (ignores the held rule) (h)"
        est_key = "Estimated task effort, likely (h)"
        self.assertEqual(summary_with[billed_key], summary_none[billed_key])
        self.assertEqual(summary_with[best_case_key], summary_none[best_case_key])
        self.assertEqual(summary_with[billed_key][0], "='Time Spent'!E7")
        self.assertEqual(summary_with[best_case_key][0], "='Time Spent'!E9")

        self.assertEqual(summary_with[est_key][0], f"=Tasks!I{len(TASKS) + 2}")
        self.assertEqual(summary_none[est_key][0], "=Tasks!I2")
        self.assertIn("estimates, not tracked time", str(summary_with[est_key][1]).lower())

        # Empty-task totals and Summary links must not introduce circular formulas.
        ws_none_tasks = self.wb_none["Tasks"]
        self.assertEqual(ws_none_tasks.cell(row=2, column=2).value, "Total estimated effort (hours)")
        for col_idx, col_letter in ((7, "G"), (8, "H"), (9, "I")):
            self.assertEqual(ws_none_tasks.cell(row=2, column=col_idx).value, "=0")

        summary_empty = {
            row[0].value: row[1].value
            for row in self.wb_none["Summary"].iter_rows(min_row=6)
            if row[0].value is not None
        }
        self.assertEqual(summary_empty[est_key], "=Tasks!I2")
        self.assertEqual(summary_empty["Tasks identified"], "=0")
        self.assertEqual(summary_empty["  of which open or unknown status"], "=0")


if __name__ == "__main__":
    unittest.main()
