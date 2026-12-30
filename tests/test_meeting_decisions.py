"""Offline unittest coverage for meeting decision rules in scripts/make_workbook.py.

Builds small synthetic workbooks through the CLI using temporary trees and meeting
series, then inspects the Meetings sheet by (date, title) with openpyxl.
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

TEAMS_LINES = """\
2026-08-03|09:00|teams|Project room|Alex|Ready for the check-in?
2026-08-03|09:02|teams|Project room|Morgan|Joining now.
2026-08-10|14:10|teams|Project room|Alex|Quick update before afternoon calls.
2026-08-10|14:12|teams|Project room|Morgan|Got it.
"""

CUSTOM_WORK_GROUP = "Client delivery"
CUSTOM_UNCONFIRMED_GROUP = "Pending review"
CUSTOM_LABELS = {
    "held_card": "Verified (card + chat)",
    "held_conversation": "Verified (chat day)",
    "not_held": "Skipped (no chat)",
    "cancelled": "Called off",
    "likely_not_held": "Deferred (notice)",
    "scheduled": "Calendar only",
}

MEETING_SERIES = [
    {
        "title": "Design review",
        "group": "work",
        "start": "10:00",
        "end": "10:45",
        "dates": ["2026-08-04"],
        "actual_min": 42,
        "evidence": "Teams meeting card: 42m",
    },
    {
        "title": "Recurring sync",
        "group": "work",
        "start": "13:00",
        "end": "14:00",
        "dates": ["2026-08-03", "2026-08-05"],
        "evidence": "Calendar series A",
    },
    {
        "title": "Budget check",
        "group": "work",
        "start": "15:00",
        "end": "15:30",
        "dates": ["2026-08-10"],
        "status": CUSTOM_LABELS["likely_not_held"],
        "evidence": "Email: postponed to next week",
    },
    {
        "title": "Personal errand",
        "group": "unconfirmed",
        "start": "17:00",
        "end": "18:00",
        "dates": ["2026-08-03"],
        "evidence": "Calendar hold",
    },
]


def _run(*args: str, cwd: Path) -> None:
    result = subprocess.run([PY, *args], cwd=cwd, capture_output=True, text=True)
    if result.returncode != 0:
        raise AssertionError(
            f"Command failed ({result.returncode}): {' '.join(args)}\n"
            f"stdout:\n{result.stdout}\nstderr:\n{result.stderr}"
        )


def _read_meetings(xlsx_path: Path) -> dict[tuple[str, str], dict[str, object]]:
    wb = load_workbook(xlsx_path, data_only=False)
    try:
        ws = wb["Meetings"]
        rows: dict[tuple[str, str], dict[str, object]] = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not hasattr(row[0], "date"):
                continue
            key = (row[0].date().isoformat(), str(row[2]))
            rows[key] = {
                "group": row[3],
                "status": row[7],
                "actual_min": row[8],
                "evidence": row[9],
            }
        return rows
    finally:
        wb.close()


class TestMeetingDecisions(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.workdir = Path(self._tmp.name)

        (self.workdir / "lines.txt").write_text(TEAMS_LINES, encoding="utf-8")
        (self.workdir / "meetings.json").write_text(
            json.dumps(MEETING_SERIES), encoding="utf-8"
        )
        (self.workdir / "tasks.json").write_text("[]", encoding="utf-8")

        _run(
            str(ROOT / "scripts" / "build_tree.py"),
            "--in",
            "lines.txt",
            "--out",
            "tree",
            "--start",
            "2026-08-01",
            "--tz",
            "America/New_York",
            cwd=self.workdir,
        )

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def _build_workbook(self, name: str, held_rule: str) -> dict[tuple[str, str], dict[str, object]]:
        cfg = {
            "org": {"name": "Example Org", "domain": "org.example"},
            "tree_root": "./tree",
            "output_xlsx": f"./{name}.xlsx",
            "period": {
                "start": "2026-08-01",
                "end": "2026-08-31",
                "timezone": "America/New_York",
            },
            "me": {
                "teams_names": ["Morgan"],
                "mail_markers": ["Morgan Example"],
                "draft_prefix": "[Draft]",
                "calendar_subject_prefixes": ["Meeting"],
            },
            "alerts": {"sender_label": "alerts@org.example"},
            "billing": {
                "min_lapse_min": 15,
                "increment_min": 15,
                "email_actual_min": 5,
                "session_gap_min": 20,
                "session_padding_min": 2,
                "meeting_day_min": 0,
                "meeting_basis": "Logged",
                "include_unconfirmed": "No",
            },
            "meetings": {
                "work_group_label": CUSTOM_WORK_GROUP,
                "unconfirmed_group_label": CUSTOM_UNCONFIRMED_GROUP,
                "labels": CUSTOM_LABELS,
                "held_rule": held_rule,
            },
            "meetings_file": "meetings.json",
            "tasks_file": "tasks.json",
            "branding": {"preset": "neutral"},
            "style": {
                "font": "",
                "calendar_color_scale": {"mid_min": 60, "max_min": 240},
                "minute_unit": "m",
                "theme": "auto",
            },
        }
        cfg_path = self.workdir / f"{name}.json"
        cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
        _run(
            str(ROOT / "scripts" / "make_workbook.py"),
            "--config",
            str(cfg_path),
            cwd=self.workdir,
        )
        return _read_meetings(self.workdir / f"{name}.xlsx")

    def test_teams_conversation_same_day_rule(self) -> None:
        rows = self._build_workbook("conv_rule", "teams_conversation_same_day")
        self.assertEqual(len(rows), 5)

        # Card on a day with no Teams conversation: marked not held, duration kept,
        # and evidence explains both the rule and the excluded card.
        card_no_conv = rows[("2026-08-04", "Design review")]
        self.assertEqual(card_no_conv["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(card_no_conv["status"], CUSTOM_LABELS["not_held"])
        self.assertEqual(card_no_conv["actual_min"], 42)
        self.assertEqual(
            card_no_conv["evidence"],
            "Teams meeting card: 42m; rule: no Teams conversation that day = no meeting; Teams card exists but is not counted",
        )

        # Recurring series splits outcomes by each date's evidence.
        rec_with_conv = rows[("2026-08-03", "Recurring sync")]
        self.assertEqual(rec_with_conv["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(rec_with_conv["status"], CUSTOM_LABELS["held_conversation"])
        self.assertIsNone(rec_with_conv["actual_min"])
        self.assertEqual(rec_with_conv["evidence"], "Calendar series A")

        rec_no_conv = rows[("2026-08-05", "Recurring sync")]
        self.assertEqual(rec_no_conv["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(rec_no_conv["status"], CUSTOM_LABELS["not_held"])
        self.assertIsNone(rec_no_conv["actual_min"])
        self.assertEqual(
            rec_no_conv["evidence"],
            "Calendar series A; rule: no Teams conversation that day = no meeting",
        )

        # Explicit postponement status wins even on a conversation day.
        postponed = rows[("2026-08-10", "Budget check")]
        self.assertEqual(postponed["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(postponed["status"], CUSTOM_LABELS["likely_not_held"])
        self.assertIsNone(postponed["actual_min"])
        self.assertEqual(postponed["evidence"], "Email: postponed to next week")

        # Unconfirmed series stays on the configured scheduled label even on a conversation day.
        unconfirmed = rows[("2026-08-03", "Personal errand")]
        self.assertEqual(unconfirmed["group"], CUSTOM_UNCONFIRMED_GROUP)
        self.assertEqual(unconfirmed["status"], CUSTOM_LABELS["scheduled"])
        self.assertIsNone(unconfirmed["actual_min"])
        self.assertEqual(unconfirmed["evidence"], "Calendar hold")

    def test_none_rule_uses_configured_scheduled_label(self) -> None:
        rows = self._build_workbook("none_rule", "none")
        self.assertEqual(len(rows), 5)

        card_no_conv = rows[("2026-08-04", "Design review")]
        self.assertEqual(card_no_conv["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(card_no_conv["status"], CUSTOM_LABELS["scheduled"])
        self.assertEqual(card_no_conv["actual_min"], 42)
        self.assertEqual(card_no_conv["evidence"], "Teams meeting card: 42m")

        for date_str in ("2026-08-03", "2026-08-05"):
            rec = rows[(date_str, "Recurring sync")]
            self.assertEqual(rec["group"], CUSTOM_WORK_GROUP)
            self.assertEqual(rec["status"], CUSTOM_LABELS["scheduled"])
            self.assertIsNone(rec["actual_min"])
            self.assertEqual(rec["evidence"], "Calendar series A")

        # Explicit postponement still overrides the rule.
        postponed = rows[("2026-08-10", "Budget check")]
        self.assertEqual(postponed["group"], CUSTOM_WORK_GROUP)
        self.assertEqual(postponed["status"], CUSTOM_LABELS["likely_not_held"])
        self.assertIsNone(postponed["actual_min"])
        self.assertEqual(postponed["evidence"], "Email: postponed to next week")

        unconfirmed = rows[("2026-08-03", "Personal errand")]
        self.assertEqual(unconfirmed["group"], CUSTOM_UNCONFIRMED_GROUP)
        self.assertEqual(unconfirmed["status"], CUSTOM_LABELS["scheduled"])
        self.assertIsNone(unconfirmed["actual_min"])
        self.assertEqual(unconfirmed["evidence"], "Calendar hold")


if __name__ == "__main__":
    unittest.main()
