"""Inclusive period filtering for expanded meeting occurrences."""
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
PERIOD_START = "2026-08-03"
PERIOD_END = "2026-08-05"

SERIES = [
    {
        "title": "Boundary work",
        "group": "work",
        "start": "09:00",
        "end": "09:30",
        "dates": ["2026-08-02", PERIOD_START, PERIOD_END, "2026-08-06"],
        "status": "Held (Teams record)",
        "actual_min": 25,
    },
    {
        "title": "Unconfirmed block",
        "group": "unconfirmed",
        "start": "11:00",
        "end": "11:45",
        "dates": ["2026-08-03", "2026-08-06"],
    },
    {
        "title": "Outside only",
        "group": "work",
        "start": "13:00",
        "end": "14:00",
        "dates": ["2026-08-01", "2026-08-07"],
        "actual_min": 50,
    },
]


def _build(workdir: Path, meetings: list[dict]) -> Path:
    workdir.mkdir(parents=True, exist_ok=True)
    (workdir / "tree").mkdir()
    config = {
        "tree_root": "tree",
        "output_xlsx": "out.xlsx",
        "period": {"start": PERIOD_START, "end": PERIOD_END, "timezone": "UTC"},
        "me": {"teams_names": [], "mail_markers": []},
        "billing": {
            "min_lapse_min": 10,
            "increment_min": 5,
            "meeting_day_min": 60,
            "meeting_basis": "Best case",
            "include_unconfirmed": "Yes",
        },
        "meetings": {"held_rule": "none"},
        "meetings_file": "meetings.json",
    }
    (workdir / "config.json").write_text(json.dumps(config), encoding="utf-8")
    (workdir / "meetings.json").write_text(json.dumps(meetings), encoding="utf-8")
    subprocess.run(
        [sys.executable, str(MAKE_WORKBOOK), "--config", "config.json"],
        cwd=workdir,
        check=True,
        capture_output=True,
        text=True,
    )
    return workdir / "out.xlsx"


def _meeting_rows(ws) -> list[tuple]:
    return [
        tuple(ws.cell(row=r, column=c).value for c in range(1, 16))
        for r in range(2, ws.max_row + 1)
        if hasattr(ws.cell(row=r, column=1).value, "date")
    ]


def _meeting_detail_events(ws) -> list[str]:
    return [
        ws.cell(row=r, column=4).value
        for r in range(2, ws.max_row + 1)
        if ws.cell(row=r, column=3).value in ("Meeting", "Unconfirmed item")
    ]


class MeetingPeriodTests(unittest.TestCase):
    def test_occurrences_are_filtered_before_workbook_ranges(self):
        trimmed = [
            {**SERIES[0], "dates": [PERIOD_START, PERIOD_END]},
            {**SERIES[1], "dates": [PERIOD_START]},
        ]
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            full_book = load_workbook(_build(root / "full", SERIES), data_only=False)
            trimmed_book = load_workbook(_build(root / "trimmed", trimmed), data_only=False)

            meetings = full_book["Meetings"]
            rows = _meeting_rows(meetings)
            self.assertEqual([r[2] for r in rows], ["Boundary work", "Unconfirmed block", "Boundary work"])
            self.assertEqual([r[0].date().isoformat() for r in rows], [PERIOD_START, PERIOD_START, PERIOD_END])
            self.assertEqual(rows[0][7], "Held (Teams record)")
            self.assertEqual(rows[0][8], 25)
            self.assertEqual(rows[1][3], "Unconfirmed (personal?)")
            self.assertNotIn("Outside only", [r[2] for r in rows])

            detail_events = _meeting_detail_events(full_book["Day Detail"])
            self.assertEqual(len(detail_events), 3)
            self.assertTrue(any("Boundary work" in event for event in detail_events))
            self.assertTrue(any("Unconfirmed block" in event for event in detail_events))
            self.assertFalse(any("Outside only" in event for event in detail_events))

            ts = full_book["Time Spent"]
            self.assertEqual(ts["D4"].value, "=SUM(Meetings!K2:K4)")
            self.assertEqual(ts["D6"].value, '=IF($I$1="Yes",SUMIFS(Meetings!G2:G4,Meetings!D2:D4,"Unconfirmed*",Meetings!A2:A4,"<="&DATE(2026,8,5)),0)')
            self.assertEqual(ts["D8"].value, "=SUM(Meetings!L2:L4)+SUM('Daily Time'!P2:P4)")
            self.assertEqual(ts["D9"].value, "=D2+D3+D8+D6")
            self.assertEqual(_meeting_rows(full_book["Meetings"]), _meeting_rows(trimmed_book["Meetings"]))
            self.assertEqual(_meeting_detail_events(full_book["Day Detail"]), _meeting_detail_events(trimmed_book["Day Detail"]))
            self.assertEqual(
                [ts.cell(r, 4).value for r in range(2, 10)],
                [trimmed_book["Time Spent"].cell(r, 4).value for r in range(2, 10)],
            )

    @unittest.skipUnless(shutil.which("libreoffice") or shutil.which("soffice"),
                         "LibreOffice unavailable; formula structure is inspected separately")
    def test_libreoffice_totals_match_independently_trimmed_input(self):
        soffice = shutil.which("libreoffice") or shutil.which("soffice")
        trimmed = [
            {**SERIES[0], "dates": [PERIOD_START, PERIOD_END]},
            {**SERIES[1], "dates": [PERIOD_START]},
        ]
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            recalculated = []
            for name, entries in (("full", SERIES), ("trimmed", trimmed)):
                folder = root / name
                xlsx = _build(folder, entries)
                out = folder / "recalc"
                out.mkdir()
                subprocess.run(
                    [soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(out), str(xlsx)],
                    check=True,
                    capture_output=True,
                    text=True,
                )
                recalculated.append(load_workbook(out / xlsx.name, data_only=True))
            for sheet, cells in (("Time Spent", ("D4", "D6", "D7", "D8", "D9")),):
                self.assertEqual(
                    [recalculated[0][sheet][cell].value for cell in cells],
                    [recalculated[1][sheet][cell].value for cell in cells],
                )


if __name__ == "__main__":
    unittest.main()
