"""Exercise the generated report's date controls with known workbook values."""

from __future__ import annotations

import datetime as dt
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from html.parser import HTMLParser
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
BUILDER = ROOT / "scripts" / "build_report.py"
HARNESS = ROOT / "tests" / "report_ranges.js"
NODE = shutil.which("node")


class InlineScript(HTMLParser):
    """Capture the generated page's inline report script."""

    def __init__(self) -> None:
        super().__init__()
        self.in_script = False
        self.parts: list[str] = []
        self.scripts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "script":
            self.in_script = True
            self.parts = []

    def handle_data(self, data: str) -> None:
        if self.in_script:
            self.parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "script" and self.in_script:
            self.scripts.append("".join(self.parts))
            self.in_script = False


def make_workbook(path: Path) -> None:
    """Create a six-day workbook with values spanning two partial months."""
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary.append(["Metric", "Value"])

    spent = wb.create_sheet("Time Spent")
    spent.append(["Line item", "", "", "Minutes"])
    for index, label in enumerate(("Teams", "Email", "Meetings", "Top-up", "Unconfirmed"), start=2):
        spent.cell(index, 1, label)
    spent["D7"] = 240

    daily = wb.create_sheet("Daily Time")
    daily.append([
        "Date", "Day", "Teams", "Email", "unused", "unused", "Unconfirmed", "Total", "Hours", "",
        "helper: meeting min (logged)", "helper: qualifying meetings (logged)", "Top-up (logged)",
        "helper: meeting min (best)", "helper: qualifying meetings (best)", "Top-up (best)",
    ])
    # teams, email, unc, meetL, daysL, topL, meetB, daysB, topB
    values = [
        (40, 10, 0, 0, 0, 0, 0, 0, 0),
        (20, 0, 5, 30, 1, 0, 40, 1, 20),
        (0, 15, 0, 0, 0, 0, 0, 0, 0),
        (30, 10, 0, 20, 1, 50, 30, 1, 40),
        (0, 0, 10, 0, 0, 0, 0, 0, 0),
        (0, 0, 0, 0, 0, 0, 0, 0, 0),
    ]
    dates = [dt.date(2026, 1, 29) + dt.timedelta(days=i) for i in range(6)]
    for date, (teams, email, unc, meet_l, days_l, top_l, meet_b, days_b, top_b) in zip(dates, values):
        row = [date, date.strftime("%a"), teams, email, 0, 0, unc, 0, 0, 0, meet_l, days_l, top_l, meet_b, days_b, top_b]
        daily.append(row)

    meetings = wb.create_sheet("Meetings")
    meetings.append(["Date", "Meeting", "Status", "Teams actual (min)", "Evidence"])
    meetings.append([dates[1], "January held", "Held (conversation that day)", 20, "Teams chat"])
    meetings.append([dates[2], "January skipped", "Not held (no conversation that day)", 0, "No conversation"])
    meetings.append([dates[3], "February held", "Held (Teams record + conversation)", 30, "Teams chat"])
    meetings.append([dates[4], "February skipped", "Not held (no conversation that day)", 0, "No conversation"])

    tasks = wb.create_sheet("Tasks")
    tasks.append(["#", "Task", "Status", "Raised", "Est. low (h)", "Est. high (h)", "Est. likely (h)"])
    tasks.append([1, "January follow-up", "Open", dates[1], 1, 2, 1.5])
    tasks.append([2, "February review", "Open", dates[3], 1, 3, 2])
    tasks.append([3, "Period close", "Suggested", dates[5], 0.5, 1, 0.5])

    sessions = wb.create_sheet("Teams Sessions")
    sessions.append(["Date", "Session"])
    sessions.append([dates[0], "First session"])
    communications = wb.create_sheet("Communications")
    communications.append(["Date", "Time", "Channel", "Category", "Sender", "Subject", "Text", "Involvement"])
    communications.append([dates[0], "09:00", "Email", "Staff", "Me", "First email", "", "Author"])
    wb.save(path)


def scenario(name: str, expected: dict, *, query: str = "", actions: list[dict] | None = None) -> dict:
    return {"name": name, "query": query, "actions": actions or [], "expected": expected}


WHOLE = {
    "range": "2026-01-29 to 2026-02-03 · 6 days",
    "loggedMinutes": 240,
    "bestMinutes": 270,
    "meetingDays": 2,
    "taskEffort": 4.0,
    "heldRows": [
        ["2026-01-30", "January held", "Held (conversation that day)", "20", "Teams chat"],
        ["2026-02-01", "February held", "Held (Teams record + conversation)", "30", "Teams chat"],
    ],
    "skippedRows": [
        ["2026-01-31", "January skipped", "Not held (no conversation that day)"],
        ["2026-02-02", "February skipped", "Not held (no conversation that day)"],
    ],
    "taskNames": ["January follow-up", "February review", "Period close"],
    "monthHeadings": ["January 2026 · 2:00 h:mm", "February 2026 · 2:00 h:mm"],
    "inactiveDay": "3",
}


class ReportRangeTests(unittest.TestCase):
    @unittest.skipUnless(NODE, "Node.js is not installed; inline JavaScript behavior cannot be exercised")
    def test_inline_report_filters_two_partial_months(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            temp = Path(folder)
            workbook_path = temp / "synthetic.xlsx"
            config_path = temp / "config.json"
            report_path = temp / "report.html"
            script_path = temp / "report-inline.js"
            expectations_path = temp / "expectations.json"
            make_workbook(workbook_path)
            config_path.write_text(json.dumps({
                "org": {"name": "Synthetic Example"},
                "output_xlsx": str(workbook_path),
                "period": {"start": "2026-01-29", "end": "2026-02-03"},
                "branding": {"preset": "neutral"},
                "style": {"theme": "light"},
            }), encoding="utf-8")

            result = subprocess.run(
                [sys.executable, str(BUILDER), "--config", str(config_path), "--workbook", str(workbook_path), "--out", str(report_path)],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(result.returncode, 0, msg=result.stdout + result.stderr)
            parser = InlineScript()
            parser.feed(report_path.read_text(encoding="utf-8"))
            self.assertEqual(len(parser.scripts), 1, "generated report should contain one inline script")
            script_path.write_text(parser.scripts[0], encoding="utf-8")

            partial = {
                "range": "2026-01-30 to 2026-02-01 · 3 days", "loggedMinutes": 180, "bestMinutes": 210,
                "meetingDays": 2, "taskEffort": 3.5,
                "heldRows": [WHOLE["heldRows"][0], WHOLE["heldRows"][1]],
                "skippedRows": [WHOLE["skippedRows"][0]],
                "taskNames": ["January follow-up", "February review"],
                "monthHeadings": ["January 2026 · 1:10 h:mm", "February 2026 · 1:50 h:mm"],
            }
            jan31_to_feb2 = {
                "range": "2026-01-31 to 2026-02-02 · 3 days", "loggedMinutes": 135, "bestMinutes": 135,
                "meetingDays": 1, "taskEffort": 2.0,
                "heldRows": [WHOLE["heldRows"][1]],
                "skippedRows": WHOLE["skippedRows"],
                "taskNames": ["February review"],
                "monthHeadings": ["January 2026 · 0:15 h:mm", "February 2026 · 2:00 h:mm"],
            }
            february = {
                "range": "2026-02-01 to 2026-02-03 · 3 days", "loggedMinutes": 120, "bestMinutes": 120,
                "meetingDays": 1, "taskEffort": 2.5,
                "heldRows": [WHOLE["heldRows"][1]], "skippedRows": [WHOLE["skippedRows"][1]],
                "taskNames": ["February review", "Period close"],
                "monthHeadings": ["February 2026 · 2:00 h:mm"], "inactiveDay": "3",
            }
            scenarios = [
                scenario("whole period", WHOLE),
                scenario("URL preselection", {
                    **partial, "range": "2026-01-30 to 2026-01-31 · 2 days", "loggedMinutes": 70,
                    "bestMinutes": 100, "meetingDays": 1, "taskEffort": 1.5,
                    "heldRows": [WHOLE["heldRows"][0]], "skippedRows": [WHOLE["skippedRows"][0]],
                    "taskNames": ["January follow-up"], "monthHeadings": ["January 2026 · 1:10 h:mm"],
                }, query="?from=2026-01-30&to=2026-01-31"),
                scenario("unknown URL dates fall back to period bounds", WHOLE, query="?from=2026-01-28&to=2026-02-04"),
                scenario("From and To include both boundary dates", jan31_to_feb2,
                         actions=[{"control": "from", "value": "2026-01-31"}, {"control": "to", "value": "2026-02-02"}]),
                scenario("reversed From and To are normalized", partial,
                         actions=[{"control": "from", "value": "2026-02-01"}, {"control": "to", "value": "2026-01-30"}]),
                scenario("quick month", february, actions=[{"control": "month", "value": "2026-02"}]),
                scenario("reset restores whole period", WHOLE, query="?from=2026-01-31&to=2026-02-01",
                         actions=[{"control": "reset"}]),
            ]
            expectations_path.write_text(json.dumps({"scenarios": scenarios}), encoding="utf-8")
            checked = subprocess.run(
                [NODE, str(HARNESS), str(script_path), str(expectations_path)],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(checked.returncode, 0, msg=checked.stdout + checked.stderr)
            self.assertIn("report range scenarios passed: 7", checked.stdout)


if __name__ == "__main__":
    unittest.main()
