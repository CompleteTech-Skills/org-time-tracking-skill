"""Focused tests for value-only report extraction from synthetic workbooks."""

import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import build_report


def workbook(*, communications=True, cached_total=120):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    daily = wb.create_sheet("Daily Time")
    headers = ["Date", "Day", "Teams", "Email", "Unconfirmed", "x", "x", "Total", "Hours", "", "helper: meeting min (logged)", "helper: qualifying meetings (logged)", "Top-up (logged)", "helper: meeting min (best)", "helper: qualifying meetings (best)", "Top-up (best)"]
    daily.append(headers)
    # The first meeting day has two qualifying meetings and a real top-up;
    # the second has a qualifying meeting but no top-up. The final date is out
    # of range for the communications and sessions below.
    daily.append([dt.date(2025, 2, 3), "Mon", 30, 5, 0, None, None, 35, 0.6, None, 20, 2, 40, 25, 1, 35])
    daily.append([dt.date(2025, 2, 4), "Tue", 0, 0, 0, None, None, 0, 0, None, 0, 1, 0, 0, 1, 0])
    daily.append([dt.date(2025, 2, 5), "Wed", 0, 0, 0, None, None, 0, 0, None, 0, 0, 0, 0, 0, 0])

    ts = wb.create_sheet("Time Spent")
    for row, label in enumerate(["Teams", "Email", "Meetings", "Top-up", "Unconfirmed"], 2):
        ts.cell(row, 1, label)
    ts["D7"] = cached_total

    sessions = wb.create_sheet("Teams Sessions")
    sessions.append(["Date", "Chat", "Start", "End", "Messages", "Mine", "Elapsed", "Billed"])
    sessions.append([dt.date(2025, 2, 3), "Project", "09:00", "09:04", 2, 1, 4, 30])
    sessions.append([dt.date(2025, 2, 6), "Outside", "10:00", "10:01", 1, 0, 1, 0])

    meetings = wb.create_sheet("Meetings")
    meetings.append(["Date", "Meeting", "Group", "Status", "Teams actual (min)", "x", "x", "x", "x", "x", "x", "x", "Evidence"])
    meetings.append([dt.date(2025, 2, 3), "Planning", "Work", "Held (Teams record + conversation)", 20, None, None, None, None, None, None, None, "Chat"])
    meetings.append([dt.date(2025, 2, 3), "Review", "Work", "Held (conversation that day)", None, None, None, None, None, None, None, None, "Chat"])
    meetings.append([dt.date(2025, 2, 4), "Check-in", "Work", "Held (conversation that day)", None, None, None, None, None, None, None, None, "Chat"])
    tasks = wb.create_sheet("Tasks")
    tasks.append(["#", "Task", "Status", "Raised", "Est. low (h)", "Est. high (h)", "Est. likely (h)"])
    tasks.append([1, "Follow up", "Open", dt.date(2025, 2, 3), 1, 2, 1.5])
    if communications:
        comm = wb.create_sheet("Communications")
        comm.append(["Date", "x", "Type", "Category", "Sender", "Subject", "Text", "Involvement"])
        rows = [
            [dt.date(2025, 2, 3), None, "Email", "Staff", "Colleague", "Question", "", "Recipient"],
            [dt.date(2025, 2, 3), None, "Email", "Staff", "Me", "Reply", "", "Author (sent/draft)"],
            [dt.date(2025, 2, 3), None, "Email", "Related", "Partner", "Update", "", "Recipient"],
            [dt.date(2025, 2, 3), None, "Email", "Related", "Me", "[Draft] notes", "", "Author (sent/draft)"],
            [dt.date(2025, 2, 3), None, "Email", "Alert / system", "Robot", "Notice", "", "Recipient (automated)"],
            [dt.date(2025, 2, 3), None, "Teams", "Chat", "Project", "Me", "post", "Author"],
            [dt.date(2025, 2, 3), None, "Teams", "Chat", "Project", "Other", "reply", "Participant"],
            [dt.date(2025, 2, 6), None, "Email", "Staff", "Me", "Outside", "", "Author (sent/draft)"],
        ]
        for row in rows:
            comm.append(row)
    return wb


class ReportDataTests(unittest.TestCase):
    def test_collect_filters_dates_and_classifies_evidence(self):
        data = build_report.collect(workbook(), {})
        days = {row["d"]: row for row in data["days"]}
        self.assertEqual(days["2025-02-03"]["sessions"], 1)
        self.assertEqual(days["2025-02-03"]["emails"], 2)  # sent mail and draft
        self.assertEqual(days["2025-02-03"]["staff"], 2)
        self.assertEqual(days["2025-02-03"]["related"], 2)
        self.assertEqual(days["2025-02-03"]["alerts"], 1)
        self.assertEqual(days["2025-02-03"]["tmsg"], 2)
        self.assertEqual(days["2025-02-03"]["tmine"], 1)
        self.assertEqual(days["2025-02-04"]["sessions"], 0)
        self.assertEqual(days["2025-02-05"]["emails"], 0)
        self.assertEqual(len(data["meetings"]), 3)
        self.assertEqual(data["tasks"][0]["task"], "Follow up")

    def test_saved_workbook_dates_are_collected_without_time(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "dates.xlsx"
            workbook().save(path)
            from openpyxl import load_workbook

            loaded = load_workbook(path, data_only=True)
            self.assertIsInstance(loaded["Daily Time"]["A2"].value, dt.datetime)
            data = build_report.collect(loaded, {})

        self.assertEqual(data["days"][0]["d"], "2025-02-03")
        self.assertEqual(data["meetings"][0]["d"], "2025-02-03")
        self.assertEqual(data["tasks"][0]["raised"], "2025-02-03")

    def test_report_script_counts_qualifying_meeting_days_including_zero_topup(self):
        data = build_report.collect(workbook(), {})
        day_rows = data["days"]
        self.assertEqual([row["meetL"] for row in day_rows], [20, 0, 0])
        self.assertEqual([row["topL"] for row in day_rows], [40, 0, 0])
        self.assertEqual([row["meetB"] for row in day_rows], [25, 0, 0])
        self.assertEqual([row["topB"] for row in day_rows], [35, 0, 0])
        # Qualification counts include meeting days that need no top-up.
        self.assertEqual([row.get("daysL") for row in day_rows], [2, 1, 0])
        self.assertEqual([row.get("daysB") for row in day_rows], [1, 1, 0])
        self.assertEqual(sum(row["daysL"] > 0 for row in day_rows), 2)
        self.assertEqual(sum(row["daysB"] > 0 for row in day_rows), 2)
        self.assertIn('var meetingDays = sel.filter(function (x) { return x.daysL > 0; }).length, topDays = sel.filter(function (x) { return x.topL > 0; }).length, bestDays = sel.filter(function (x) { return x.daysB > 0; }).length;', build_report.SCRIPT)
        self.assertIn('[meetingDays, "Days with an actual meeting (day minimum applies)"]', build_report.SCRIPT)
        self.assertIn('row(D.labels.topup, topDays, topL)', build_report.SCRIPT)

    def test_missing_optional_communications_tab_is_allowed(self):
        data = build_report.collect(workbook(communications=False), {})
        self.assertTrue(all(row["emails"] == 0 for row in data["days"]))

    def test_missing_required_tab_is_refused(self):
        wb = workbook()
        del wb["Tasks"]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "missing.xlsx"
            wb.save(path)
            with self.assertRaisesRegex(SystemExit, "no 'Tasks' tab"):
                build_report.build({}, str(path), "", folder)

    def test_unrecognised_daily_layout_is_refused(self):
        wb = workbook()
        wb["Daily Time"]["K1"] = "unexpected helper"
        with self.assertRaisesRegex(SystemExit, "layout not recognised"):
            build_report.collect(wb, {})

    def test_uncached_total_is_refused_before_report_generation(self):
        wb = workbook(cached_total=None)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "uncached.xlsx"
            wb.save(path)
            with self.assertRaisesRegex(SystemExit, "no cached values"):
                build_report.build({}, str(path), "", folder)


if __name__ == "__main__":
    unittest.main()
