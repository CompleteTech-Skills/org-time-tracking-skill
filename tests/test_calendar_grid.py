"""Structural coverage for the generated Calendar View grid.

openpyxl does not calculate formulas. These tests inspect the formulas saved in
the workbook and independently derive the calendar dates and expected ranges.
"""
from __future__ import annotations

import calendar
import json
import subprocess
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]


class CalendarGridTests(unittest.TestCase):
    def test_calendar_grid_layout_formulas_and_heat_scale(self) -> None:
        start, end = date(2023, 12, 29), date(2024, 3, 2)
        activity_days = (date(2023, 12, 31), date(2024, 2, 29), date(2024, 3, 1))
        with tempfile.TemporaryDirectory() as temporary:
            work = Path(temporary)
            (work / "tree").mkdir()
            meetings = [
                {
                    "title": f"Synthetic activity {day.isoformat()}",
                    "group": "work",
                    "start": "09:00",
                    "end": "09:30",
                    "dates": [day.isoformat()],
                    "actual_min": 17 + index,
                    "evidence": "Synthetic fixture",
                }
                for index, day in enumerate(activity_days)
            ]
            (work / "meetings.json").write_text(json.dumps(meetings), encoding="utf-8")
            config = {
                "org": {"name": "Synthetic"},
                "tree_root": "tree",
                "output_xlsx": "calendar.xlsx",
                "period": {"start": start.isoformat(), "end": end.isoformat()},
                "meetings_file": "meetings.json",
                "billing": {"meeting_basis": "Logged", "include_unconfirmed": "No"},
                "meetings": {"held_rule": "none"},
                "style": {
                    "minute_unit": "ticks",
                    "calendar_color_scale": {"mid_min": 23, "max_min": 91},
                },
                "branding": {"preset": "neutral"},
            }
            (work / "config.json").write_text(json.dumps(config), encoding="utf-8")
            subprocess.run(
                [sys.executable, str(ROOT / "scripts" / "make_workbook.py"), "--config", "config.json"],
                cwd=work,
                check=True,
                capture_output=True,
                text=True,
            )

            wb = load_workbook(work / "calendar.xlsx", data_only=False)
            calendar_ws, daily_ws = wb["Calendar View"], wb["Daily Time"]
            daily_rows = {
                cell.value.date(): cell.row
                for cell in daily_ws["A"]
                if isinstance(cell.value, datetime)
            }
            self.assertEqual(
                list(daily_rows),
                [start + timedelta(days=offset) for offset in range((end - start).days + 1)],
            )

            # Find blocks by the month-title cells in column B; don't assume a
            # fixed number of weeks per month.
            blocks = {
                (cell.value.year, cell.value.month): cell.row
                for cell in calendar_ws["B"]
                if isinstance(cell.value, datetime) and cell.value.day == 1
            }
            expected_months = []
            month_cursor = date(start.year, start.month, 1)
            while month_cursor <= date(end.year, end.month, 1):
                expected_months.append((month_cursor.year, month_cursor.month))
                month_cursor = date(
                    month_cursor.year + (month_cursor.month == 12),
                    month_cursor.month % 12 + 1,
                    1,
                )
            self.assertEqual(list(blocks), expected_months)
            self.assertEqual(len(calendar.Calendar(firstweekday=6).monthdatescalendar(2024, 3)), 6)

            seen_dates: list[date] = []
            for year, month in blocks:
                title_row = blocks[(year, month)]
                header_row = title_row + 1
                self.assertEqual(
                    [calendar_ws.cell(header_row, c).value for c in range(2, 10)],
                    ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Week"],
                )
                weeks = calendar.Calendar(firstweekday=6).monthdatescalendar(year, month)
                value_cells: list[str] = []
                for week_index, week in enumerate(weeks):
                    date_row = header_row + 1 + week_index * 2
                    value_row = date_row + 1
                    for weekday_index, expected_day in enumerate(week):
                        col = weekday_index + 2
                        day_cell = calendar_ws.cell(date_row, col)
                        minute_cell = calendar_ws.cell(value_row, col)
                        if expected_day.month != month:
                            self.assertIsNone(day_cell.value)
                            self.assertIsNone(minute_cell.value)
                            continue
                        self.assertIsInstance(day_cell.value, datetime)
                        self.assertEqual(day_cell.value.date(), expected_day)
                        if start <= expected_day <= end:
                            seen_dates.append(expected_day)
                            self.assertIn(expected_day, daily_rows)
                        self.assertEqual(
                            minute_cell.value,
                            f"=IFERROR(INDEX('Daily Time'!$H$2:$H${len(daily_rows)+1},MATCH({get_column_letter(col)}{date_row},'Daily Time'!$A$2:$A${len(daily_rows)+1},0)),0)",
                        )
                        self.assertEqual(minute_cell.number_format, '0" ticks";-0;;@')
                        value_cells.append(minute_cell.coordinate)
                    week_total = calendar_ws.cell(value_row, 9).value
                    self.assertEqual(week_total, f"=SUM(B{value_row}:H{value_row})")
                month_total_row = header_row + 1 + len(weeks) * 2
                self.assertEqual(calendar_ws.cell(month_total_row, 8).value, "Month total")
                self.assertEqual(
                    calendar_ws.cell(month_total_row, 9).value,
                    "=SUM(" + ",".join(value_cells) + ")",
                )
                self.assertEqual(calendar_ws.cell(month_total_row, 9).number_format, '0" ticks"')
                self.assertEqual(
                    calendar_ws.cell(month_total_row + 1, 9).value,
                    f"=I{month_total_row}/60",
                )
                self.assertEqual(
                    calendar_ws.cell(month_total_row + 1, 9).number_format,
                    '0.0" h"',
                )

            self.assertEqual(seen_dates, [start + timedelta(days=i) for i in range((end - start).days + 1)])
            self.assertEqual(seen_dates.count(date(2024, 2, 29)), 1)
            self.assertEqual([daily_rows[d] for d in activity_days], sorted(daily_rows[d] for d in activity_days))

            rules = list(calendar_ws.conditional_formatting)
            self.assertEqual(len(rules), len(blocks))
            expected_ranges = {
                f"{get_column_letter(2)}{blocks[(year, month)] + 3 + step * 2}:"
                f"{get_column_letter(8)}{blocks[(year, month)] + 3 + step * 2}"
                for year, month in blocks
                for step in range(len(calendar.Calendar(firstweekday=6).monthdatescalendar(year, month)))
            }
            actual_ranges = {
                area
                for sqref in rules
                for area in str(sqref.sqref).split()
            }
            self.assertEqual(actual_ranges, expected_ranges)
            for conditional_format in rules:
                rule = calendar_ws.conditional_formatting[conditional_format][0]
                scale = rule.colorScale
                self.assertEqual([cfvo.val for cfvo in scale.cfvo], [0, 23, 91])
                self.assertTrue(
                    all(
                        area.startswith("B") and ":H" in area
                        for area in str(conditional_format.sqref).split()
                    )
                )
            wb.close()


if __name__ == "__main__":
    unittest.main()
