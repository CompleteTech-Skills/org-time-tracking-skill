"""Independent end-to-end tests for workbook evidence parsing, session grouping, and navigation hyperlinks.

Builds a synthetic tree in a temporary directory, runs scripts/make_workbook.py via CLI using config-relative
paths from an unrelated working directory, and inspects the resulting .xlsx structurally with openpyxl only.
Formulas are verified as expressions, never evaluated here.
"""
from __future__ import annotations

import datetime as dt
import json
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

ROOT = Path(__file__).resolve().parents[1]
MAKE_WORKBOOK = ROOT / "scripts" / "make_workbook.py"
INTERNAL_LOC_RE = re.compile(r"^'([^']+)'!([A-Z]+\d+)$")


def parse_internal_link(cell) -> tuple[str, int, int]:
    """Return (sheet_name, row, col) for an openpyxl cell's internal hyperlink location."""
    hl = cell.hyperlink
    if hl is None:
        raise AssertionError(f"Expected hyperlink on {cell.parent.title}!{cell.coordinate}, found none")
    location = hl.location or ""
    match = INTERNAL_LOC_RE.match(location)
    if not match:
        raise AssertionError(
            f"Unexpected hyperlink location on {cell.parent.title}!{cell.coordinate}: {location!r}"
        )
    sheet_name, ref = match.group(1), match.group(2)
    row, col = coordinate_to_tuple(ref)
    return sheet_name, row, col


def as_iso_date(value) -> str:
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    raise AssertionError(f"Expected date/datetime value, got {value!r}")


def as_hhmm(value) -> str:
    if isinstance(value, dt.time):
        return f"{value.hour:02d}:{value.minute:02d}"
    raise AssertionError(f"Expected time value, got {value!r}")


def excel_serial(d: dt.date) -> int:
    return (d - dt.date(1899, 12, 30)).days


class WorkbookEvidenceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp = tempfile.TemporaryDirectory()
        cls.tmp_root = Path(cls._tmp.name)
        cls.cfg_dir = cls.tmp_root / "project_cfg"
        cls.other_cwd = cls.tmp_root / "unrelated_cwd"
        cls.tree_dir = cls.cfg_dir / "tree"
        cls.out_dir = cls.cfg_dir / "out"
        cls.other_cwd.mkdir(parents=True)
        cls.out_dir.mkdir(parents=True)

        # Teams messages: deliberately out of order within 2026-07-31 to verify sorting.
        # Gap threshold is configured to 20 min:
        #   Alpha Chat 2026-07-31: 09:00 -> 09:20 (exact 20m = same session),
        #                          09:20 -> 09:41 (21m > 20m = new session) -> 09:45,
        #                          23:50 (late night before midnight/month boundary).
        #   Beta Chat 2026-07-31:  14:00 & 14:10 with NO operator ("Pat") post -> excluded from Teams Sessions.
        #   Alpha Chat 2026-08-01: 00:05 & 00:12 (15m after 23:50, across midnight & month boundary).
        #   Beta Chat 2026-08-02:  10:00 operator post.
        cls._write_md(
            "teams/2026-07/31.md",
            "\n".join(
                [
                    "# teams - 2026-07-31 (times America/New_York)",
                    "",
                    "## Alpha Chat",
                    "- 09:20 **Pat**: Alpha at exact gap",
                    "- 09:00 **Riley**: Alpha morning start",
                    "- 09:45 **Pat**: Alpha second session reply",
                    "- 09:41 **Riley**: Alpha just over gap",
                    "- 23:50 **Pat**: Alpha late night July",
                    "",
                    "## Beta Chat",
                    "- 14:10 **Riley**: Beta no operator two",
                    "- 14:00 **Sam**: Beta no operator one",
                    "",
                ]
            ),
        )
        cls._write_md(
            "teams/2026-08/01.md",
            "\n".join(
                [
                    "# teams - 2026-08-01 (times America/New_York)",
                    "",
                    "## Alpha Chat",
                    "- 00:12 **Pat**: Alpha August reply",
                    "- 00:05 **Riley**: Alpha early morning August",
                    "",
                ]
            ),
        )
        cls._write_md(
            "teams/2026-08/02.md",
            "\n".join(
                [
                    "# teams - 2026-08-02 (times America/New_York)",
                    "",
                    "## Beta Chat",
                    "- 10:00 **Pat**: Beta August follow-up",
                    "",
                ]
            ),
        )

        # Authored, draft, calendar-organizer, and received mail across staff and related.
        cls._write_md(
            "staff/2026-07/31.md",
            "\n".join(
                [
                    "# staff - 2026-07-31",
                    "",
                    "## mail",
                    "- **Riley Chen**: Status update received",
                    "- **Pat Example**: Monthly close summary",
                    "- **[Draft] Pat Draft**: Draft follow-up notes",
                    "- **[Draft] Someone Else**: Draft without mail marker",
                    "- **Pat Example**: Meeting: August kickoff",
                    "",
                ]
            ),
        )
        cls._write_md(
            "related/2026-08/01.md",
            "\n".join(
                [
                    "# related - 2026-08-01",
                    "",
                    "## mail",
                    "- **Vendor Support**: Renewal notice received",
                    "- **Pat Example**: Vendor reply sent",
                    "",
                ]
            ),
        )

        # Alerts across two alert types and two months (July and August).
        cls._write_md(
            "alerts/2026-07/31.md",
            "\n".join(
                [
                    "# alerts - 2026-07-31",
                    "",
                    "## CPU alert",
                    "- **-**: CPU reached 95%",
                    "- **monitor@northwind.example**: CPU reached 92%",
                    "",
                    "## Disk alert",
                    "- **-**: Disk at 88%",
                    "",
                ]
            ),
        )
        cls._write_md(
            "alerts/2026-08/01.md",
            "\n".join(
                [
                    "# alerts - 2026-08-01",
                    "",
                    "## CPU alert",
                    "- **-**: CPU spike after midnight",
                    "",
                ]
            ),
        )

        meetings = [
            {"title": "July close check-in", "group": "work", "start": "11:00", "end": "11:30", "dates": ["2026-07-31"]},
            {
                "title": "August kickoff",
                "group": "work",
                "start": "13:00",
                "end": "13:30",
                "dates": ["2026-08-01"],
                "actual_min": 25,
                "evidence": "Teams: ended after 25m",
            },
        ]
        tasks = [
            {
                "task": "Review monthly rollover logs",
                "source": "Teams",
                "requested_by": "Riley",
                "raised": "2026-07-31",
                "status": "Open",
                "low_h": 2,
                "high_h": 4,
                "basis": "rollover check",
                "evidence": "Requested",
            },
            {
                "task": "Tune CPU alert thresholds",
                "source": "Email alerts",
                "requested_by": "-",
                "raised": "2026-08-01",
                "status": "Suggested, not requested",
                "low_h": 1,
                "high_h": 3,
                "basis": "repeated alerts",
                "evidence": "Suggested",
            },
        ]
        (cls.cfg_dir / "meetings.json").write_text(json.dumps(meetings), encoding="utf-8")
        (cls.cfg_dir / "tasks.json").write_text(json.dumps(tasks), encoding="utf-8")

        cfg = {
            "org": {"name": "Northwind Trading Co.", "domain": "northwind.example"},
            "tree_root": "./tree",
            "output_xlsx": "./out/evidence.xlsx",
            "period": {"start": "2026-07-31", "end": "2026-08-02", "timezone": "America/New_York"},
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
                "meeting_day_min": 0,
                "meeting_basis": "Logged",
                "include_unconfirmed": "No",
            },
            "meetings": {
                "work_group_label": "Northwind work",
                "unconfirmed_group_label": "Unconfirmed (personal?)",
                "held_rule": "teams_conversation_same_day",
            },
            "meetings_file": "meetings.json",
            "tasks_file": "tasks.json",
            "branding": {"preset": "neutral"},
            "style": {"font": "", "calendar_color_scale": {"mid_min": 60, "max_min": 240}, "minute_unit": "m", "theme": "auto"},
        }
        cls.cfg_path = cls.cfg_dir / "config.json"
        cls.cfg_path.write_text(json.dumps(cfg), encoding="utf-8")

        # Run the real CLI from an unrelated working directory using config-relative paths.
        result = subprocess.run(
            [sys.executable, str(MAKE_WORKBOOK), "--config", str(cls.cfg_path)],
            cwd=cls.other_cwd,
            capture_output=True,
            text=True,
        )
        if result.returncode != 0:
            raise RuntimeError(f"make_workbook.py failed ({result.returncode}):\n{result.stdout}\n{result.stderr}")
        cls.cli_stdout = result.stdout
        cls.xlsx_path = cls.out_dir / "evidence.xlsx"
        if not cls.xlsx_path.exists():
            raise RuntimeError(f"Expected workbook not created at {cls.xlsx_path}")
        cls.wb = load_workbook(cls.xlsx_path, data_only=False)

    @classmethod
    def _write_md(cls, rel_path: str, content: str) -> None:
        target = cls.tree_dir / rel_path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(content, encoding="utf-8")

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp.cleanup()

    def test_cli_ran_with_relative_paths_and_expected_counts(self) -> None:
        self.assertIn("5 Teams sessions", self.cli_stdout)
        self.assertIn("2 meeting rows", self.cli_stdout)
        self.assertIn("2 tasks", self.cli_stdout)
        # 5 staff + 2 related + 4 alerts + 10 teams = 21 evidence rows
        self.assertIn("21 evidence rows", self.cli_stdout)

    def test_teams_messages_ordering_and_session_links(self) -> None:
        wtm = self.wb["Teams Messages"]
        ws = self.wb["Teams Sessions"]

        rows = []
        for r in range(2, 12):
            rows.append(
                (
                    as_iso_date(wtm.cell(row=r, column=1).value),
                    as_hhmm(wtm.cell(row=r, column=2).value),
                    wtm.cell(row=r, column=3).value,
                    wtm.cell(row=r, column=4).value,
                    wtm.cell(row=r, column=5).value,
                    wtm.cell(row=r, column=6),
                )
            )

        # Ordered by (date, chat, time) despite out-of-order input lines.
        expected_order = [
            ("2026-07-31", "09:00", "Alpha Chat", "Riley", "Alpha morning start"),
            ("2026-07-31", "09:20", "Alpha Chat", "Pat", "Alpha at exact gap"),
            ("2026-07-31", "09:41", "Alpha Chat", "Riley", "Alpha just over gap"),
            ("2026-07-31", "09:45", "Alpha Chat", "Pat", "Alpha second session reply"),
            ("2026-07-31", "23:50", "Alpha Chat", "Pat", "Alpha late night July"),
            ("2026-07-31", "14:00", "Beta Chat", "Sam", "Beta no operator one"),
            ("2026-07-31", "14:10", "Beta Chat", "Riley", "Beta no operator two"),
            ("2026-08-01", "00:05", "Alpha Chat", "Riley", "Alpha early morning August"),
            ("2026-08-01", "00:12", "Alpha Chat", "Pat", "Alpha August reply"),
            ("2026-08-02", "10:00", "Beta Chat", "Pat", "Beta August follow-up"),
        ]
        self.assertEqual([item[:5] for item in rows], expected_order)

        # Session-less Beta Chat rows on 2026-07-31 must have no session reference or hyperlink.
        for msg_date, msg_time, chat, _who, _txt, ref_cell in rows:
            if (msg_date, chat) == ("2026-07-31", "Beta Chat"):
                self.assertIsNone(ref_cell.value, f"Unexpected session label on {msg_date} {msg_time} {chat}")
                self.assertIsNone(ref_cell.hyperlink, f"Unexpected hyperlink on {msg_date} {msg_time} {chat}")
            else:
                sheet_name, target_row, target_col = parse_internal_link(ref_cell)
                self.assertEqual(sheet_name, "Teams Sessions")
                self.assertEqual(target_col, 1)
                self.assertEqual(as_iso_date(ws.cell(row=target_row, column=1).value), msg_date)
                self.assertEqual(ws.cell(row=target_row, column=2).value, chat)
                start_t = as_hhmm(ws.cell(row=target_row, column=3).value)
                end_t = as_hhmm(ws.cell(row=target_row, column=4).value)
                self.assertTrue(start_t <= msg_time <= end_t, f"{msg_time} outside {start_t}..{end_t}")

    def test_teams_sessions_membership_counts_and_boundaries(self) -> None:
        ws = self.wb["Teams Sessions"]
        wtm = self.wb["Teams Messages"]
        self.assertEqual(ws["K1"].value, 20)

        sessions = []
        for r in range(2, 7):
            sessions.append(
                (
                    as_iso_date(ws.cell(row=r, column=1).value),
                    ws.cell(row=r, column=2).value,
                    as_hhmm(ws.cell(row=r, column=3).value),
                    as_hhmm(ws.cell(row=r, column=4).value),
                    ws.cell(row=r, column=5).value,
                    ws.cell(row=r, column=6).value,
                    ws.cell(row=r, column=9),
                )
            )
        # Ensure no extra 6th session exists.
        self.assertIsNone(ws.cell(row=7, column=1).value)

        expected_sessions = [
            ("2026-07-31", "Alpha Chat", "09:00", "09:20", 2, 1),  # exact gap (20m) stays together
            ("2026-07-31", "Alpha Chat", "09:41", "09:45", 2, 1),  # 21m > 20m splits session
            ("2026-07-31", "Alpha Chat", "23:50", "23:50", 1, 1),  # before midnight/month boundary
            ("2026-08-01", "Alpha Chat", "00:05", "00:12", 2, 1),  # after midnight/month boundary (separate session)
            ("2026-08-02", "Beta Chat", "10:00", "10:00", 1, 1),   # second chat with operator post
        ]
        self.assertEqual([s[:6] for s in sessions], expected_sessions)

        # Follow each session's "View messages" link back to its first message row.
        for s_date, s_chat, s_start, _s_end, _cnt, _mine, link_cell in sessions:
            sheet_name, target_row, target_col = parse_internal_link(link_cell)
            self.assertEqual(sheet_name, "Teams Messages")
            self.assertEqual(target_col, 1)
            self.assertEqual(as_iso_date(wtm.cell(row=target_row, column=1).value), s_date)
            self.assertEqual(as_hhmm(wtm.cell(row=target_row, column=2).value), s_start)
            self.assertEqual(wtm.cell(row=target_row, column=3).value, s_chat)

    def test_communications_ordering_and_draft_classification(self) -> None:
        wc = self.wb["Communications"]
        comms_rows = []
        for r in range(2, wc.max_row + 1):
            val = wc.cell(row=r, column=1).value
            if not isinstance(val, dt.datetime):
                continue
            comms_rows.append(
                (
                    as_iso_date(val),
                    as_hhmm(wc.cell(row=r, column=2).value) if wc.cell(row=r, column=2).value is not None else "",
                    wc.cell(row=r, column=3).value,
                    wc.cell(row=r, column=4).value,
                    wc.cell(row=r, column=5).value,
                    wc.cell(row=r, column=6).value,
                    wc.cell(row=r, column=7).value,
                    wc.cell(row=r, column=8).value,
                )
            )
        self.assertEqual(len(comms_rows), 21)

        # Verify sorting key: (date, time or 00:00, channel).
        sort_keys = [(r[0], r[1] or "00:00", r[2]) for r in comms_rows]
        self.assertEqual(sort_keys, sorted(sort_keys))

        # Check mail & draft classification.
        mail_by_subject = {r[5]: (r[3], r[4], r[7]) for r in comms_rows if r[2] == "Email" and r[3] in ("Staff", "Related")}
        self.assertEqual(mail_by_subject["Status update received"], ("Staff", "Riley Chen", "Recipient"))
        self.assertEqual(mail_by_subject["Monthly close summary"], ("Staff", "Pat Example", "Author (sent/draft)"))
        self.assertEqual(mail_by_subject["Draft follow-up notes"], ("Staff", "[Draft] Pat Draft", "Author (sent/draft)"))
        self.assertEqual(
            mail_by_subject["Draft without mail marker"],
            ("Staff", "[Draft] Someone Else", "Author (sent/draft)"),
        )
        self.assertEqual(mail_by_subject["Meeting: August kickoff"], ("Staff", "Pat Example", "Organizer (calendar)"))
        self.assertEqual(mail_by_subject["Renewal notice received"], ("Related", "Vendor Support", "Recipient"))
        self.assertEqual(mail_by_subject["Vendor reply sent"], ("Related", "Pat Example", "Author (sent/draft)"))

        # Check fallback alert sender label.
        alert_rows = [r for r in comms_rows if r[3] == "Alert / system"]
        self.assertEqual(len(alert_rows), 4)
        senders = {r[4] for r in alert_rows}
        self.assertEqual(senders, {"noreply@northwind.example", "monitor@northwind.example"})

    def test_alert_rollup_grouping_and_month_columns(self) -> None:
        wa = self.wb["Alert Rollup"]
        headers = [wa.cell(row=1, column=c).value for c in range(1, 5)]
        self.assertEqual(headers, ["Alert type", "Jul 2026", "Aug 2026", "Total"])

        alert_types = [wa.cell(row=2, column=1).value, wa.cell(row=3, column=1).value]
        self.assertEqual(alert_types, ["CPU alert", "Disk alert"])
        self.assertEqual(wa.cell(row=4, column=1).value, "Total")

        jul_start = excel_serial(dt.date(2026, 7, 1))
        jul_end = excel_serial(dt.date(2026, 7, 31))
        aug_start = excel_serial(dt.date(2026, 8, 1))
        aug_end = excel_serial(dt.date(2026, 8, 31))

        for r in (2, 3):
            jul_formula = wa.cell(row=r, column=2).value
            aug_formula = wa.cell(row=r, column=3).value
            tot_formula = wa.cell(row=r, column=4).value
            self.assertIn('"Alert / system"', jul_formula)
            self.assertIn(f'">={jul_start}"', jul_formula)
            self.assertIn(f'"<={jul_end}"', jul_formula)
            self.assertIn(f'">={aug_start}"', aug_formula)
            self.assertIn(f'"<={aug_end}"', aug_formula)
            self.assertEqual(tot_formula, f"=SUM(B{r}:C{r})")

        self.assertEqual(wa.cell(row=4, column=2).value, "=SUM(B2:B3)")
        self.assertEqual(wa.cell(row=4, column=3).value, "=SUM(C2:C3)")
        self.assertEqual(wa.cell(row=4, column=4).value, "=SUM(D2:D3)")

    def test_tasks_requested_suggested_and_likely_hours_formula(self) -> None:
        wk = self.wb["Tasks"]
        self.assertEqual(wk["B2"].value, "Review monthly rollover logs")
        self.assertEqual(wk["K2"].value, "Requested")
        self.assertEqual((wk["G2"].value, wk["H2"].value), (2, 4))
        self.assertEqual(wk["I2"].value, "=AVERAGE(G2:H2)")

        self.assertEqual(wk["B3"].value, "Tune CPU alert thresholds")
        self.assertEqual(wk["K3"].value, "Suggested")
        self.assertEqual((wk["G3"].value, wk["H3"].value), (1, 3))
        self.assertEqual(wk["I3"].value, "=AVERAGE(G3:H3)")

        self.assertEqual(wk["B4"].value, "Total estimated effort (hours)")
        self.assertEqual(wk["G4"].value, "=SUM(G2:G3)")
        self.assertEqual(wk["H4"].value, "=SUM(H2:H3)")
        self.assertEqual(wk["I4"].value, "=SUM(I2:I3)")

    def test_hyperlinks_calendar_view_to_day_detail_to_evidence(self) -> None:
        wcv = self.wb["Calendar View"]
        wdd = self.wb["Day Detail"]
        wdt = self.wb["Daily Time"]

        # Map dates present in Calendar View (both July 2026 and August 2026) to their date & value cells.
        cal_cells: dict[str, tuple[object, object]] = {}
        for r in range(1, wcv.max_row + 1):
            for c in range(2, 9):
                val = wcv.cell(row=r, column=c).value
                if isinstance(val, dt.datetime) and val.date() >= dt.date(2026, 7, 1) and wcv.cell(row=r, column=c).number_format == "d":
                    cal_cells[val.date().isoformat()] = (wcv.cell(row=r, column=c), wcv.cell(row=r + 1, column=c))

        for expected_day in ("2026-07-31", "2026-08-01", "2026-08-02"):
            self.assertIn(expected_day, cal_cells, f"Missing {expected_day} on Calendar View")
            dcell, vcell = cal_cells[expected_day]
            for cell in (dcell, vcell):
                sheet_name, target_row, target_col = parse_internal_link(cell)
                self.assertEqual(sheet_name, "Day Detail")
                self.assertEqual(target_col, 1)
                self.assertEqual(as_iso_date(wdd.cell(row=target_row, column=1).value), expected_day)

        # Back link from Day Detail to Calendar View.
        back_sheet, back_row, back_col = parse_internal_link(wdd["M1"])
        self.assertEqual((back_sheet, back_row, back_col), ("Calendar View", 1, 2))

        # Daily Time links to the same Day Detail first row for each active day.
        for r in range(2, 5):
            day_iso = as_iso_date(wdt.cell(row=r, column=1).value)
            sheet_name, target_row, target_col = parse_internal_link(wdt.cell(row=r, column=1))
            self.assertEqual(sheet_name, "Day Detail")
            self.assertEqual(target_col, 1)
            self.assertEqual(as_iso_date(wdd.cell(row=target_row, column=1).value), day_iso)

        # Follow every Day Detail Source link to its underlying evidence row and confirm date + source text.
        seen_sheets: set[str] = set()
        teams_evidence_checked = 0
        for r in range(2, wdd.max_row + 1):
            row_date = wdd.cell(row=r, column=1).value
            if not isinstance(row_date, dt.datetime):
                continue
            day_iso = as_iso_date(row_date)
            kind = wdd.cell(row=r, column=3).value
            event_text = wdd.cell(row=r, column=4).value
            src_cell = wdd.cell(row=r, column=11)

            target_sheet_name, target_row, target_col = parse_internal_link(src_cell)
            self.assertIn(target_sheet_name, self.wb.sheetnames)
            self.assertEqual(target_col, 1)
            seen_sheets.add(target_sheet_name)

            target_ws = self.wb[target_sheet_name]
            self.assertEqual(as_iso_date(target_ws.cell(row=target_row, column=1).value), day_iso)

            if kind == "Teams chat":
                self.assertEqual(target_sheet_name, "Teams Messages")
                chat_name = target_ws.cell(row=target_row, column=3).value
                self.assertTrue(event_text.startswith(f"{chat_name} ("))
                # Follow Teams Messages session reference back to Teams Sessions.
                sess_sheet, sess_row, sess_col = parse_internal_link(target_ws.cell(row=target_row, column=6))
                self.assertEqual((sess_sheet, sess_col), ("Teams Sessions", 1))
                self.assertEqual(as_iso_date(self.wb[sess_sheet].cell(row=sess_row, column=1).value), day_iso)
                self.assertEqual(self.wb[sess_sheet].cell(row=sess_row, column=2).value, chat_name)
                teams_evidence_checked += 1
            elif kind == "Email written":
                self.assertEqual(target_sheet_name, "Communications")
                sender = target_ws.cell(row=target_row, column=5).value
                subject = target_ws.cell(row=target_row, column=6).value
                self.assertEqual(event_text, f"{sender}: {subject}")
            elif kind == "Meeting":
                self.assertEqual(target_sheet_name, "Meetings")
                title = target_ws.cell(row=target_row, column=3).value
                self.assertTrue(event_text.startswith(f"{title} ["))
            elif kind == "Meeting-day minimum":
                self.assertEqual(target_sheet_name, "Daily Time")

        self.assertEqual(teams_evidence_checked, 5)
        self.assertEqual(seen_sheets, {"Teams Messages", "Communications", "Meetings", "Daily Time"})


if __name__ == "__main__":
    unittest.main()
