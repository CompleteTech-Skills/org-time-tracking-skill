#!/usr/bin/env python3
"""Unit tests for Communications and Teams Sessions generation in make_workbook.py."""

from __future__ import annotations

import datetime as dt
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
MAKE_WORKBOOK = ROOT / "scripts" / "make_workbook.py"
TZ = "America/New_York"
CUSTOM_GAP_MIN = 12
CUSTOM_ALERT_SENDER = "system-bot@synthetic.example"
CUSTOM_MARKERS = ["Alex Rivera", "alex.r@synthetic.example"]
CUSTOM_DRAFT_PREFIX = "DRAFT:"
CUSTOM_CAL_PREFIXES = ["Cal:", "Invite:"]
CUSTOM_TEAMS_NAMES = ["Alex", "A. Rivera"]


def write_day_file(tree_root: Path, category: str, day: str, sections: list[tuple[str, list[str]]]) -> None:
    """Write a synthetic day file in the documented Markdown format used by build_tree.py."""
    month, dom = day[:7], day[8:]
    target = tree_root / category / month / f"{dom}.md"
    target.parent.mkdir(parents=True, exist_ok=True)
    tz_note = f" (times {TZ})" if category == "teams" else ""
    parts = [f"# {category} - {day}{tz_note}\n"]
    for heading, lines in sections:
        parts.append(f"## {heading}\n" + "\n".join(lines) + "\n")
    target.write_text("\n".join(parts) + "\n", encoding="utf-8")


def read_communications_rows(ws) -> list[tuple]:
    rows = []
    for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
        if row[0] is None or isinstance(row[0], str):
            break
        rows.append(row)
    return rows


def read_session_rows(ws) -> list[tuple]:
    rows = []
    for row in ws.iter_rows(min_row=2, max_col=6, values_only=True):
        if row[0] is None or row[0] == "Total":
            break
        rows.append(row)
    return rows


class TestWorkbookCommunications(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.tree = self.tmp / "tree"
        self.out_xlsx = self.tmp / "out.xlsx"
        self.cfg_path = self.tmp / "config.json"

        # Immediately outside inclusive start boundary (2026-06-30): must be excluded.
        write_day_file(self.tree, "staff", "2026-06-29", [("mail", ["- **Alex Rivera**: Before period staff mail"])])
        write_day_file(self.tree, "related", "2026-06-29", [("mail", ["- **Vendor One**: Before period related mail"])])
        write_day_file(self.tree, "alerts", "2026-06-29", [("CPU Alert", ["- **-**: Before period alert"])])
        write_day_file(self.tree, "teams", "2026-06-29", [("Alpha Chat", ["- 23:55 **Alex**: Before period chat"])])

        # Inclusive start boundary (2026-06-30).
        write_day_file(
            self.tree,
            "staff",
            "2026-06-30",
            [
                (
                    "mail",
                    [
                        "- **Alex Rivera**: Weekly status update",
                        "- **alex.r@synthetic.example**: Cal: Architecture review",
                        "- **DRAFT: Alex**: Follow-up checklist",
                        "- **DRAFT: Temp**: Invite: Sprint planning",
                        "- **Sam Lee**: Meeting notes from client",
                        "- **[Draft] Other**: Default draft prefix should not match",
                    ],
                )
            ],
        )
        write_day_file(
            self.tree,
            "teams",
            "2026-06-30",
            [
                (
                    "Alpha Chat",
                    [
                        # Intentionally out of chronological order.
                        "- 09:30 **Alex**: Starting second session after 13m gap",
                        "- 09:05 **Sam**: Morning check-in",
                        "- 09:17 **A. Rivera**: Gap exactly at threshold stays in session 1",
                        "- 09:42 **Sam**: Gap exactly at threshold stays in session 2",
                    ],
                ),
                (
                    "Beta Chat",
                    [
                        # Out of order late-night messages to verify day split against 2026-07-01.
                        "- 23:55 **Alex**: Wrapping up tonight",
                        "- 23:50 **Jordan**: Quick question before midnight",
                    ],
                ),
            ],
        )

        # Adjacent day inside period (2026-07-01).
        write_day_file(
            self.tree,
            "related",
            "2026-07-01",
            [
                (
                    "mail",
                    [
                        "- **Partner Corp**: Incoming quote request",
                        "- **Alex Rivera**: Meeting summary not a calendar prefix",
                        "- **DRAFT: Vendor**: Cal: Renewal check-in",
                    ],
                )
            ],
        )
        write_day_file(
            self.tree,
            "alerts",
            "2026-07-01",
            [
                ("Disk Alert", ["- **monitor@synthetic.example**: Volume usage at 92%"]),
                ("Backup Alert", ["- **-**: Nightly backup failed"]),
            ],
        )
        write_day_file(
            self.tree,
            "teams",
            "2026-07-01",
            [
                (
                    "Beta Chat",
                    [
                        # Out of order; 00:02 is only 7m after 2026-06-30 23:55 but starts a new day session.
                        "- 00:15 **Jordan**: Follow-up inside gap",
                        "- 00:02 **Alex**: Continuing on next day",
                        "- 00:14 **Sam**: Gap exactly at threshold",
                        "- 00:28 **Alex**: Gap of 13m starts a new session",
                    ],
                )
            ],
        )

        # Inclusive end boundary (2026-07-02), including a group chat with no operator post.
        write_day_file(
            self.tree,
            "staff",
            "2026-07-02",
            [("mail", ["- **Jordan Bell**: End boundary incoming mail"])],
        )
        write_day_file(
            self.tree,
            "teams",
            "2026-07-02",
            [
                (
                    "Silent Group",
                    [
                        "- 14:00 **Sam**: Internal update",
                        "- 14:05 **Jordan**: Noted, thanks",
                    ],
                )
            ],
        )

        # Immediately outside inclusive end boundary (2026-07-03): must be excluded.
        write_day_file(self.tree, "staff", "2026-07-03", [("mail", ["- **Alex Rivera**: After period staff mail"])])
        write_day_file(self.tree, "related", "2026-07-03", [("mail", ["- **Vendor Two**: After period related mail"])])
        write_day_file(self.tree, "alerts", "2026-07-03", [("CPU Alert", ["- **-**: After period alert"])])
        write_day_file(self.tree, "teams", "2026-07-03", [("Alpha Chat", ["- 08:00 **Alex**: After period chat"])])

        cfg = {
            "org": {"name": "Synthetic Org", "domain": "synthetic.example"},
            "tree_root": str(self.tree),
            "output_xlsx": str(self.out_xlsx),
            "period": {"start": "2026-06-30", "end": "2026-07-02", "timezone": TZ},
            "me": {
                "teams_names": CUSTOM_TEAMS_NAMES,
                "mail_markers": CUSTOM_MARKERS,
                "draft_prefix": CUSTOM_DRAFT_PREFIX,
                "calendar_subject_prefixes": CUSTOM_CAL_PREFIXES,
            },
            "alerts": {"sender_label": CUSTOM_ALERT_SENDER},
            "billing": {
                "min_lapse_min": 15,
                "increment_min": 15,
                "email_actual_min": 5,
                "session_gap_min": CUSTOM_GAP_MIN,
                "session_padding_min": 2,
                "meeting_day_min": 0,
                "meeting_basis": "Logged",
                "include_unconfirmed": "No",
            },
            "branding": {"preset": "neutral"},
        }
        self.cfg_path.write_text(json.dumps(cfg), encoding="utf-8")

        result = subprocess.run(
            [sys.executable, str(MAKE_WORKBOOK), "--config", str(self.cfg_path)],
            cwd=str(self.tmp),
            capture_output=True,
            text=True,
        )
        self.assertEqual(result.returncode, 0, msg=f"make_workbook.py failed:\n{result.stdout}\n{result.stderr}")
        self.wb = load_workbook(self.out_xlsx)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_communications_rows_and_boundaries(self) -> None:
        rows = read_communications_rows(self.wb["Communications"])
        d_jun30 = dt.datetime(2026, 6, 30)
        d_jul01 = dt.datetime(2026, 7, 1)
        d_jul02 = dt.datetime(2026, 7, 2)

        expected = [
            # 2026-06-30 staff mail (Time=None sorts before Teams)
            (d_jun30, None, "Email", "Staff", "Alex Rivera", "Weekly status update", None, "Author (sent/draft)"),
            (d_jun30, None, "Email", "Staff", "alex.r@synthetic.example", "Cal: Architecture review", None, "Organizer (calendar)"),
            (d_jun30, None, "Email", "Staff", "DRAFT: Alex", "Follow-up checklist", None, "Author (sent/draft)"),
            (d_jun30, None, "Email", "Staff", "DRAFT: Temp", "Invite: Sprint planning", None, "Organizer (calendar)"),
            (d_jun30, None, "Email", "Staff", "Sam Lee", "Meeting notes from client", None, "Recipient"),
            (d_jun30, None, "Email", "Staff", "[Draft] Other", "Default draft prefix should not match", None, "Recipient"),
            # 2026-06-30 Teams messages sorted chronologically
            (
                d_jun30,
                dt.time(9, 5),
                "Teams",
                "Chat",
                "Alpha Chat",
                "Sam",
                "Morning check-in",
                "Participant",
            ),
            (
                d_jun30,
                dt.time(9, 17),
                "Teams",
                "Chat",
                "Alpha Chat",
                "A. Rivera",
                "Gap exactly at threshold stays in session 1",
                "Author",
            ),
            (
                d_jun30,
                dt.time(9, 30),
                "Teams",
                "Chat",
                "Alpha Chat",
                "Alex",
                "Starting second session after 13m gap",
                "Author",
            ),
            (
                d_jun30,
                dt.time(9, 42),
                "Teams",
                "Chat",
                "Alpha Chat",
                "Sam",
                "Gap exactly at threshold stays in session 2",
                "Participant",
            ),
            (
                d_jun30,
                dt.time(23, 50),
                "Teams",
                "Chat",
                "Beta Chat",
                "Jordan",
                "Quick question before midnight",
                "Participant",
            ),
            (
                d_jun30,
                dt.time(23, 55),
                "Teams",
                "Chat",
                "Beta Chat",
                "Alex",
                "Wrapping up tonight",
                "Author",
            ),
            # 2026-07-01 related mail and alerts (Time=None sorts before Teams)
            (d_jul01, None, "Email", "Related", "Partner Corp", "Incoming quote request", None, "Recipient"),
            (
                d_jul01,
                None,
                "Email",
                "Related",
                "Alex Rivera",
                "Meeting summary not a calendar prefix",
                None,
                "Author (sent/draft)",
            ),
            (d_jul01, None, "Email", "Related", "DRAFT: Vendor", "Cal: Renewal check-in", None, "Organizer (calendar)"),
            (
                d_jul01,
                None,
                "Email",
                "Alert / system",
                "monitor@synthetic.example",
                "Disk Alert",
                "Volume usage at 92%",
                "Recipient (automated)",
            ),
            (
                d_jul01,
                None,
                "Email",
                "Alert / system",
                CUSTOM_ALERT_SENDER,
                "Backup Alert",
                "Nightly backup failed",
                "Recipient (automated)",
            ),
            # 2026-07-01 Teams messages sorted chronologically
            (
                d_jul01,
                dt.time(0, 2),
                "Teams",
                "Chat",
                "Beta Chat",
                "Alex",
                "Continuing on next day",
                "Author",
            ),
            (
                d_jul01,
                dt.time(0, 14),
                "Teams",
                "Chat",
                "Beta Chat",
                "Sam",
                "Gap exactly at threshold",
                "Participant",
            ),
            (
                d_jul01,
                dt.time(0, 15),
                "Teams",
                "Chat",
                "Beta Chat",
                "Jordan",
                "Follow-up inside gap",
                "Participant",
            ),
            (
                d_jul01,
                dt.time(0, 28),
                "Teams",
                "Chat",
                "Beta Chat",
                "Alex",
                "Gap of 13m starts a new session",
                "Author",
            ),
            # 2026-07-02 end boundary mail and group chat with no operator post
            (d_jul02, None, "Email", "Staff", "Jordan Bell", "End boundary incoming mail", None, "Recipient"),
            (d_jul02, dt.time(14, 0), "Teams", "Chat", "Silent Group", "Sam", "Internal update", "Participant"),
            (d_jul02, dt.time(14, 5), "Teams", "Chat", "Silent Group", "Jordan", "Noted, thanks", "Participant"),
        ]

        self.assertEqual(rows, expected)

    def test_out_of_period_files_are_excluded(self) -> None:
        comm_rows = read_communications_rows(self.wb["Communications"])
        dates = {row[0] for row in comm_rows}
        self.assertNotIn(dt.datetime(2026, 6, 29), dates)
        self.assertNotIn(dt.datetime(2026, 7, 3), dates)

        all_text = " ".join(str(cell) for row in comm_rows for cell in row if cell is not None)
        self.assertNotIn("Before period", all_text)
        self.assertNotIn("After period", all_text)

    def test_teams_sessions_gap_threshold_ordering_and_silent_group(self) -> None:
        ws = self.wb["Teams Sessions"]
        self.assertEqual(ws["K1"].value, CUSTOM_GAP_MIN)

        rows = read_session_rows(ws)
        expected = [
            (dt.datetime(2026, 6, 30), "Alpha Chat", dt.time(9, 5), dt.time(9, 17), 2, 1),
            (dt.datetime(2026, 6, 30), "Alpha Chat", dt.time(9, 30), dt.time(9, 42), 2, 1),
            (dt.datetime(2026, 6, 30), "Beta Chat", dt.time(23, 50), dt.time(23, 55), 2, 1),
            (dt.datetime(2026, 7, 1), "Beta Chat", dt.time(0, 2), dt.time(0, 15), 3, 1),
            (dt.datetime(2026, 7, 1), "Beta Chat", dt.time(0, 28), dt.time(0, 28), 1, 1),
        ]
        self.assertEqual(rows, expected)
        self.assertNotIn("Silent Group", {row[1] for row in rows})


if __name__ == "__main__":
    unittest.main()
