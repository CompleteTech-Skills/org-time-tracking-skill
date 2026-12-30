#!/usr/bin/env python3
"""Offline tests for text round-tripping and policy integrity in build_report.py."""

from __future__ import annotations

import base64
import datetime as dt
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import unittest
from html.parser import HTMLParser
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
BUILD_REPORT = ROOT / "scripts" / "build_report.py"

ORG_NAME = """A&B "René & Co." <North> — Café's 東京 / Δέλτα"""

HELD_MEETING = {
    "date": dt.date(2026, 7, 1),
    "title": """Sync: "Q3" & <Budget> </script><!-- Café Søren 会議""",
    "status": "Held (conversation that day)",
    "card": 35,
    "evidence": """Teams note from Élodie: 'check A&B <x>' — Совещание""",
}

SKIPPED_MEETING = {
    "date": dt.date(2026, 7, 2),
    "title": """Review: Müller's "Plan" & <Draft> 日本語""",
    "status": "Not held (no conversation that day)",
    "card": 0,
    "evidence": """No call; Ångström's note & <ref>""",
}

TASKS = [
    {
        "num": 1,
        "task": """Fix "quote" & <tag> </script><!-- for José & 東京""",
        "status": "Open",
        "raised": dt.date(2026, 7, 1),
        "low": 1,
        "high": 3,
        "likely": 2.0,
    },
    {
        "num": 2,
        "task": """Document Café's API: 'a < b & c > d' — Кириллица""",
        "status": "Suggested, not requested",
        "raised": dt.date(2026, 7, 2),
        "low": 0.5,
        "high": 1.5,
        "likely": 1.0,
    },
]

TOTAL_LOGGED_MINUTES = 195  # 3:15 h:mm


def normalize_ws(text: str) -> str:
    return " ".join(text.split())


class _ReportParser(HTMLParser):
    """Collect text and metadata needed to inspect the generated HTML report."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.csp_values: list[str] = []
        self.scripts: list[tuple[dict[str, str | None], str]] = []
        self._in_script = False
        self._script_attrs: dict[str, str | None] = {}
        self._script_parts: list[str] = []

        self._capture_tag: str | None = None
        self._captured: dict[str, list[str]] = {"title": [], "h1": [], "noscript": []}
        self._tag_parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag = tag.lower()
        attr_map = {k.lower(): v for k, v in attrs}
        if tag == "meta" and (attr_map.get("http-equiv") or "").lower() == "content-security-policy":
            if attr_map.get("content") is not None:
                self.csp_values.append(attr_map["content"] or "")
        elif tag == "script":
            self._in_script = True
            self._script_attrs = attr_map
            self._script_parts = []
        elif tag in self._captured and self._capture_tag is None:
            self._capture_tag = tag
            self._tag_parts = []

    def handle_data(self, data: str) -> None:
        if self._in_script:
            self._script_parts.append(data)
        elif self._capture_tag is not None:
            self._tag_parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "script" and self._in_script:
            self.scripts.append((self._script_attrs, "".join(self._script_parts)))
            self._in_script = False
            self._script_attrs = {}
            self._script_parts = []
        elif tag == self._capture_tag:
            self._captured[tag].append("".join(self._tag_parts))
            self._capture_tag = None
            self._tag_parts = []

    @property
    def titles(self) -> list[str]:
        return [normalize_ws(t) for t in self._captured["title"]]

    @property
    def headings(self) -> list[str]:
        return [normalize_ws(h) for h in self._captured["h1"]]

    @property
    def noscripts(self) -> list[str]:
        return [normalize_ws(n) for n in self._captured["noscript"]]


def _build_synthetic_workbook(path: Path) -> None:
    """Write a minimal workbook with representative numeric values in place of formula caches."""
    wb = Workbook()

    summary = wb.active
    summary.title = "Summary"
    summary.append(["Metric", "Value"])
    summary.append(["Organization", ORG_NAME])

    ts = wb.create_sheet("Time Spent")
    ts["A1"] = "Line item"
    ts["D1"] = "Minutes"
    ts["A2"] = "Teams sessions"
    ts["A3"] = "Email & drafting"
    ts["A4"] = "Held meetings"
    ts["A5"] = "Meeting day minimum top-up"
    ts["A6"] = "Unconfirmed"
    ts["D7"] = TOTAL_LOGGED_MINUTES

    daily = wb.create_sheet("Daily Time")
    headers = [f"col{i}" for i in range(1, 17)]
    headers[0] = "Date"
    headers[10] = "helper: meeting min (logged)"
    daily.append(headers)
    # DAILY column indices (0-based): teams=2, email=3, unc=6, meetL=10, topL=12, meetB=13, topB=15
    row1 = [dt.date(2026, 7, 1)] + [0] * 15
    row1[2] = 30
    row1[3] = 15
    row1[6] = 0
    row1[10] = 35
    row1[12] = 115
    row1[13] = 35
    row1[15] = 115
    daily.append(row1)
    row2 = [dt.date(2026, 7, 2)] + [0] * 15
    row2[3] = 15
    row2[13] = 30
    daily.append(row2)

    sessions = wb.create_sheet("Teams Sessions")
    sessions.append(["Date", "Session"])
    sessions.append([dt.date(2026, 7, 1), HELD_MEETING["title"]])

    comms = wb.create_sheet("Communications")
    comms.append(["Date", "Time", "Channel", "Category", "Sender", "Subject", "Ref", "Direction"])
    comms.append([dt.date(2026, 7, 1), "09:00", "Teams", "Staff", "Élodie", "Quick check", "", "Author"])
    comms.append([dt.date(2026, 7, 1), "10:00", "Email", "Staff", "René", "Re: A&B", "", "Author"])

    meetings = wb.create_sheet("Meetings")
    meetings.append(["Date", "Meeting", "Status", "Teams actual (min)", "Evidence"])
    for m in (HELD_MEETING, SKIPPED_MEETING):
        meetings.append([m["date"], m["title"], m["status"], m["card"], m["evidence"]])

    tasks = wb.create_sheet("Tasks")
    tasks.append(["#", "Task", "Status", "Raised", "Est. low (h)", "Est. high (h)", "Est. likely (h)"])
    for t in TASKS:
        tasks.append([t["num"], t["task"], t["status"], t["raised"], t["low"], t["high"], t["likely"]])

    wb.save(path)


def _extract_embedded_data(script_text: str) -> dict:
    match = re.search(r"\bvar\s+D\s*=\s*", script_text)
    if match is None:
        raise AssertionError("embedded data declaration 'var D = ' not found in inline script")
    payload, _ = json.JSONDecoder().raw_decode(script_text, match.end())
    if not isinstance(payload, dict):
        raise AssertionError("embedded data payload is not a JSON object")
    return payload


class ReportTextRoundtripTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmpdir = tempfile.TemporaryDirectory()
        work = Path(cls._tmpdir.name)
        cls.config_path = work / "config.json"
        cls.workbook_path = work / "synthetic.xlsx"
        cls.report_path = work / "report.html"

        config = {
            "org": {"name": ORG_NAME, "domain": "example.invalid"},
            "tree_root": "./tree",
            "output_xlsx": str(cls.workbook_path),
            "period": {"start": "2026-07-01", "end": "2026-07-31", "timezone": "UTC"},
            "branding": {"preset": "neutral"},
            "style": {"theme": "auto", "calendar_color_scale": {"mid_min": 60, "max_min": 240}},
        }
        cls.config_path.write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")
        _build_synthetic_workbook(cls.workbook_path)

        proc = subprocess.run(
            [
                sys.executable,
                str(BUILD_REPORT),
                "--config",
                str(cls.config_path),
                "--workbook",
                str(cls.workbook_path),
                "--out",
                str(cls.report_path),
            ],
            capture_output=True,
            text=True,
        )
        if proc.returncode != 0:
            raise AssertionError(f"build_report.py failed ({proc.returncode}): {proc.stdout}{proc.stderr}")

        cls.html_text = cls.report_path.read_text(encoding="utf-8")
        cls.parser = _ReportParser()
        cls.parser.feed(cls.html_text)
        cls.parser.close()

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmpdir.cleanup()

    def test_title_and_heading_recover_org_name(self) -> None:
        expected_org = normalize_ws(ORG_NAME)
        self.assertEqual(len(self.parser.titles), 1)
        self.assertEqual(len(self.parser.headings), 1)
        self.assertIn(expected_org, self.parser.titles[0])
        self.assertIn(expected_org, self.parser.headings[0])

    def test_single_inline_script_matches_declared_csp_digest(self) -> None:
        self.assertEqual(len(self.parser.scripts), 1)
        attrs, script_text = self.parser.scripts[0]
        self.assertNotIn("src", attrs)
        self.assertTrue(script_text.strip())

        self.assertEqual(len(self.parser.csp_values), 1)
        csp = self.parser.csp_values[0]
        self.assertNotIn("unsafe-eval", csp)
        digest = base64.b64encode(hashlib.sha256(script_text.encode("utf-8")).digest()).decode("ascii")
        self.assertIn(f"script-src 'sha256-{digest}'", csp)

    def test_embedded_data_decodes_without_double_escaping(self) -> None:
        _, script_text = self.parser.scripts[0]
        self.assertNotIn("</script>", script_text.lower())
        data = _extract_embedded_data(script_text)

        meetings = data["meetings"]
        self.assertEqual(len(meetings), 2)
        by_date = {m["d"]: m for m in meetings}

        held = by_date["2026-07-01"]
        self.assertEqual(held["title"], HELD_MEETING["title"])
        self.assertEqual(held["evidence"], HELD_MEETING["evidence"])
        self.assertEqual(held["status"], HELD_MEETING["status"])
        self.assertEqual(held["kind"], "held")

        skipped = by_date["2026-07-02"]
        self.assertEqual(skipped["title"], SKIPPED_MEETING["title"])
        self.assertEqual(skipped["evidence"], SKIPPED_MEETING["evidence"])
        self.assertEqual(skipped["status"], SKIPPED_MEETING["status"])
        self.assertEqual(skipped["kind"], "skipped")

        tasks = data["tasks"]
        self.assertEqual(len(tasks), len(TASKS))
        for actual, expected in zip(tasks, TASKS):
            self.assertEqual(actual["task"], expected["task"])
            self.assertEqual(actual["status"], expected["status"])
            self.assertEqual(actual["likely"], expected["likely"])

    def test_whole_period_fallback_readable_without_js(self) -> None:
        self.assertEqual(len(self.parser.noscripts), 1)
        fallback = self.parser.noscripts[0]
        self.assertIn("JavaScript", fallback)
        self.assertIn("whole period", fallback)
        self.assertIn("3:15", fallback)


if __name__ == "__main__":
    unittest.main()
