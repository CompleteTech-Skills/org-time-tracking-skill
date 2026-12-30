#!/usr/bin/env python3
"""Unit tests for custom branding, partial overrides, theme selection, and logo resolution."""
from __future__ import annotations

import json
import re
import struct
import subprocess
import sys
import tempfile
import unittest
import zlib
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
PY = sys.executable
MAX_LOGO_BYTES = 2 * 1024 * 1024


def _tiny_png() -> bytes:
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(b"\0\x0f\x76\x6e"))
        + chunk(b"IEND", b"")
    )


def _tiny_svg() -> str:
    return (
        '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16">'
        '<rect width="16" height="16" fill="#0F766E"/></svg>'
    )


def _css_vars(css_block: str) -> dict[str, str]:
    return dict(re.findall(r"(--[a-z0-9-]+):([^;{}]+);", css_block))


def _base_config(out_xlsx: str, branding: dict, org_logo: str = "", theme: str = "auto") -> dict:
    org = {"name": "Example Client", "domain": "client.example"}
    if org_logo:
        org["logo"] = org_logo
    return {
        "org": org,
        "tree_root": "./tree",
        "output_xlsx": out_xlsx,
        "period": {"start": "2026-07-01", "end": "2026-07-02", "timezone": "America/New_York"},
        "me": {
            "teams_names": ["Pat"],
            "mail_markers": ["Pat Example"],
            "draft_prefix": "[Draft]",
            "calendar_subject_prefixes": ["Meeting"],
        },
        "alerts": {"sender_label": "noreply@client.example"},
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
            "work_group_label": "Client work",
            "unconfirmed_group_label": "Unconfirmed (personal?)",
            "held_rule": "teams_conversation_same_day",
        },
        "meetings_file": "meetings.json",
        "tasks_file": "tasks.json",
        "branding": branding,
        "style": {
            "font": "",
            "calendar_color_scale": {"mid_min": 60, "max_min": 240},
            "minute_unit": "m",
            "theme": theme,
        },
    }


class CustomBrandingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp = tempfile.TemporaryDirectory()
        tmp = Path(cls._tmp.name)
        cls.cfg_dir = tmp / "project"
        cls.other_cwd = tmp / "elsewhere"
        cls.cfg_dir.mkdir()
        cls.other_cwd.mkdir()

        # Minimal synthetic tree, meetings, and tasks.
        teams_dir = cls.cfg_dir / "tree" / "teams" / "2026-07"
        teams_dir.mkdir(parents=True)
        (teams_dir / "01.md").write_text(
            "## Synthetic Chat\n- 09:00 **Pat**: Checking status.\n- 09:05 **Riley**: Looks good.\n",
            encoding="utf-8",
        )
        (cls.cfg_dir / "meetings.json").write_text("[]", encoding="utf-8")
        (cls.cfg_dir / "tasks.json").write_text("[]", encoding="utf-8")

        # Synthetic local logos resolved relative to the config directory.
        logos_dir = cls.cfg_dir / "logos"
        logos_dir.mkdir()
        (logos_dir / "brand-logo.png").write_bytes(_tiny_png())
        (logos_dir / "client-logo.svg").write_text(_tiny_svg(), encoding="utf-8")

        cls.neutral = json.loads((ROOT / "templates" / "branding.neutral.json").read_text(encoding="utf-8"))

        # Synthetic preset with partial light/dark overrides.
        cls.preset_path = tmp / "synthetic-preset.json"
        cls.preset = {
            "name": "Synthetic Operator",
            "eyebrow": "PRESET EYEBROW",
            "tagline": "Preset tagline text",
            "contact": "ops@synthetic.example",
            "footer": "Preset footer notice",
            "accent": "#2B4C7E",
            "font": "Georgia",
            "light": {
                "bg": "#F1F5F9",
                "surface": "#FEFEFE",
                "ink-2": "#223344",
            },
            "dark": {
                "bg": "#101820",
                "surface": "#18222C",
                "ink-3": "#AABBCC",
            },
        }
        cls.preset_path.write_text(json.dumps(cls.preset), encoding="utf-8")

        # Explicit config overrides on top of the synthetic preset.
        cls.branding = {
            "preset": str(cls.preset_path),
            "eyebrow": "CUSTOM EYEBROW",
            "tagline": "Custom tagline text",
            "footer": "Custom footer notice",
            "accent": "#0f766e",
            "logo": "logos/brand-logo.png",
            "light": {
                "bg": "#F4FBF9",
                "ink-3": "#335555",
            },
            "dark": {
                "surface": "#122624",
                "line": "#2D4A47",
            },
        }
        cls.cfg_path = cls.cfg_dir / "config.json"
        cls.workbook_path = cls.cfg_dir / "custom.xlsx"
        cls.cfg_path.write_text(
            json.dumps(
                _base_config(
                    out_xlsx="./custom.xlsx",
                    branding=cls.branding,
                    org_logo="logos/client-logo.svg",
                    theme="dark",
                )
            ),
            encoding="utf-8",
        )

        # Build workbook from a different working directory to verify config-relative resolution.
        result = subprocess.run(
            [PY, str(ROOT / "scripts" / "make_workbook.py"), "--config", str(cls.cfg_path)],
            cwd=cls.other_cwd,
            capture_output=True,
            text=True,
        )
        if result.returncode != 0:
            raise AssertionError(f"make_workbook.py failed:\n{result.stdout}\n{result.stderr}")

        # Prepare a workbook carrying a clearly synthetic cached total for build_report.py.
        cls.report_workbook_path = cls.cfg_dir / "report-input.xlsx"
        wb = load_workbook(cls.workbook_path)
        wb["Time Spent"]["D7"] = 425  # 7:05 h:mm synthetic total
        wb.save(cls.report_workbook_path)

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp.cleanup()

    def _run_report(self, cfg_path: Path, out_html: Path, theme: str = "") -> str:
        cmd = [
            PY,
            str(ROOT / "scripts" / "build_report.py"),
            "--config",
            str(cfg_path),
            "--workbook",
            str(self.report_workbook_path),
            "--out",
            str(out_html),
        ]
        if theme:
            cmd.extend(["--theme", theme])
        result = subprocess.run(cmd, cwd=self.other_cwd, capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, msg=result.stdout + result.stderr)
        return out_html.read_text(encoding="utf-8")

    def test_workbook_overrides_and_logo_embedding(self) -> None:
        wb = load_workbook(self.workbook_path)
        summary = wb["Summary"]

        # Explicit config text overrides preset text.
        self.assertEqual(summary["A1"].value, "CUSTOM EYEBROW")
        self.assertEqual(summary["A3"].value, "Custom tagline text")
        self.assertNotIn("PRESET EYEBROW", str(summary["A1"].value))
        self.assertNotIn("Preset tagline", str(summary["A3"].value))

        # Accent (normalized uppercase) and light ink-3 override appear in workbook styling.
        self.assertTrue((summary["A1"].font.color.rgb or "").endswith("0F766E"))
        self.assertTrue((summary["A3"].font.color.rgb or "").endswith("335555"))
        for col in range(1, 4):
            self.assertTrue((summary.cell(row=5, column=col).fill.fgColor.rgb or "").endswith("0F766E"))

        # Printed footer and tab color apply across every sheet.
        for ws in wb.worksheets:
            self.assertEqual(ws.oddFooter.left.text, "Custom footer notice")
            self.assertTrue((ws.sheet_properties.tabColor.rgb or "").endswith("0F766E"))

        # Brand PNG is embedded; client SVG is not embedded in Excel.
        self.assertEqual(len(summary._images), 1)

    def test_report_html_precedence_inheritance_and_svg_logo(self) -> None:
        page = self._run_report(self.cfg_path, self.cfg_dir / "report-default.html")

        # Precedence for identity strings and inherited preset contact/font.
        self.assertIn('<div class="eyebrow">CUSTOM EYEBROW</div>', page)
        self.assertIn("Custom tagline text", page)
        self.assertIn("Custom footer notice", page)
        self.assertIn("ops@synthetic.example", page)
        self.assertIn("'Georgia',system-ui,sans-serif", page)
        self.assertNotIn("PRESET EYEBROW", page)
        self.assertNotIn("Preset tagline text", page)
        self.assertNotIn("Preset footer notice", page)

        # Synthetic numeric total from the workbook (425 min = 7:05 h:mm).
        self.assertIn("7:05 h:mm.", page)

        # style.theme = "dark" applies when no CLI override is passed.
        self.assertIn('<html lang="en" data-theme="dark">', page)

        # Both logos are inlined: brand PNG and client SVG.
        self.assertEqual(page.count("<img "), 2)
        self.assertIn("data:image/png;base64,", page)
        self.assertIn('class="client" src="data:image/svg+xml;base64,', page)

        # Verify light token merge: explicit config > synthetic preset > neutral default.
        root_match = re.search(r":root\{([^}]*)\}", page)
        self.assertIsNotNone(root_match)
        light_vars = _css_vars(root_match.group(1))
        expected_light = {
            "--accent": "#0F766E",
            "--bg": "#F4FBF9",  # config override over preset
            "--ink-3": "#335555",  # config override over neutral
            "--surface": "#FEFEFE",  # inherited from preset
            "--ink-2": "#223344",  # inherited from preset
            "--surface-2": self.neutral["light"]["surface-2"],  # inherited from neutral
            "--ink": self.neutral["light"]["ink"],
            "--line": self.neutral["light"]["line"],
            "--line-2": self.neutral["light"]["line-2"],
        }
        for key, value in expected_light.items():
            self.assertEqual(light_vars.get(key), value, msg=f"light token {key}")

        # Verify dark token merge in both media query and explicit data-theme="dark" block.
        expected_dark = {
            "--surface": "#122624",  # config override over preset
            "--line": "#2D4A47",  # config override over neutral
            "--bg": "#101820",  # inherited from preset
            "--ink-3": "#AABBCC",  # inherited from preset
            "--surface-2": self.neutral["dark"]["surface-2"],  # inherited from neutral
            "--ink": self.neutral["dark"]["ink"],
            "--ink-2": self.neutral["dark"]["ink-2"],
            "--line-2": self.neutral["dark"]["line-2"],
        }
        media_match = re.search(r'@media \(prefers-color-scheme:dark\)\{:root:not\(\[data-theme="light"\]\)\{([^}]*)\}\}', page)
        dark_match = re.search(r':root\[data-theme="dark"\]\{([^}]*)\}', page)
        self.assertIsNotNone(media_match)
        self.assertIsNotNone(dark_match)
        for label, match in (("media dark", media_match), ("data-theme dark", dark_match)):
            dark_vars = _css_vars(match.group(1))
            for key, value in expected_dark.items():
                self.assertEqual(dark_vars.get(key), value, msg=f"{label} token {key}")

    def test_theme_config_and_cli_overrides_including_auto(self) -> None:
        # Config has style.theme = "dark".
        light_override = self._run_report(self.cfg_path, self.cfg_dir / "report-cli-light.html", theme="light")
        self.assertIn('<html lang="en" data-theme="light">', light_override)

        auto_override = self._run_report(self.cfg_path, self.cfg_dir / "report-cli-auto.html", theme="auto")
        html_tag = re.search(r"<html\b[^>]*>", auto_override)
        self.assertIsNotNone(html_tag)
        self.assertEqual(html_tag.group(0), '<html lang="en">')

        # Config has style.theme = "light".
        light_cfg_path = self.cfg_dir / "config-light.json"
        light_cfg_path.write_text(
            json.dumps(
                _base_config(
                    out_xlsx="./custom.xlsx",
                    branding=self.branding,
                    theme="light",
                )
            ),
            encoding="utf-8",
        )
        light_cfg_page = self._run_report(light_cfg_path, self.cfg_dir / "report-cfg-light.html")
        self.assertIn('<html lang="en" data-theme="light">', light_cfg_page)

        dark_override = self._run_report(light_cfg_path, self.cfg_dir / "report-cli-dark.html", theme="dark")
        self.assertIn('<html lang="en" data-theme="dark">', dark_override)

    def test_oversized_client_logo_rejected_before_rendering(self) -> None:
        oversized_path = self.cfg_dir / "logos" / "oversized.png"
        oversized_path.write_bytes(b"0" * (MAX_LOGO_BYTES + 1))

        refused_xlsx = self.cfg_dir / "should-not-exist.xlsx"
        refused_html = self.cfg_dir / "should-not-exist.html"
        bad_cfg_path = self.cfg_dir / "config-oversized.json"
        bad_cfg_path.write_text(
            json.dumps(
                _base_config(
                    out_xlsx=f"./{refused_xlsx.name}",
                    branding=self.branding,
                    org_logo="logos/oversized.png",
                )
            ),
            encoding="utf-8",
        )

        wb_res = subprocess.run(
            [PY, str(ROOT / "scripts" / "make_workbook.py"), "--config", str(bad_cfg_path)],
            cwd=self.other_cwd,
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(wb_res.returncode, 0)
        self.assertIn("2 MB", wb_res.stdout + wb_res.stderr)
        self.assertFalse(refused_xlsx.exists())

        rep_res = subprocess.run(
            [
                PY,
                str(ROOT / "scripts" / "build_report.py"),
                "--config",
                str(bad_cfg_path),
                "--workbook",
                str(self.report_workbook_path),
                "--out",
                str(refused_html),
            ],
            cwd=self.other_cwd,
            capture_output=True,
            text=True,
        )
        self.assertNotEqual(rep_res.returncode, 0)
        self.assertIn("2 MB", rep_res.stdout + rep_res.stderr)
        self.assertFalse(refused_html.exists())


if __name__ == "__main__":
    unittest.main()
