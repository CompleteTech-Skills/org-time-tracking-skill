"""CLI tests for the synthetic evidence tree builder."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_tree.py"


class BuildTreeCliTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.input_path = self.root / "input.txt"
        self.output_path = self.root / "tree"

    def tearDown(self):
        self.temp.cleanup()

    def run_builder(self, *extra_args):
        return subprocess.run(
            [
                sys.executable,
                str(SCRIPT),
                "--in",
                str(self.input_path),
                "--out",
                str(self.output_path),
                "--start",
                "2026-03-08",
                *extra_args,
            ],
            check=False,
            capture_output=True,
            text=True,
        )

    def test_sanitizes_diagnostics_and_writes_redacted_tree(self):
        self.input_path.write_text(
            "\n".join(
                [
                    "2026-03-07|09:00|staff|old|Writer|before start",
                    "2026-03-08|10:15|teams|MARKER_SOURCE|MARKER_AUTHOR|"
                    "body MARKER_ONE and MARKER_TWO|preserved pipe",
                    "2026-03-08||staff|mail|MARKER_AUTHOR|body MARKER_BODY",
                    "2026-03-08|11:00|unknown|MARKER_UNKNOWN|Writer|unknown category text",
                    "2026-03-08|12:00|staff|incomplete|RAW_MALFORMED_MARKER",
                ]
            )
            + "\n",
            encoding="utf-8",
        )
        patterns = self.root / "patterns.txt"
        patterns.write_text("# synthetic marker pattern\nMARKER_[A-Z]+\n", encoding="utf-8")

        result = self.run_builder("--patterns", str(patterns), "--placeholder", "<hidden>", "--tz", "UTC")

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("records written: 2; dropped before 2026-03-08: 1; records with redactions: 2", result.stdout)
        self.assertIn("day files per category:", result.stdout)
        self.assertEqual(result.stderr.count("skip "), 2)
        self.assertRegex(result.stderr, r"line 4:.*unknown category")
        self.assertRegex(result.stderr, r"line 5:.*malformed")
        for secret in ("MARKER_UNKNOWN", "RAW_MALFORMED_MARKER", "MARKER_SOURCE", "MARKER_AUTHOR"):
            self.assertNotIn(secret, result.stderr)

        team_file = self.output_path / "teams" / "2026-03" / "08.md"
        team_markdown = team_file.read_text(encoding="utf-8")
        self.assertIn("# teams - 2026-03-08 (times UTC)", team_markdown)
        self.assertIn("## <hidden>", team_markdown)
        self.assertIn("**<hidden>**", team_markdown)
        self.assertIn("body <hidden> and <hidden>|preserved pipe", team_markdown)

        staff_markdown = (self.output_path / "staff" / "2026-03" / "08.md").read_text(encoding="utf-8")
        self.assertIn("- **<hidden>**: body <hidden>", staff_markdown)
        self.assertNotIn("07.md", str(list(self.output_path.rglob("*.md"))))
        self.assertEqual(
            (self.output_path / "README.md").read_text(encoding="utf-8"),
            "# Export from 2026-03-08 on\n\nFill in: source, pull date, caveats, excluded chats, redactions.\n",
        )

    def test_preserves_existing_readme(self):
        self.input_path.write_text("2026-03-08|08:00|staff|mail|Writer|synthetic\n", encoding="utf-8")
        self.output_path.mkdir()
        readme = self.output_path / "README.md"
        readme.write_text("operator notes\n", encoding="utf-8")

        result = self.run_builder()

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(readme.read_text(encoding="utf-8"), "operator notes\n")
        self.assertTrue((self.output_path / "staff" / "2026-03" / "08.md").is_file())


if __name__ == "__main__":
    unittest.main()
