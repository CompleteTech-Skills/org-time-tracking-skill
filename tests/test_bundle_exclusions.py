"""Tests for ClawHub bundle exclusion patterns and validator enforcement.

Uses a temporary synthetic root and empty dummy files only. Never reads or
contains real secrets, credentials, or published assets.
"""

from __future__ import annotations

import builtins
import importlib.util
import tempfile
import unittest
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parents[1]
VALIDATOR_PATH = REPO_ROOT / "scripts" / "validate_quality.py"

MINIMAL_SKILL_MD = """---
name: org-time-tracking
description: Synthetic skill fixture for exclusion tests.
version: 0.1.0
metadata:
  openclaw:
    skillKey: org-time-tracking
    homepage: https://github.com/CompleteTech-Skills/org-time-tracking-skill
    requires:
      bins:
        - python3
---

# Synthetic Skill
"""

# Empty dummy paths that must never be included in a ClawHub bundle.
EXCLUDED_PATHS = (
    # Root and nested environment / secret / local companion files
    ".env",
    ".env.local",
    "nested/.env",
    "nested/.env.production",
    "secrets.json",
    "config/secrets.json",
    "app_secret.ini",
    "nested/app_secret.ini",
    "app_local.ini",
    "nested/app_local.ini",
    # Rendered demonstration artifacts
    "assets/examples/example.html",
    "assets/examples/example.xlsx",
    "assets/examples/sub/page.html",
    # Local logo directories and client logo filenames
    "logos/company.svg",
    "assets/logos/company.png",
    "client-logo.svg",
    "nested/client-logo.png",
    "acme-client-logo.svg",
    "nested/acme-client-logo.png",
    # Checkout-only quality validator script
    "scripts/validate_quality.py",
    # Generated workbook and PNG outputs (root, nested, and output dirs)
    "report.xlsx",
    "nested/generated.xlsx",
    "banner.png",
    "assets/logo.png",
    "output/summary.html",
    "preview/index.html",
    # Temp and OS companion files
    "scratch.tmp",
    ".DS_Store",
    "nested/Thumbs.db",
    "desktop.ini",
)

# Empty dummy paths representing legitimate templates, scripts, and references.
INCLUDED_PATHS = (
    "SKILL.md",
    "CLAW_HUB_PUBLISHING.md",
    "README.md",
    "templates/config.example.json",
    "scripts/build_tree.py",
    "scripts/make_workbook.py",
    "references/guide.md",
    "assets/diagrams/flow.mmd",
)


def _load_validator():
    spec = importlib.util.spec_from_file_location("validate_quality_test", VALIDATOR_PATH)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def _touch_all(root: Path, rel_paths: tuple[str, ...]) -> None:
    for rel in rel_paths:
        target = root / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(b"")


class BundleExclusionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.validator = _load_validator()
        self.tmpdir = tempfile.TemporaryDirectory(prefix="bundle-excl-")
        self.root = Path(self.tmpdir.name)
        _touch_all(self.root, EXCLUDED_PATHS)
        _touch_all(self.root, INCLUDED_PATHS)
        (self.root / "SKILL.md").write_text(MINIMAL_SKILL_MD, encoding="utf-8")
        (self.root / "CLAW_HUB_PUBLISHING.md").write_text("# Publishing\n", encoding="utf-8")
        self.repo_clawhubignore = (REPO_ROOT / ".clawhubignore").read_text(encoding="utf-8")
        self.orig_root = self.validator.ROOT
        self.validator.ROOT = self.root

    def tearDown(self) -> None:
        self.validator.ROOT = self.orig_root
        self.tmpdir.cleanup()

    def _selected_rels(self, patterns: list[str]) -> set[str]:
        return {
            path.relative_to(self.root).as_posix()
            for path in self.validator.publish_candidate_files(patterns)
        }

    def test_default_fallback_matches_checkout_clawhubignore(self) -> None:
        (self.root / ".clawhubignore").write_text(self.repo_clawhubignore, encoding="utf-8")
        checkout_patterns = self.validator.ignore_patterns()
        fallback_patterns = list(self.validator.DEFAULT_CLAWHUBIGNORE_PATTERNS)
        self.assertEqual(set(checkout_patterns), set(fallback_patterns))

    def test_checkout_clawhubignore_excludes_sensitive_and_keeps_legitimate(self) -> None:
        (self.root / ".clawhubignore").write_text(self.repo_clawhubignore, encoding="utf-8")
        patterns = self.validator.ignore_patterns()
        selected = self._selected_rels(patterns)

        for rel in EXCLUDED_PATHS:
            self.assertNotIn(rel, selected, f"expected excluded: {rel}")
        for rel in INCLUDED_PATHS:
            self.assertIn(rel, selected, f"expected included: {rel}")

        self.validator.validate_clawhub_bundle()

    def test_installed_fallback_without_clawhubignore_or_git(self) -> None:
        # No .git directory and no .clawhubignore simulates an installed package.
        self.assertFalse((self.root / ".git").exists())
        self.assertFalse((self.root / ".clawhubignore").exists())

        patterns = self.validator.ignore_patterns()
        self.assertEqual(patterns, self.validator.DEFAULT_CLAWHUBIGNORE_PATTERNS)
        selected = self._selected_rels(patterns)

        for rel in EXCLUDED_PATHS:
            self.assertNotIn(rel, selected, f"fallback should exclude: {rel}")
        for rel in INCLUDED_PATHS:
            self.assertIn(rel, selected, f"fallback should include: {rel}")

        self.validator.validate_clawhub_bundle()

    def test_checkout_missing_clawhubignore_raises(self) -> None:
        (self.root / ".git").mkdir()
        with self.assertRaisesRegex(RuntimeError, r"\.clawhubignore is required"):
            self.validator.ignore_patterns()

    def test_checkout_missing_required_rule_raises(self) -> None:
        (self.root / ".git").mkdir()
        for missing in (
            ".env",
            ".env.*",
            "secrets.json",
            "*_secret.ini",
            "*_local.ini",
            "assets/examples/",
            "logos/",
            "client-logo.*",
            "*-client-logo.*",
            "scripts/validate_quality.py",
        ):
            with self.subTest(missing=missing):
                lines = [
                    line for line in self.repo_clawhubignore.splitlines()
                    if line.strip() != missing
                ]
                (self.root / ".clawhubignore").write_text("\n".join(lines) + "\n", encoding="utf-8")
                with self.assertRaisesRegex(RuntimeError, "missing required pattern"):
                    self.validator.validate_clawhub_bundle()

    def test_negated_mandatory_sensitive_exclusion_raises(self) -> None:
        (self.root / ".git").mkdir()
        for negation in ("!.env", "!nested/.env.local", "!secrets.json", "!*_secret.ini", "!*_local.ini"):
            with self.subTest(negation=negation):
                text = self.repo_clawhubignore + f"\n{negation}\n"
                (self.root / ".clawhubignore").write_text(text, encoding="utf-8")
                with self.assertRaisesRegex(RuntimeError, "fails to exclude sensitive path"):
                    self.validator.validate_clawhub_bundle()

    def test_candidate_selection_does_not_read_excluded_files(self) -> None:
        (self.root / ".clawhubignore").write_text(self.repo_clawhubignore, encoding="utf-8")
        patterns = self.validator.ignore_patterns()
        real_open = builtins.open

        def guarded_open(file, *args, **kwargs):
            raise AssertionError(f"publish_candidate_files opened file: {file}")

        def guarded_read_text(self_path, *args, **kwargs):
            raise AssertionError(f"publish_candidate_files read_text: {self_path}")

        def guarded_read_bytes(self_path, *args, **kwargs):
            raise AssertionError(f"publish_candidate_files read_bytes: {self_path}")

        with (
            mock.patch.object(builtins, "open", side_effect=guarded_open),
            mock.patch.object(Path, "read_text", guarded_read_text),
            mock.patch.object(Path, "read_bytes", guarded_read_bytes),
        ):
            selected = self._selected_rels(patterns)

        # Ensure mocked open wasn't bypassed and excluded files stayed out.
        self.assertIsNotNone(real_open)
        for rel in EXCLUDED_PATHS:
            self.assertNotIn(rel, selected)
        for rel in INCLUDED_PATHS:
            self.assertIn(rel, selected)


if __name__ == "__main__":
    unittest.main()
