"""Focused unit checks for branding colour and local logo behavior."""
from __future__ import annotations

import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(__file__)), "scripts"))
import branding


class ColourTests(unittest.TestCase):
    def test_known_luminance_and_contrast_values(self):
        self.assertAlmostEqual(branding.luminance("#000000"), 0.0)
        self.assertAlmostEqual(branding.luminance("#FFFFFF"), 1.0)
        self.assertAlmostEqual(branding.luminance("#FF0000"), 0.2126)
        self.assertAlmostEqual(branding.contrast("#000000", "#FFFFFF"), 21.0)
        self.assertAlmostEqual(branding.contrast("#FFFFFF", "#000000"), 21.0)

    def test_on_colour_selects_readable_foreground_on_dark_and_light(self):
        self.assertEqual(branding.on_colour("#000000"), "#FFFFFF")
        self.assertEqual(branding.on_colour("#FFFFFF"), "#0F172A")

    def test_readable_on_interpolation_boundaries(self):
        self.assertEqual(branding.readable_on("#FFFFFF", "#000000"), "#FFFFFF")
        # The first passing 5% step is returned; the preceding step remains below the requested ratio.
        colour, background, ratio = "#777777", "#FFFFFF", 4.5
        result = branding.readable_on(colour, background, ratio)
        self.assertGreaterEqual(branding.contrast(result, background), ratio)
        amount_index = next(step for step in range(21) if branding.mix(colour, "#000000", step / 20) == result)
        self.assertGreaterEqual(amount_index, 1)
        self.assertLess(branding.contrast(branding.mix(colour, "#000000", (amount_index - 1) / 20), background), ratio)
        # If even the final interpolation point cannot meet the requested ratio, return that endpoint.
        self.assertEqual(branding.readable_on("#777777", "#FFFFFF", 22), "#000000")

    def test_heat_scale_keeps_established_tints(self):
        self.assertEqual(branding.heat_scale("#1E3A8A"), ("#FFFFFF", "#BCC4DC", "#6275AD"))


class ResolveTests(unittest.TestCase):
    def test_explicit_partial_light_and_dark_overrides(self):
        result = branding.resolve({"light": {"surface": "#123456"}, "dark": {"ink": "#ABCDEF"}})
        self.assertEqual(result["light"]["surface"], "#123456")
        self.assertEqual(result["light"]["bg"], "#F7F9FC")
        self.assertEqual(result["dark"]["ink"], "#ABCDEF")
        self.assertEqual(result["dark"]["surface"], "#161B22")

    def test_separate_resolutions_do_not_leak_state(self):
        first = branding.resolve({"light": {"surface": "#123456"}})
        second = branding.resolve({})
        self.assertEqual(first["light"]["surface"], "#123456")
        self.assertEqual(second["light"]["surface"], "#FFFFFF")

    def test_invalid_theme_token_fails_clearly(self):
        with self.assertRaisesRegex(SystemExit, r"branding\.dark\.ink.*6-digit hex colour"):
            branding.resolve({"dark": {"ink": "invalid"}})

    def test_config_relative_logo_takes_precedence(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            local_assets = os.path.join(temp_dir, "assets")
            os.makedirs(local_assets)
            local_logo = os.path.join(local_assets, "logo.png")
            with open(local_logo, "wb") as handle:
                handle.write(b"local synthetic logo")
            result = branding.resolve({"logo": "assets/logo.png"}, temp_dir)
            self.assertEqual(result["logo_path"], local_logo)

    def test_client_logo_accepts_exact_size_limit_and_rejects_one_byte_over(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            at_limit = os.path.join(temp_dir, "at-limit.png")
            over_limit = os.path.join(temp_dir, "over-limit.png")
            with open(at_limit, "wb") as handle:
                handle.truncate(branding.MAX_LOGO_BYTES)
            with open(over_limit, "wb") as handle:
                handle.truncate(branding.MAX_LOGO_BYTES + 1)
            self.assertEqual(branding.client_logo({"logo": "at-limit.png"}, temp_dir), at_limit)
            with self.assertRaisesRegex(SystemExit, "larger than 2 MB"):
                branding.client_logo({"logo": "over-limit.png"}, temp_dir)


if __name__ == "__main__":
    unittest.main()
