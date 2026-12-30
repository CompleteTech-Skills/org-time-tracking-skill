"""Keep the discoverability metadata aligned with the skill documentation."""
import json
import re
import unittest
from pathlib import Path
from urllib.parse import unquote, urlsplit

import yaml

ROOT = Path(__file__).resolve().parents[1]


def skill_frontmatter():
    text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    match = re.match(r"\A---\s*\n(.*?)\n---(?:\n|$)", text, re.DOTALL)
    if not match:
        raise AssertionError("SKILL.md must start with YAML frontmatter")
    value = yaml.safe_load(match.group(1))
    if not isinstance(value, dict):
        raise AssertionError("SKILL.md frontmatter must be a YAML mapping")
    return text, value


class SkillGuidanceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.skill_text, cls.frontmatter = skill_frontmatter()
        cls.agent_text = (ROOT / "agents/openai.yaml").read_text(encoding="utf-8")
        cls.agent = yaml.safe_load(cls.agent_text)
        cls.manifest = json.loads((ROOT / "skill-package.json").read_text(encoding="utf-8"))

    def test_activation_keys_match(self):
        name = self.frontmatter["name"]
        self.assertEqual(name, "org-time-tracking")
        self.assertEqual(self.manifest["skill_name"], name)
        self.assertEqual(self.frontmatter["metadata"]["openclaw"]["skillKey"], name)
        prompt = self.agent["interface"]["default_prompt"]
        self.assertIn(f"${name}", prompt)

    def test_description_is_concise_and_scoped(self):
        description = self.frontmatter["description"]
        self.assertIsInstance(description, str)
        self.assertLess(len(description.encode("utf-16-le")) // 2, 200)
        self.assertRegex(description.lower(), r"\borganization\b")
        self.assertRegex(description.lower(), r"\btime\b")
        self.assertRegex(description.lower(), r"\binvoice")
        interface_description = self.agent["interface"]["short_description"]
        self.assertLess(len(interface_description.encode("utf-16-le")) // 2, 200)
        self.assertRegex(interface_description.lower(), r"\borganization\b")
        self.assertRegex(interface_description.lower(), r"\btracks\b")
        self.assertRegex(interface_description.lower(), r"\btime\b")
        self.assertRegex(interface_description.lower(), r"\binvoice")

    def test_codex_invocation_policy_is_explicit_and_closed_by_default(self):
        policy = self.agent["policy"]
        self.assertIs(policy["allow_implicit_invocation"], False)
        match = re.search(r"(?ms)(#.*?\n)+\s*allow_implicit_invocation:\s*false", self.agent_text)
        self.assertIsNotNone(match, "Codex policy comment must remain beside the false setting")
        nearby = match.group(0).lower()
        self.assertIn("codex", nearby)
        self.assertRegex(nearby, r"explicit")
        self.assertRegex(nearby, r"consent")

    def test_local_markdown_link_targets_exist(self):
        text = re.sub(r"```.*?```|~~~.*?~~~|`[^`]*`", "", self.skill_text, flags=re.DOTALL)
        destinations = re.findall(r"!?\[[^\]]*\]\((?:<([^>]+)>|([^\s)]+))", text)
        for angle_target, plain_target in destinations:
            target = unquote(angle_target or plain_target)
            parsed = urlsplit(target)
            if parsed.scheme or parsed.netloc or not parsed.path:
                continue
            path = (ROOT / parsed.path).resolve()
            with self.subTest(target=target):
                self.assertTrue(path.is_relative_to(ROOT.resolve()), f"link escapes checkout: {target}")
                self.assertTrue(path.exists(), f"missing local link target: {target}")


if __name__ == "__main__":
    unittest.main()
