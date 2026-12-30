"""Privacy regressions for the regenerated example workbook."""
from __future__ import annotations

import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("make_examples", ROOT / "tests" / "make_examples.py")
assert SPEC and SPEC.loader
make_examples = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(make_examples)


class ExamplePrivacyTests(unittest.TestCase):
    def test_sanitizer_changes_only_personal_members(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = Path(temp_dir) / "synthetic.xlsx"
            members = {
                "xl/workbook.xml": b'<workbook path="C:\\Users\\fixture\\source.xlsx"><definedName>Example</definedName></workbook>',
                "xl/sharedStrings.xml": b'<sst><si><t>Communications note C:\\Users\\fixture\\mail.xlsx</t></si></sst>',
                "docProps/core.xml": b'<cp:coreProperties><dc:creator>Fixture Creator</dc:creator><cp:lastModifiedBy>Fixture Editor</cp:lastModifiedBy></cp:coreProperties>',
                "xl/media/image1.png": b"synthetic drawing bytes",
                "xl/drawings/drawing1.xml": b"<drawing synthetic=\"true\"/>",
                "xl/worksheets/_rels/sheet1.xml.rels": b"<Relationships><Relationship Id=\"rId1\" Target=\"../drawings/drawing1.xml\"/></Relationships>",
                "xl/worksheets/sheet1.xml": b'<worksheet><c><f>SUM(A1:A2)</f><v>17</v></c></worksheet>',
            }
            with zipfile.ZipFile(path, "w") as archive:
                for name, contents in members.items():
                    archive.writestr(name, contents)

            make_examples.sanitize_example_workbook(path)

            with zipfile.ZipFile(path) as archive:
                self.assertEqual(archive.read("xl/media/image1.png"), members["xl/media/image1.png"])
                self.assertEqual(archive.read("xl/drawings/drawing1.xml"), members["xl/drawings/drawing1.xml"])
                self.assertEqual(archive.read("xl/worksheets/_rels/sheet1.xml.rels"), members["xl/worksheets/_rels/sheet1.xml.rels"])
                self.assertEqual(archive.read("xl/worksheets/sheet1.xml"), members["xl/worksheets/sheet1.xml"])
                workbook_xml = archive.read("xl/workbook.xml")
                strings_xml = archive.read("xl/sharedStrings.xml")
                self.assertNotIn(b"path=", workbook_xml)
                self.assertNotIn(b"C:\\Users\\fixture\\source.xlsx", workbook_xml)
                self.assertIn(b"synthetic-source.xlsx", strings_xml)
                self.assertNotIn(b"C:\\Users\\fixture\\mail.xlsx", strings_xml)
                core = archive.read("docProps/core.xml")
                self.assertIn(b"Fixture Creator", core)
                self.assertNotIn(b"lastModifiedBy", core)
                self.assertNotIn(b"Fixture Editor", core)

    def test_committed_workbook_is_clean_and_cached_total_is_readable(self):
        path = ROOT / "assets" / "examples" / "example.xlsx"
        with zipfile.ZipFile(path) as archive:
            members = {name: archive.read(name) for name in archive.namelist()}

        for name in ("xl/workbook.xml", "xl/sharedStrings.xml"):
            with self.subTest(member=name):
                self.assertNotRegex(members[name], rb"[A-Za-z]:\\")
                if name == "xl/sharedStrings.xml":
                    self.assertIn(b"synthetic-source.xlsx", members[name])
        core = members["docProps/core.xml"]
        self.assertNotIn(b"lastModifiedBy", core)

        workbook = load_workbook(path, data_only=True, read_only=True)
        try:
            cached_total = workbook["Time Spent"]["D7"].value
            self.assertIsNotNone(cached_total)
            self.assertGreater(cached_total, 0)
        finally:
            workbook.close()


if __name__ == "__main__":
    unittest.main()
