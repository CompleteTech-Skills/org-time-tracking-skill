# Quality Checks

Run the production-readiness checks from this repository root:

```bash
python3 scripts/validate_quality.py
```

The validator compiles Python files, runs Ruff, parses YAML/JSON/INI files, renders Mermaid sources when Mermaid tooling is available, runs `--help` smoke checks on the entry points, runs the synthetic fixture suite (`tests/make_fixtures.py`, which must print `ALL OK`), checks that committed example pages are self-contained and carry a Content-Security-Policy, syntax-checks the browser and PowerShell scripts when Node or PowerShell are available, and checks ClawHub bundle readiness.

Run the offline browser collector parsing tests separately with Node's built-in test runner:

```bash
node --test tests/collector_parsing.test.js
```

These tests execute all four browser collectors in isolated contexts with synthetic page elements. They cover required `START` handling before content reads, Outlook prefix and duplicate-label parsing, weekday resolution against fixed local dates, inclusive start dates and row limits, calendar label parsing, ordering and duplicate suppression, and confirmed synthetic Teams message parsing (author carry-forward, own-message labels, truncation and date cutoffs) plus meeting-card duration rounding around the configured threshold. Timers and dates are controlled; the tests do not use live sessions. Consent behavior remains covered by the separate consent suite.

GitHub Actions runs the same validator on push and pull request. The fixture suite does not evaluate workbook formulas; recalculate a workbook in Excel or LibreOffice and compare totals when changing `scripts/make_workbook.py`.
