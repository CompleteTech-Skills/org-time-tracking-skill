---
name: org-time-tracking
description: >-
  Tracks organization time from the operator's Microsoft 365 evidence into a redacted workbook and report; does not issue invoices.
version: 1.0.0
metadata:
  author: CompleteTech Skills Team
  tags:
    - time tracking
    - Microsoft 365
    - reporting
  openclaw:
    skillKey: org-time-tracking
    homepage: https://github.com/CompleteTech-Skills/org-time-tracking-skill
    requires:
      bins:
        - python3
    install:
      - kind: uv
        package: openpyxl==3.1.5
      - kind: uv
        package: pyyaml==6.0.3
---

# Org Time Tracking Skill

The repository name `org-time-tracking-skill` identifies this distributable project; the skill and activation key remain `org-time-tracking`.

Hosts may load this skill only after the operator consents. In Codex, `allow_implicit_invocation` is false: use it only when the operator explicitly invokes or asks for this skill. Codex's explicit invocation rule is host-specific; every other host still requires operator consent before loading or running it. Consent to use the skill does not settle any of the operator decisions below.

## Purpose

| Use | Scope |
|---|---|
| Time tracking | Turn one organization's Outlook mail, Teams chats and calendar meetings, from a start date on, into billable time: sessions and meetings become lapses that are billed under the operator's own rules, shown per day on a calendar and traceable event by event. |
| Evidence | The same pass produces a redacted month/day tree (the proof behind every number) and a branded report. Communications are the evidence, not the product. |
| Starting point | Any request to track, tally, justify or bill time spent with a company domain, or to show hours on a spreadsheet, calendar or report. |
| Operating boundary | Read-only over the operator's own signed-in Microsoft 365 web session. Nothing is sent, deleted or modified in the mailbox, and nothing is transmitted anywhere. Hours are estimates from evidence, not invoices, and attendance and billing parameters are the operator's decisions. |

## Before You Start

Relay this table to the operator, in chat, before the first collection, and again if an opt-in below is about to be switched on.

| Topic | What the operator must hear |
|---|---|
| What will be read | Messages visible in the operator's own Outlook web mailbox that match the organization (sender list and preview text; full bodies only if requested), the Teams chats the operator confirms belong to the organization (every message since the start date), and the Outlook calendar plus Teams meeting cards. Nothing is opened that the signed-in session cannot already see. |
| What is written | A tree of Markdown files, a workbook and an HTML report under a folder the operator chooses. Passwords, tokens and keys found in chats are replaced by a placeholder before anything is written; the operator is told that such secrets exist and should be rotated. Real exports contain client names and activity: keep them out of Git and out of shared locations. |
| Leaving the machine | Nothing. The scripts make no network calls. The browser session reads Microsoft 365 pages as the operator would. Data is moved from the page to the agent through the page-text channel, never through URLs or other hosts. |
| Decisions that are the operator's | Which Teams chats belong to the organization; billing rules (minimum per lapse, increment, meeting-day minimum); whether a scheduled meeting counts as held; whether recurring unrelated items are personal; and which identity (brand) the output carries. |
| Coverage limits | The mail list view carries no times for older mail; searches can hide months; cancelled calendar occurrences vanish; Teams meeting cards are the only real durations; recaps and transcripts are not read. These are reported, not hidden. |
| How to remove everything | Delete the output folder, the workbook and the report. Nothing else is stored. |

## System Boundary

| Boundary | Use |
|---|---|
| This skill | Collection, redaction, the tree, the workbook, the report and the evidence behind each number. |
| `agentic-invoice-skill` | Billing a client: feed it verified hours from the workbook; an estimate here is not authority to bill. |
| `agentic-security-review-skill` | Questions about who may read the exported chats or how they are stored. |
| `ai-usage-ledger` | Local AI-agent usage and cost, a different data source. |

## Parameters (nothing is hard-coded)

**Never write an organization name, domain, person, date, billing number, threshold or brand value into a script.** Every such value lives in `config.json`, `meetings.json`, `tasks.json` (templates in `templates/`) or a script's `PARAMS` block. Ask for any value you do not have; do not silently reuse a previous run's values.

| Parameter (config path) | Meaning | Default / template value |
|---|---|---|
| `org.name`, `org.domain` | label and email domain | ask |
| `org.logo` | optional client logo: a local image file (png, jpg, gif, webp; svg in the report only), shown beside the brand mark in the workbook banner and the report header | none |
| `tree_root`, `output_xlsx` | where the tree and workbook live | ask |
| `period.start`, `period.end`, `period.timezone` | inclusive date range and the operator's zone | ask |
| `me.teams_names`, `me.mail_markers`, `me.draft_prefix`, `me.calendar_subject_prefixes` | how to tell my Teams posts, mail I wrote or drafted, and calendar items I organized | ask |
| `alerts.sender_label` | sender shown for automated mail | ask |
| `billing.min_lapse_min`, `billing.increment_min` | minimum billed per lapse (a Teams session, an email written, a meeting) and the block it rounds up to | ask (template 15 / 15) |
| `billing.email_actual_min` | assumed real minutes per email written | ask (template 5) |
| `billing.session_gap_min`, `billing.session_padding_min` | gap that splits Teams sessions; padding per session | template 20 / 2 |
| `billing.meeting_day_min` | minimum billed for a day with an actual meeting (0 = none) | ask (template 240) |
| `billing.meeting_basis`, `billing.include_unconfirmed` | `Logged` or `Best case`; `Yes`/`No` for unconfirmed items | Logged / No |
| `meetings.held_rule` | `teams_conversation_same_day` (no Teams conversation that day = no meeting) or `none` | ask |
| `meetings.work_group_label`, `meetings.unconfirmed_group_label`, `meetings.labels` | group and status names | template |
| `meetings_file`, `tasks_file` | JSON lists of meeting series and task estimates | templates |
| `branding.preset`, `branding` fields | identity: `neutral`, `completetech`, or explicit name, eyebrow, tagline, contact, logo (local file), accent, footer, font, light/dark tokens | `neutral` |
| `style` fields | font, input color, calendar color scale (minutes), minute unit, report theme `auto`/`light`/`dark` | template |
| `PARAMS` in each browser collector | start date (required), scroll step/pause, waits, text limits, row-skip regex, months back | edit the collector block or set `window.__PARAMS` |
| `build_tree.py` flags | `--start --tz --patterns --placeholder --categories` | see the script header |
| `recalc_excel.ps1` args | `-Path`, `-Cells "Sheet!A1|Sheet!B2:B9"`, `-NoSave` | pass them |

The checked-in JSON files under `templates/` are linked starting points, not generated run inputs. Copy and edit them into a separate run folder as `config.json`, `meetings.json` and `tasks.json`; the generators write the tree, workbook and report to paths in that config. The repository checkout contains generator code and example assets; those optional assets are not installed or copied into the output bundle unless a config explicitly references them. In particular, `assets/logo.png` is used only for the authorized CompleteTech preset, and a client logo must be supplied as a local file.

## Scripts and prerequisites

Use these checked-in entry points from the repository root. Python generators are command-line programs. The browser collectors are snippets to paste into the signed-in Microsoft 365 page's developer console; they are not command-line tools. Their output is text for the page-text transfer, not a URL or network upload.

| Script | Checkout link | Prerequisites and use | Limitations |
|---|---|---|---|
| `build_tree.py` | [scripts/build_tree.py](scripts/build_tree.py) | Python 3.12; redacted line input; writes Markdown by category and date. | Does not collect browser data. Review redaction leftovers before proceeding. |
| `make_workbook.py` | [scripts/make_workbook.py](scripts/make_workbook.py) | Python 3.12 and `openpyxl`; config plus generated tree and optional linked meeting/task JSON files. | Formulas need Excel or LibreOffice recalculation before cached totals are available. |
| `recalc_excel.ps1` | [scripts/recalc_excel.ps1](scripts/recalc_excel.ps1) | Windows PowerShell and desktop Excel; use `-Path` and optional `-Cells`; writes cached formula values unless `-NoSave` is supplied. | Do not recalculate a workbook open with unsaved edits. On other platforms use LibreOffice or report that cached values are unverified. |
| `build_report.py` | [scripts/build_report.py](scripts/build_report.py) | Python 3.12 and `openpyxl`; config and a recalculated workbook. | Reads cached workbook values; it does not recalculate formulas. |
| Outlook, Teams, calendar collectors | [scripts/outlook_collect.js](scripts/outlook_collect.js), [scripts/teams_collect.js](scripts/teams_collect.js), [scripts/teams_meetings.js](scripts/teams_meetings.js), [scripts/calendar_collect.js](scripts/calendar_collect.js) | Operator's own signed-in browser session and explicit consent; set each snippet's `PARAMS` before use. | Page layout, search coverage and visible data limit results; these are browser snippets and require manual review. |

Example commands below use synthetic paths and values. Redact before writing the evidence tree, then recalculate and inspect both tie checks. These commands do not collect live data.

```bash
python scripts/build_tree.py --in synthetic-lines.txt --out ./synthetic-output/example-org \
  --start 2026-01-01 --tz "Etc/UTC"
python scripts/make_workbook.py --config ./synthetic-run/config.json
```

```powershell
# Synthetic workbook; create a new copy if the source might have unsaved edits.
scripts/recalc_excel.ps1 -Path .\synthetic-output\example.xlsx
```

The tie checks are the `Daily Time` cell in column I and the `Day Detail` cell in column K on each sheet's `Check vs ...` row, immediately after its Total row. Their row numbers depend on the date range and evidence count. Read those two cells after recalculation; each must say `ties`. A mismatch means stop and inspect inputs, formulas, and any excluded or unconfirmed items; do not present the totals as verified.

```python
# Synthetic example: inspect cached tie checks after Excel or LibreOffice saved the workbook.
from openpyxl import load_workbook

book = load_workbook("./synthetic-output/example.xlsx", data_only=True, read_only=True)
for sheet_name, label, column in (
    ("Daily Time", "Check vs Time Spent", 9),
    ("Day Detail", "Check vs Daily Time", 11),
):
    sheet = book[sheet_name]
    row = next(r for r in range(1, sheet.max_row + 1) if sheet.cell(r, 1).value == label)
    result = sheet.cell(row, column).value
    print(f"{sheet_name}: {result}")
    assert result == "ties"
book.close()
```

## Troubleshooting

| Symptom | Likely cause | Action |
|---|---|---|
| No evidence appears for a period | Search results or browser page did not expose older items; list views may omit times. | Check the requested range and collector settings, then record any remaining coverage gap in the final report. |
| Workbook total or ties cell is blank | Formulas have not been recalculated or the workbook was not saved after recalculation. | Recalculate with Excel or LibreOffice, save a new output, then inspect both ties cells. |
| Report has empty totals | The workbook contains no cached formula values. | Recalculate and save the workbook, then rerun `build_report.py`. |
| A browser collector no longer finds the expected controls | Microsoft 365 page layout changed or the session lacks access. | Stop, inspect the visible page, adjust only the collector parameters or selectors, and report unavailable evidence. Do not bypass page restrictions. |

When reviewing or extending this skill, inspect scripts for literals (names, dates, minute counts, colors) and move any you find into the config.

## Branding and theme

Resolve identity before rendering. An approved engagement brand takes precedence; preserve the operator's explicit settings and ask about unresolved identity instead of silently applying company branding. Output is **neutral by default**. Use `branding.preset: "completetech"` only for authorized CompleteTech output; it applies the CompleteTech accent, palette, tagline and footer and the local `assets/logo.png`. Do not synthesize a logo, fetch remote artwork or fonts, or move brand assets between repositories; `BRAND_ASSETS.md` governs the marks. See [BRANDING.md](BRANDING.md) for the palette and handoffs. The HTML report themes light and dark from the brand tokens; the workbook uses the light tokens.

## Workflow

1. **Set the rules.** Confirm the parameters above and relay Before You Start. Ask for the period, time zone, the billing rules (minimum per lapse, increment, meeting-day minimum, held-meeting rule), whether recurring unrelated items are personal, and which identity (brand) the output carries.
2. **Gather the evidence.** Collect Outlook mail, Teams chats and (optionally) calendar and meeting cards with the four browser collector snippets listed above; mechanics in [references/browser-collection.md](references/browser-collection.md). Redact, write lines, run `python scripts/build_tree.py --in lines.txt --out <out>/<org> --start <start> --tz "<tz>"`. Line format: `YYYY-MM-DD|HH:MM|category|source|who|text`, where category is staff, related, alerts or teams, and `source` is the chat, the alert type, or "mail".
3. **Decide what counts.** Write `meetings.json` (series and dates; explicit status only where chat or mail proves a cancellation or postponement), `tasks.json` (effort estimates) and `config.json`; rules in [references/meetings-and-billing.md](references/meetings-and-billing.md).
4. **Compute the time.** `python scripts/make_workbook.py --config config.json`; recalculate (`scripts/recalc_excel.ps1` or LibreOffice) and check the Daily Time and Day Detail "ties" cells. Tabs in [references/workbook.md](references/workbook.md): Time Spent, Calendar View, Daily Time and Day Detail come first; the evidence tabs follow.
5. **Present it.** Open the workbook for the operator; `python scripts/build_report.py --config config.json` renders the branded HTML report with From / To date dropdowns (needs the recalculated workbook).
6. **Report** (see the end of this file), including every borderline case that needs the operator's decision.

## Hard rules (learned the hard way)

1. **Never write secrets to disk.** Chats routinely contain passwords, client secrets, API keys and tokens. Redact before writing (`build_tree.py` applies built-in patterns; `--patterns FILE` adds more), read the output for leftovers, tell the operator credentials exist, and never quote them in a reply.
2. **Do not run broad process-kill or cleanup commands** (`taskkill /IM python.exe`, `pkill python`). Never `cd` into a temp folder you intend to delete. Keep scratch files in the scratchpad directory. Edit scripts by exact anchors, not by deleting lines that match a phrase.
3. Do not bypass page restrictions; use the page-text transfer.
4. If a workbook is open in Excel with unsaved changes, never overwrite or recalculate it: write a new version name.
5. Meeting attendance, billing and identity are the operator's decisions. A clean build, a recalculated workbook or a rendered report does not authorize sending, billing or sharing.

## Final report to the operator (short)

Counts per category, folder path, the parameters used (billing rules, held-meeting rule, identity), gaps (months with no results, details not captured), chats and meetings excluded and why, borderline cases needing a decision, any credentials found (never repeat them), and anything unverified (for example sender classification from display names). Review the actual output for clipping, contrast, placeholders and factual accuracy before approved use.
