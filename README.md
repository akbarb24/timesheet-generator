# Timesheet Report Generator

Generates a Monthly Timesheet `.docx` from a folder of Weekly Status Report `.docx` files.

## Install

```bash
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
```

## Usage

```bash
./.venv/bin/python generate_timesheet.py --period 2026-08
```

This generates the timesheet for **10 Aug – 9 Sep 2026** using:

- weekly reports from `./weekly-reports/` (files named `DKatalis_PHBank_WeeklyStatusReport_yyyyMMdd.docx`)
- the template at `./templates/timesheet_template.docx`
- writing the result to `./output/Monthly_Timesheet_10_Aug_to_09_Sep_26.docx`

### Options

| Flag | Default | Description |
|---|---|---|
| `--period YYYY-MM` | — | Required (unless `--start`/`--end` given). Period runs 10th of the month to the 9th of the next. |
| `--start` / `--end` | — | Explicit period override, `YYYY-MM-DD` |
| `--weekly` | `./weekly-reports` | Folder with weekly report `.docx` files |
| `--template` | `./templates/timesheet_template.docx` | Template file |
| `--out` | `./output` | Output folder |
| `--members` | — | Comma-separated names to lock the roster & order (overrides auto-detection) |
| `--recursive` | off | Scan `--weekly` folder recursively |
| `-v` / `--verbose` | off | Print per-file parsing detail |

### Example output

```
Periode : 10 Aug 2026 – 9 Sep 2026 (31 hari)
File weekly terpakai: 4
  ✓ 20260817 (10–14 Aug)
  ✓ 20260824 (17–21 Aug)
  ✓ 20260831 (24–28 Aug)
  ✓ 20260907 (31 Aug–4 Sep)
  ⚠ Minggu 7–9 Sep belum ada weekly report → 3 hari jadi N/A

Nowo Adi Suryo             : 144h  (20 hari kerja, 11 hari N/A)
Enjang Akbar Binaji        : 144h  (20 hari kerja, 11 hari N/A)
I Made Budi Dharma Wipraja : 136h  (20 hari kerja, 11 hari N/A)

Output: output/Monthly_Timesheet_10_Aug_to_09_Sep_26.docx
```

Exit code is `0` even when some weeks are missing (dates without a matching weekly
report become gray N/A rows with 0 hours) — that's expected. Exit code `1` means the
template is missing, no weekly report files were found, or no data could be parsed at all.

## Tests

```bash
./.venv/bin/python -m pytest tests/ -q
```

## How it works

- `timesheet/period.py` — resolves `YYYY-MM` into a 10th-to-9th date range and formats dates/filenames.
- `timesheet/weekly_parser.py` — reads the "Planned Tasks Accomplished" section of a weekly report into `{person: {date: DayEntry}}`.
- `generate_timesheet.py` — discovers weekly report files by filename date, parses them, merges per-person/per-date data (newer file wins on conflicts), and drives the renderer.
- `timesheet/renderer.py` — opens `templates/timesheet_template.docx`, clones its existing per-person block (heading + Date/Task/Effort table) once per detected team member, and fills in dates/tasks/hours by manipulating the underlying OOXML directly — so borders, shading, column widths and bullet/number formatting are preserved exactly as in the template.
