# Cell Transit

**Find the handoff where a spreadsheet value changed.** Compare the original XLSX, the exact CSV that left it, and the XLSX saved by the receiving application. Select a stable key and just the columns you care about. Works offline after installation.

**[简体中文快速入门](QUICKSTART.zh-CN.md)** · [Prior art](PRIOR-ART.md) · [Test evidence](VERIFICATION.md) · [MITNC-1.0](LICENSE)

| Original XLSX | Actual CSV | Returned XLSX | Evidence |
| --- | --- | --- | --- |
| Text `00127` | `127` | Text `127` | Leading zeros disappeared at export. |
| Text `826491035270146213` | `826491035270146213` | Number `826491035270146000` | The long ID changed at import. |
| Number `127` displayed as `00127` | `00127` | Text `00127` | The source already relied on formatting. Verify the original ID against an authoritative record. |

A matching pair of workbooks can hide a damaged CSV. Cell Transit checks each transition independently. It reports stored values and types, never guesses missing digits and never writes back to the inputs.

## Quick start

Download and extract the repository, then open a terminal in the folder containing `requirements.txt`. Use a current Python 3 (3.9 minimum). No Excel installation, service, account or API key is needed. Package installation normally needs network access once.

**macOS or Linux**

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
```

**Windows Command Prompt**

```bat
py -3 -m venv .venv
.venv\Scripts\activate.bat
python -m pip install -r requirements.txt
```

**Try one command after setup.** No personal files are required.

```sh
python -m cell_transit --demo --html review.html
```

Open `review.html`. Expect **REVIEW** and exit 1. Two changes occur at export and two at import. The demo creates temporary synthetic inputs and cleans them up after the check. Run `python -m cell_transit --demo` for terminal output only, or `python -m cell_transit` for help. The demo accepts only `--html`, `--json` and `--show-values` as additional options.

### Keep the sample files

To inspect the three files yourself, generate fictional records and try a clean handoff. The generator requires a fresh directory.

```sh
python examples/make_demo.py
python -m cell_transit demo/source.xlsx demo/clean.csv demo/clean.xlsx --key ticket --id student --width student=5 --id badge --date day --blank note
```

Expect `PASS` and exit 0 even though the rows moved. Now try a damaged handoff.

```sh
python -m cell_transit demo/source.xlsx demo/changed.csv demo/changed.xlsx --key ticket --id student --width student=5 --id badge --date day --blank note --html changed.html
```

Expect exit 1. Open `changed.html` locally. Row **2 / 3 / 2** identifies the same record in all three files. The student ID and blank note changed at export. The badge number and calendar day changed at import. Repeat with another HTML name or omit `--html` to print only.

## Audit a real handoff

1. Keep three unmodified snapshots of the same batch. Preserve the actual intermediate CSV before anybody saves over it. Save a new workbook after importing it through the application under test.
2. Choose an independent stable key such as `ticket`. If the student ID is under test, use a different key. Match column names exactly, including case and spacing. Quote names with spaces.
3. Replace the paths and column names in the command. Use `--source-sheet "Roster"` and `--returned-sheet "Imported"` when the workbooks contain multiple worksheets. Repeat any check flag for additional columns. Give each column one role.
4. Check source risks against the original register, export findings against the preserved CSV and import findings against the receiving application's import settings. Avoid opening the only CSV copy in a spreadsheet to inspect raw text.

| Option | Rule |
| --- | --- |
| `--key ticket` | Match by exact text or the decimal form of a workbook integer up to 15 digits, excluding sign. Text `007` stays distinct from `7`. Missing and added keys are separate findings. No positional or approximate matches. |
| `--id student` | Compare identifier text exactly. Flag numeric storage, even if the visible digits match. Long integer identifiers have at least 16 digits. |
| `--width student=5` | Check the length of a nonblank source ID in characters. A mismatch proves only that the supplied width rule failed. Later spelling changes are checked independently. |
| `--date day` | Accept a workbook date, a midnight datetime or valid `YYYY-MM-DD` text. Flag locale-dependent dates, non-midnight times and day changes. When the same day survives in all three files, a change between text and a true workbook date is an import finding comparing the two workbook types. |
| `--blank note` | Compare only empty, whitespace-only and present. Two different nonblank notes pass. Empty fields and empty strings share one state. The same state checks also run on IDs and dates. |

## Output and privacy

| Exit | Result | What to do |
| ---: | --- | --- |
| 0 | `pass` | Selected checks passed. This cannot establish that the source was correct or the files came from the same operation. |
| 1 | `review` | Inspect the reported rows. A finding can be an intentional conversion. |
| 2 | `invalid` | Fix the input, arguments, dependencies or report destination and rerun. |

- `--json` prints a deterministic report with the rules, full counts by stage, row counts and up to 200 findings shared across affected stages. With this flag, invalid arguments also return one JSON error on stdout and exit 2. A header is row 1. CSV numbers count logical records, including a quoted multiline record as one.
- `--html NEW.html` also writes a standalone bilingual report with no scripts or remote assets. It refuses to overwrite any existing file. For a repeatable audit, retain all three inputs and the exact command with the report.
- Default reports omit paths, key values and cell contents. They include requested column and sheet names, positions, types and counts. **`--show-values` exposes keys and values** in every selected output, including terminal logs. Keep reports in a private folder.
- `python -m cell_transit --help` lists all options. `python -m unittest discover -s tests -v` runs the synthetic suite.

## Input boundaries

Use simple, unmerged tables starting on row 1 with unique text headers. Supply unencrypted XLSX and UTF-8 comma-delimited CSV, optionally with a BOM. Trailing XLSX cells containing only formatting do not extend the table. Gaps inside the header still fail. CSV rows must match the header width. Completely empty rows are ignored. A nonempty row must have a unique, nonblank key. At least one table must contain data. Formulas and error cells in headers, keys or checked columns stop the audit. Workbooks are opened read-only with external links disabled.

Each input is limited to 16 MiB, 256 columns, 50,000 data rows including gaps, and a 2,000,000-cell grid including the header. XLSX archives are limited to 2,000 entries and 96 MiB expanded. CSV fields and inspected text cells are limited to 32,767 characters. Use trusted files within these bounds. This tool is not a sandbox for arbitrary hostile documents.

We use [openpyxl](https://pypi.org/project/openpyxl/) for workbook types, styles and [date systems](https://openpyxl.readthedocs.io/en/stable/datetime.html). A second streaming read with [defusedxml](https://pypi.org/project/defusedxml/) preserves decimal number tokens before comparison. The pinned openpyxl version exposes the internal worksheet stream via `_get_source()`. Retest before upgrading. Excel's ambiguous 1900-02-28 serial date is rejected. Use ISO text for historical dates. Display formatting, formulas, timezone conversions, workbook layout and unrelated fields are outside the audit.

本分支中本项目有权授权的原创材料使用 [MITNC-1.0](LICENSE)。已发布的旧版、第三方组件和单独标注许可的快照，均保留各自的原许可。


## Sample CSV and code counts (1.1.0)

Pass `--csv NEW.csv` to also write the bounded finding samples (`sample_limit`, default 200) as a BOM-prefixed CSV with exclusive creation. Like JSON/HTML, key and cell values are omitted unless `--show-values` is set; string fields are guarded against spreadsheet formula injection. JSON reports add `counts_by_code`, `sample_limit` and `samples_truncated` without removing prior fields. Exit codes remain `0` pass, `1` review and `2` invalid input/output.
