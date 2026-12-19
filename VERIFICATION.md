# Reproduce the audit

## CLI update · 2026-12-12

Compared with local commit `e59ddbf38b8794a4acd5ef8ea1464a2c07fd84c0` using the same synthetic data and Python 3.12.16 on macOS arm64. The seven new [first-run tests](tests/test_first_run.py) failed against that baseline and passed after the CLI update. All 35 tests passed in the updated checkout.

| Command following `python -m cell_transit` | Baseline | Updated |
| --- | --- | --- |
| No arguments | Usage error, exit 2 | Help with two examples, exit 0 |
| `--demo --json --html review.html` | Missing required arguments, exit 2 | Four findings, exit 1, temporary inputs cleaned up |
| `--json` without files | Usage on stderr, exit 2 | One JSON error on stdout, exit 2 |

The demo and the original explicit changed-file command below produced byte-identical JSON and HTML. HTML SHA-256 was `7f35987c1983975989ad4de1938c43e8aef8acb4ecb07b2ad8e61c6bc95e169f`. The audit engine, report format and version field did not change.

**Limits of this check.** The full updated suite ran only on macOS with Python 3.12.16. No GUI, keyboard, narrow-screen, Windows, Linux or remote CI validation was performed for this update. No performance change is claimed. A 10,000-row, 10-column clean baseline run passed in 8.69 CPU seconds and 126.23 elapsed seconds during heavy concurrent load. This is one baseline observation.

At that revision, extra styled blank cells could trigger header or width errors. The current reader ignores trailing formatting-only cells within the column limit. ISO suffix and fractional-midnight checks now apply only to headers, keys and checked columns. Workbook parsing errors can still stop the audit anywhere in the sheet. Malformed workbook cells with contradictory value representations may pass. Use clean input snapshots. If an HTML write is interrupted, discard any partial file and retry with a new name.

## Original baseline

Local check on 2026-12-12, macOS 27.2.1 arm64. Python 3.9.6, 3.12.16 and 3.15.2 each passed 28 tests with the pinned dependencies. [Engine tests](tests/test_engine.py) exercise the readers and stage attribution. [CLI tests](tests/test_cli.py) launch the public commands in subprocesses, including paths with spaces and Chinese characters.

```sh
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python examples/make_demo.py
python -m cell_transit demo/source.xlsx demo/changed.csv demo/changed.xlsx --key ticket --id student --width student=5 --id badge --date day --blank note --json
```

The final command intentionally exits 1. For the other checks, substitute the filenames below under `demo/`. Use the same flags unless stated otherwise.

| Original | CSV | Returned | Exit | Source / export / import findings |
| --- | --- | --- | ---: | --- |
| source.xlsx | clean.csv | clean.xlsx | 0 | 0 / 0 / 0 despite reordering |
| numeric-source.xlsx | clean.csv | clean.xlsx | 0 | 0 / 0 / 0 with only `--key ticket --date day --json` |
| source.xlsx | changed.csv | changed.xlsx | 1 | 0 / 2 / 2 |
| numeric-source.xlsx | clean.csv | clean.xlsx | 1 | 2 / 1 / 0 with all rules |
| source.xlsx | changed.csv | clean.xlsx | 1 | 0 / 2 / 2 even though the workbook values agree |
| source.xlsx | duplicate.csv | clean.xlsx | 2 | CSV record 3 duplicates the key of record 2 |

The changed case yielded these rows through the text CLI.

```text
export  2 / 3 / 2  "student"  leading_zero_loss  (text → text)
export  2 / 3 / 2  "note"  blank_state_changed  (empty → whitespace)
import  2 / 3 / 2  "badge"  long_id_changed  (text → number)
import  2 / 3 / 2  "day"  date_changed  (text → date)
```

SHA-256 of raw UTF-8 stdout including the final LF from the JSON command above was `8dada204228b60c5bd26a80ee88825beca79febb6a1e584c384c137c73435477`. Two identical invocations also produced byte-identical HTML and JSON with unchanged input digests. With `--show-values`, the returned numeric ID read from XML token `8.26491035270146e+17` was `826491035270146000`. Converting it through a binary float to an integer would incorrectly display an ending of `048`.

The suite covers stale dimensions, differing workbook date systems, ISO suffixes, fractional serial days, malformed archives, invalid CSV, duplicate headers, formula cells, redaction, HTML escaping, output collisions, symlinks on POSIX, bounded diagnostics and changed keys. A source numeric ID is a risk, not proof of its history.

[CI configuration](.github/workflows/check.yml) targets Linux, macOS and Windows on Python 3.11 and 3.14. See [Actions](https://github.com/cobalt-otter/cell-transit/actions) for actual remote results. All fixtures are synthetic. These checks do not exercise a native Excel or LibreOffice session.
