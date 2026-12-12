# What existing tools cover

Review date 2026-12-12. We searched GitHub repositories for `xlsx csv roundtrip audit`, `xlsx csv diff`, `excel csv leading zeros` and `csv excel corruption`, then checked the tools and documentation below. This is a scoped review of published workflows.

Our test question was narrow. Given **an original workbook, its exact CSV export and a workbook actually saved after importing that CSV**, can I select a stable key and a few sensitive columns and get separate findings for the source, export and import? In particular, if an ID changed in the CSV and was restored in the returned workbook, both transitions should still be visible.

| Tool | Documented workflow | What remains for this question |
| --- | --- | --- |
| [csv-autopsy](https://github.com/johnmikel/csv-autopsy) | Infers spreadsheet damage from patterns in a CSV and can repair some cases. | A pattern in one file cannot establish which of two handoffs changed a particular row. |
| [CellSteady](https://github.com/sutinah12-hash/cellsteady) | Shows likely conversions in a CSV and exports an XLSX with selected types. | The resulting workbook is created by the tool. Here the third file is evidence from the user's own importer. |
| [csv-diff](https://github.com/simonw/csv-diff) | Compares two CSV or JSON inputs by a key and offers JSON output. | Exporting both workbooks to use a text comparator can hide the difference between numeric and text identifiers. |
| [daff](https://github.com/paulfitz/daff) | Aligns tables by identity, produces diffs and merges changes from a common parent. | In this workflow the CSV is an intermediate observation. The two workbooks are successive states, not parallel edits. |
| [csvkit in2csv](https://csvkit.readthedocs.io/en/latest/scripts/in2csv.html) | Converts tabular inputs including XLSX to CSV with sheet and inference options. | Running another converter would replace the very export we need to inspect. |
| [ExportContract](https://github.com/cobalt-otter/export-contract) | Compares CSV and JSON outputs with independently specified expected records, units, precision and a verdict. | There is no expected-record manifest here. Cell Transit reads XLSX storage types on both sides of one CSV and cannot validate business truth. |

[Excel's import settings](https://support.microsoft.com/en-us/excel/data-import-and-analysis-options-in-excel) can change leading zeros, long numbers and date-like strings. These settings explain why the actual returned file matters. [Microsoft's guidance](https://support.microsoft.com/en-us/excel/keeping-leading-zeros-and-large-numbers) also distinguishes a display format from stored text. A numeric ID in the source warrants review even when all visible digits agree. It cannot prove which digits were entered earlier.

The reviewed workflows leave room for a small offline audit of the two observed transitions. Cell Transit does not predict what a particular spreadsheet program will do, edit any input, repair identifiers or compare unrelated columns.

**中文摘要**　同一条记录沿着原工作簿、实际导出的 CSV、实际回存的工作簿依次流转。现有工具能推测单份文件的风险、预防自动转换、比较两表或核对独立预期。本工具保留中间证据，按稳定主键判断哪一步出现了可观察的变化。源头只有风险证据时，不能断定已经丢了哪几位。
