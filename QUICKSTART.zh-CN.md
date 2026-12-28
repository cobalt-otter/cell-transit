# Cell Transit 简体中文快速入门

学号从 `00127` 变成 `127`，是导出时就变了，还是重新导入时才变？准备三份文件，用一个独立的行主键把同一条记录对齐，就能分两步核查。

[English quick start](README.md) · [相近工具与适用范围](PRIOR-ART.md) · [实测记录](VERIFICATION.md)

## 先跑一组合成数据

下载仓库并解压，在含 `requirements.txt` 的目录打开终端。使用 Python 3.9 或更高版本，建议使用仍在维护的版本。首次安装依赖通常需要联网，之后核查完全离线，无需安装 Excel 或登录账号。

**macOS / Linux**

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
```

**Windows 命令提示符（cmd）**

```bat
py -3 -m venv .venv
.venv\Scripts\activate.bat
python -m pip install -r requirements.txt
```

装好依赖后，直接运行一条命令即可试用，无需提供文件。

```sh
python -m cell_transit --demo --html review.html
```

打开 `review.html`，应看到导出和导入各两项变化。这是刻意设计的结果，显示 `REVIEW`、退出码 1 表示演示成功。临时样例会自动清理。只看终端结果可省略 `--html review.html`。运行 `python -m cell_transit` 查看帮助。演示模式只能配合 `--html`、`--json` 和 `--show-values`。

## 保留样例并手动核查

想逐个查看源文件时，在新目录生成虚构样例。若已有 `demo`，可跳过生成步骤，或用 `python examples/make_demo.py demo2` 并相应替换路径。

```sh
python examples/make_demo.py
python -m cell_transit demo/source.xlsx demo/clean.csv demo/clean.xlsx --key ticket --id student --width student=5 --id badge --date day --blank note
```

第一组只有行序变化，应显示 `PASS`，退出码 0。接着生成一份可以双击打开的离线报告。

```sh
python -m cell_transit demo/source.xlsx demo/changed.csv demo/changed.xlsx --key ticket --id student --width student=5 --id badge --date day --blank note --html changed.html
```

应显示 `REVIEW`，退出码 1。打开 `changed.html`，找到 **2 / 3 / 2**。这是原工作簿第 2 行、CSV 第 3 条记录和回存工作簿第 2 行，包含表头。CSV 中带引号的多行文本仍算一条记录。

| 阶段 | 样例中发生的事 | 去哪里核对 |
| --- | --- | --- |
| 原文件 | 本组没有源头风险 | 若有数字型学号，先核对权威名册，显示为五位可能只是格式补零 |
| 导出 | 学号少了两个零，空备注变成一个空格 | 用纯文本编辑器查看保存的 CSV 副本 |
| 导入 | 长编号末位改变，3 月 4 日变成 4 月 3 日 | 检查导入时编号列的文本类型和日期地区设置 |

再把原表换成 `demo/numeric-source.xlsx`，搭配 `demo/clean.csv` 和 `demo/clean.xlsx`。原表里学号实际存为数字 `127`，只是显示成五位。报告会标出源头的数字类型、长度不符，以及导出时文本表示发生变化。单凭这三份文件无法还原更早录入的数字。

## 换成自己的表

保存同一批数据的原始 XLSX、实际导出的 CSV 和实际导入后另存的 XLSX。不要用重新导出的 CSV 替代中间文件。三份表的列序和行序可以不同。以下命令假设三份表有相同的中文列名。

```sh
python -m cell_transit 原表.xlsx 交换.csv 回存.xlsx --key 流水号 --id 学号 --width 学号=5 --id 长编号 --date 登记日 --blank 备注 --html 核查.html
```

- 主键要独立、非空、唯一。正要核查的学号不能兼作主键。文本 `007` 与 `7` 不同，数值型主键只接受不超过 15 位的整数。键变更会分别列出消失和新增，工具不会按行号猜配。
- 用 `--id` 核对原文和存储类型。可用 `--width` 指定源表中非空编号的字符数。用 `--date` 核对真实日期或 `YYYY-MM-DD` 文本。即使日期相同，工作簿中的日期与文本类型互换也会提示。不会猜测斜杠日期的日月次序。
- `--blank` 只区分空、纯空白字符、有内容。备注从一段文字换成另一段文字仍会通过。缺值与空字符串算同一类。编号和日期也核对空白状态。
- 有多张工作表时，分别指定 `--source-sheet "原始名册"` 和 `--returned-sheet "导入结果"`。表头必须在第一行，名称按原文精确匹配。XLSX 行尾只有格式的空单元格不计入表宽，表头中间仍不得留空。公式、错误单元格、重复键和缺列会中止相应核查，退出码 2。
- CSV 使用 UTF-8 和逗号，允许 BOM。单文件上限 16 MiB、256 列、50,000 条数据行，含表头的网格最多 2,000,000 格。其他限制见 [README](README.md#input-boundaries)。

## 留下可复查的证据

默认隐藏主键值、单元格内容和文件路径，仍会显示指定的列名、工作表名、行号、类型和计数。`--show-values` 会把主键值和原值写进终端及所选报告，使用前注意隐私。HTML 只写新文件，重跑时请换名。加 `--json` 可输出稳定的结构化结果，计数覆盖全部发现，最多展示 200 条明细。建议把三份快照、命令和报告一起保存在私有目录。

退出码 0 只表示所选规则通过。退出码 1 表示有待复核的风险或变化。退出码 2 表示无法完成核查，应先处理输入或输出问题。


1.1.0 补充：可加 `--csv 新文件.csv` 导出审核样本明细 CSV（默认不含主键与单元格原值，加 `--show-values` 才包含；防表格公式注入且不覆盖已有文件）。JSON 新增 `counts_by_code` 按问题代码统计全部发现数量（不受 200 条样本上限截断），`samples_truncated` 标明样本是否被截断。
