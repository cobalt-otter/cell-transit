"""Pure, deterministic renderers. No scripts, fetches, fonts or timestamps."""
import json
import unicodedata
from html import escape

STAGES = {
    "source": ("Source risks", "源文件风险", "Check the stored cell against the original register."),
    "export": ("At export", "导出变化", "Inspect the exact CSV in a plain-text editor."),
    "import": ("At import", "导入变化", "Check the column type and locale used to load the CSV."),
}
CODES = {
    "numeric_id": ("ID stored as a number", "编号已存为数字"),
    "long_numeric_id": ("Long ID stored as a number", "长编号已有精度风险"),
    "id_width_mismatch": ("ID width differs from rule", "编号长度不符"),
    "invalid_id": ("Unexpected ID type", "编号类型异常"),
    "invalid_date": ("Date is not a calendar day or ISO text", "日期无法按规则确认"),
    "time_present": ("Time or duration in a date field", "日期含时间或时长"),
    "missing_key": ("Row key disappeared", "主键消失"),
    "added_key": ("New row key", "新增主键"),
    "blank_state_changed": ("Blank state changed", "空白状态改变"),
    "leading_zero_loss": ("Leading zeros lost", "前导零丢失"),
    "long_id_changed": ("Long ID changed", "长编号改变"),
    "id_changed": ("ID changed", "编号改变"),
    "id_became_number": ("Text ID became numeric", "文本编号转为数字"),
    "date_changed": ("Date representation or day changed", "日期表示或日期值改变"),
    "date_type_changed": ("Workbook date type changed", "工作簿日期类型改变"),
    "value_type_changed": ("Text cell storage type changed", "文本列单元格类型改变"),
    "text_changed": ("Text value changed", "文本内容改变"),
}


def _label(value):
    """Quote strings so blanks and newlines are visible. Escape terminal and bidi controls."""
    if value is None:
        return "∅"
    text = json.dumps(value, ensure_ascii=False)
    return "".join(
        ascii(ch)[1:-1] if unicodedata.category(ch) in {"Cc", "Cf", "Cs", "Zl", "Zp"} else ch
        for ch in text
    )


def _rules(report):
    r = report["rules"]
    yield "Key " + _label(r["key"])
    for category, label in (("ids", "ID"), ("dates", "Date"), ("blanks", "Blank")):
        for name in r[category]:
            width = r["widths"].get(name)
            yield f"{label} {_label(name)}" + (f" × {width}" if width else "")
    for name in r.get("texts", ()):
        yield f"Text {_label(name)}"
    for field, name in (("source_sheet", "Source sheet"), ("returned_sheet", "Returned sheet")):
        if r[field] is not None:
            yield name + " " + _label(r[field])


def _rows(item):
    return " / ".join(str(item[k + "_row"] or "—") for k in ("source", "csv", "returned"))


def _types(item):
    if item["stage"] == "source":
        return item["after_type"]
    return item["before_type"] + " → " + item["after_type"]


def _values(item):
    if item["stage"] == "source":
        return _label(item["after"])
    return _label(item["before"]) + " → " + _label(item["after"])


def _notice(report):
    if report["values_included"]:
        return "Private data included · 含主键和原值，请妥善保管"
    return "Keys and cell values hidden · 已隐藏主键值和单元格内容"


def text_report(report):
    rows = report["rows"]
    lines = [
        f"Cell Transit {report['version']}  |  {report['status'].upper()}  |  "
        f"{report['issue_count']} findings",
        f"Rows   XLSX {rows['source']}  →  CSV {rows['csv']}  →  XLSX {rows['returned']}",
        " · ".join(_rules(report)),
        _notice(report),
        " · ".join(f"{s} {n}" for s, n in report["counts"].items()),
    ]
    if report["issues"]:
        lines.append("Rows below follow source / CSV record / returned, including headers.")
        for item in report["issues"]:
            detail = f"{item['stage']:6}  {_rows(item)}  {_label(item['column'])}  "
            detail += f"{item['code']}  ({_types(item)})"
            if report["values_included"]:
                detail += f"  key={_label(item['key'])}  {_values(item)}"
            lines.append(detail)
        if report["issue_count"] > len(report["issues"]):
            lines.append(f"Showing {len(report['issues'])} of {report['issue_count']} findings.")
    return "\n".join(lines)


STYLE = """
*{box-sizing:border-box}
body{margin:0;background:#f4f5f0;color:#193630;font:16px/1.55 system-ui,sans-serif}
main{max-width:1120px;padding:38px 5% 56px;margin:auto}
header,footer,.summary,.stages{display:flex;gap:16px;justify-content:space-between;flex-wrap:wrap}
header{align-items:center;border-bottom:1px solid #adc0b6;padding-bottom:18px}
.brand{font-size:20px;letter-spacing:-.5px;font-weight:750}
mark{color:#07553c;background:#d5ecd9;border-radius:5px;font-weight:700;padding:5px 12px}
.review mark,.flag{background:#f9e3c6;color:#814206}
h1{font-size:clamp(30px,5vw,52px);letter-spacing:-.04em;line-height:1.12;margin:.75em 0 .35em}
h2{font-size:21px;margin:28px 0 10px;letter-spacing:-.02em}
p{margin:8px 0 14px}
small,footer,.muted{font-size:14px;color:#466058}
.stages{margin:25px 0 16px}
article{flex:1 1 190px;background:white;border-top:4px solid #38705b;padding:16px;border-radius:4px}
article.hit{border-color:#bd6a16}
article b{display:block;font-size:32px;line-height:1.4;font-variant-numeric:tabular-nums}
article small{display:block;margin-top:4px}
.scope{display:flex;gap:6px;flex-wrap:wrap}
.scope span{font-size:14px;background:#e4ebe5;padding:3px 8px;border-radius:4px;overflow-wrap:anywhere}
.panel{overflow:auto;background:white;border-radius:5px}
table{border-collapse:collapse;width:100%;text-align:left;font-size:15px}
td,th{vertical-align:top;border-bottom:1px solid #dee4de;padding:13px}
th{background:#244e44;color:white;font-size:13px}
td{min-width:95px;max-width:280px;overflow-wrap:anywhere}
td small{display:block;font-size:13px}
code,bdi{white-space:pre-wrap;font:14px/1.45 ui-monospace,monospace}
footer{border-top:1px solid #adc0b6;padding-top:16px;margin-top:28px}
@media print{body{background:white}main{padding:0}.panel{overflow:visible}tr{break-inside:avoid}
td,th,code,bdi{font-size:10px;min-width:0;padding:5px}th{color:#16342e;background:#eee}}
"""


def html_report(report):
    counts, rows = report["counts"], report["rows"]
    total, shown = report["issue_count"], len(report["issues"])
    private = report["values_included"]
    title = f"{total} finding{'s' if total != 1 else ''} to review" if total else "Selected checks passed"
    cards = "".join(
        f'<article class="{"hit" if counts[k] else ""}">{en} · {zh}<b>{counts[k]}</b>'
        f'<small>{advice}</small></article>' for k, (en, zh, advice) in STAGES.items()
    )
    scope = "".join(f"<span>{escape(rule)}</span>" for rule in _rules(report))
    parts = [f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Cell Transit · {title}</title><style>{STYLE}</style></head>
<body class="{report['status']}"><main>
<header><span class="brand">Cell Transit · 表格交接核查</span>
<mark>{'REVIEW · 复核' if total else 'PASS · 通过'}</mark></header>
<h1>{title}</h1>
<div class="summary"><span>Source XLSX &nbsp; {rows['source']} rows &nbsp; → &nbsp;
CSV &nbsp; {rows['csv']} &nbsp; → &nbsp; Returned XLSX &nbsp; {rows['returned']}</span>
<small class="{'flag' if private else ''}">{_notice(report)}</small></div>
<div class="stages">{cards}</div>
<div class="scope">{scope}</div>"""]
    if shown:
        extra = "<th>Key · 主键</th><th>Values · 原值与现值</th>" if private else ""
        parts.append(f"""<h2>Evidence · 核查明细 &nbsp; {shown} / {total}</h2>
<p class="muted">Rows follow source / CSV record / returned. Header = 1. A dash marks an absent row.<br>
行号按原表、CSV 逻辑记录、回存表排列，表头计为第 1 行。横线表示缺少该主键。</p>
<div class="panel" tabindex="0" role="region" aria-label="Findings"><table><thead><tr>
<th>Stage · 阶段</th><th>Rows · 行号</th><th>Column · 列名</th><th>Finding · 现象</th>
<th>Type · 类型</th>{extra}</tr></thead><tbody>""")
        for item in report["issues"]:
            stage, zh, _ = STAGES[item["stage"]]
            reason, translation = CODES[item["code"]]
            parts.append(
                f"<tr><td>{stage}<small>{zh}</small></td><td>{_rows(item)}</td>"
                f"<td><bdi>{escape(_label(item['column']))}</bdi></td>"
                f"<td>{reason}<small>{translation}</small></td><td>{_types(item)}</td>"
            )
            if private:
                parts.append(f"<td><bdi>{escape(_label(item['key']))}</bdi></td>"
                             f"<td><bdi>{escape(_values(item))}</bdi></td>")
            parts.append("</tr>")
        parts.append("</tbody></table></div>")
    parts.append(f"""<h2>How to read this · 如何解读</h2>
<p>Source risks describe stored cells. They cannot establish earlier digits. Export and import
findings mark observed transitions. A date type change compares both workbooks.</p>
<p lang="zh-CN">源文件风险只说明当前存储状态，无法还原此前的数字。导出和导入分别核查相邻两份文件。
日期类型变化对照两次工作簿存储类型。通过仅适用于上方列出的检查。</p>
<footer><span>Cell Transit {report['version']}</span><span>Offline report · 本地离线报告</span></footer>
</main></body></html>""")
    return "\n".join(parts) + "\n"
