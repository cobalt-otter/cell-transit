"""Attribute observed changes only to the directly observed transition."""

import re
from collections import Counter
from datetime import date
from itertools import islice, zip_longest

from .inputs import AuditError, MISSING, read_table

SAMPLE_LIMIT = 200
BLANKS = ("empty", "whitespace")


def _columns(key, ids, dates, blanks, widths, texts=()):
    columns = [key, *ids, *dates, *blanks, *texts]
    if len(columns) < 2 or any(not isinstance(c, str) or not c.strip() for c in columns):
        raise AuditError("configuration: specify a key and at least one nonblank column name.")
    if len(set(columns)) != len(columns):
        raise AuditError("configuration: use separate columns for the key and each check.")
    if any(c not in ids or type(n) is not int or n <= 0 for c, n in widths.items()):
        raise AuditError("configuration: specify positive integer widths for ID columns only.")
    return columns, ["id"] * len(ids) + ["date"] * len(dates) + ["blank"] * len(blanks) + ["text"] * len(texts)


def _date_risk(value):
    if value.kind == "date":
        return None
    if value.kind in ("datetime", "time", "duration"):
        return "time_present"
    if value.kind == "text" and re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value.text):
        try:
            date.fromisoformat(value.text)
            return None
        except ValueError:
            pass
    return "invalid_date"


def _long_digits(text):
    return bool(re.fullmatch(r"-?[0-9]{16,}", text))


def _risks(value, role, width):
    if value.kind in BLANKS:
        return
    if role == "id":
        if value.kind == "number":
            yield "long_numeric_id" if _long_digits(value.text) else "numeric_id"
        elif value.kind != "text":
            yield "invalid_id"
        if width and len(value.text) != width:
            yield "id_width_mismatch"
    elif role == "date":
        risk = _date_risk(value)
        if risk:
            yield risk


def _id_change(before, after):
    if after.kind not in ("text", "number"):
        return "invalid_id"
    if before.text != after.text:
        if (re.fullmatch(r"0[0-9]+", before.text)
                and re.fullmatch(r"[0-9]+", after.text)
                and len(after.text) < len(before.text)
                and before.text.lstrip("0") == after.text.lstrip("0")):
            return "leading_zero_loss"
        if _long_digits(before.text) or _long_digits(after.text):
            return "long_id_changed"
        return "id_changed"
    if after.kind == "number":
        return "id_became_number"
    return None


def _change(before, after, role, original):
    if before.kind in BLANKS or after.kind in BLANKS:
        return "blank_state_changed" if before.kind != after.kind else None
    if role == "id":
        return _id_change(before, after)
    if role == "date":
        if before != after:
            risk = _date_risk(after)
            if risk:
                return risk
            if before.text != after.text:
                return "date_changed"
        # Only the two spreadsheets can establish a change in storage type.
        if (original and original.kind in ("date", "text")
                and original.text == before.text == after.text
                and original.kind != after.kind and not _date_risk(original)):
            return "date_type_changed"
    elif role == "text":
        if before.kind != after.kind:
            return "value_type_changed"
        if before.text != after.text:
            return "text_changed"
    return None


class _Findings:
    """Keep bounded samples for each stage, even if the first stage overflows."""

    def __init__(self, tables, show_values):
        self.tables = tables
        self.show_values = show_values
        self.samples = {s: [] for s in ("source", "export", "import")}
        self.counts = dict.fromkeys(self.samples, 0)
        self.code_counts = Counter()

    def add(self, stage, code, key, column, before, after):
        self.counts[stage] += 1
        self.code_counts[code] += 1
        if len(self.samples[stage]) >= SAMPLE_LIMIT:
            return
        item = {"stage": stage, "code": code, "column": column,
                "before_type": before.kind, "after_type": after.kind}
        for name, table in self.tables.items():
            row = table.get(key)
            item[name + "_row"] = row.number if row else None
        if self.show_values:
            item.update(key=key, before=before.text, after=after.text)
        self.samples[stage].append(item)

    def result(self):
        # Allocate the sample budget evenly, then display in stage order.
        slots = (item["stage"] for group in zip_longest(*self.samples.values())
                 for item in group if item)
        quotas = Counter(islice(slots, SAMPLE_LIMIT))
        issues = [item for stage, sample in self.samples.items() for item in sample[:quotas[stage]]]
        total = sum(self.counts.values())
        return {
            "status": "review" if total else "pass",
            "rows": {name: len(table) for name, table in self.tables.items()},
            "counts": self.counts,
            "counts_by_code": dict(sorted(self.code_counts.items())),
            "issue_count": total,
            "sample_limit": SAMPLE_LIMIT,
            "samples_truncated": total > len(issues),
            "issues": issues,
        }


def audit(source, exchange, returned, *, key, ids, dates, blanks, widths,
          source_sheet=None, returned_sheet=None, show_values=False, texts=()):
    """Check selected columns by exact key. Input paths must be pathlib Paths."""
    names, roles = _columns(key, ids, dates, blanks, widths, texts)
    first = read_table(source, "source", names, source_sheet)
    middle = read_table(exchange, "csv", names)
    last = read_table(returned, "returned", names, returned_sheet)
    if not (first or middle or last):
        raise AuditError("input: include at least one data row below the headers.")
    findings = _Findings({"source": first, "csv": middle, "returned": last}, show_values)
    for identifier, row in first.items():
        for column, role, value in zip(names[1:], roles, row.values[1:]):
            for code in _risks(value, role, widths.get(column)):
                findings.add("source", code, identifier, column, MISSING, value)

    for stage, left, right in (("export", first, middle), ("import", middle, last)):
        for identifier, row in left.items():
            target = right.get(identifier)
            if not target:
                findings.add(stage, "missing_key", identifier, key, row.values[0], MISSING)
                continue
            original = first.get(identifier) if stage == "import" else None
            for i, role in enumerate(roles, 1):
                before, after = row.values[i], target.values[i]
                code = _change(before, after, role, original.values[i] if original else None)
                if code == "date_type_changed":
                    before = original.values[i]
                if code:
                    findings.add(stage, code, identifier, names[i], before, after)
        for identifier, row in right.items():
            if identifier not in left:
                findings.add(stage, "added_key", identifier, key, MISSING, row.values[0])
    return findings.result()
