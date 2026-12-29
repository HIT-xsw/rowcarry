"""Conservative reconciliation. No output workbook is touched during this pass."""

from collections import defaultdict
from dataclasses import dataclass
from datetime import date, time, timedelta
from math import isfinite

from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.cell_range import CellRange


def headers(sheet):
    names = {}
    for cell in sheet[1]:
        if cell.value is None:
            continue
        if cell.data_type in ("e", "f"):
            raise ValueError(f"工作表「{sheet.title}」的表头 {cell.coordinate} 含公式或错误。")
        label = str(cell.value).strip()
        if label in names:
            raise ValueError(f"工作表「{sheet.title}」存在重名表头「{label}」。")
        if label:
            names[label] = cell.column
    return names


def columns(old, new, keys, carry, watch):
    groups = [[s.strip() for s in group] for group in (keys, carry, watch)]
    keys, carry, watch = groups
    names = keys + carry + watch
    if not keys or not carry or "" in names or len(set(names)) != len(names):
        raise ValueError("请指定键列和手填列。列名不能为空、重复或同时承担多个用途。")
    for side, table, required in (("旧表", old, names), ("新表", new, keys + watch)):
        missing = [name for name in required if name not in table]
        if missing:
            raise ValueError(f"{side}首行缺少指定列「{'、'.join(missing)}」。")
    if not watch:
        if set(old).difference(carry) != set(new).difference(carry):
            raise ValueError("两表的业务列不同，请通过 --watch 指定需要核对的同名列。")
        watch = [name for name in new if name not in names]
    return keys, carry, watch


def append_headers(sheet, positions, carry):
    missing = [name for name in carry if name not in positions]
    if not missing:
        return {}
    # Respect even unlabelled data and styled cells. Never fill a header gap.
    last = sheet.max_column
    if last + len(missing) > 16384:
        raise ValueError("新表右端没有足够空间追加手填列，Excel 最后一列是 XFD。")
    edits = {}
    for column, name in enumerate(missing, last + 1):
        positions[name] = column
        edits[f"{get_column_letter(column)}1"] = name
    return edits


def token(value):
    # bool is an int subclass. Compound keys must never rely on str() or joining.
    kind = "number" if type(value) in (int, float) else type(value).__name__
    return kind, value


def display(cell):
    value = cell.value
    if cell.data_type == "f":
        return getattr(value, "text", None) or (value if isinstance(value, str) else "[公式]")
    if type(value) in (int, float) and not isfinite(value):
        return str(value)
    return str(value) if isinstance(value, (time, date, timedelta)) else value


def blank(value):
    return value is None or isinstance(value, str) and not value.strip()


@dataclass
class Row:
    number: int
    cells: dict
    blocked: dict

    def snapshot(self, fields):
        return {"row": self.number, "values": {name: display(self.cells[name]) for name in fields}}


def index_rows(sheet, positions, keys, fields):
    # Use sparse cells so that a styled but empty last row doesn't create a
    # million ordinary rows. This is the Worksheet layout in pinned openpyxl 3.1.5.
    active = sorted({cell.row for cell in sheet._cells.values()
                     if cell.row > 1 and cell.value is not None})
    restricted = list(sheet.merged_cells.ranges)
    restricted.extend(CellRange(cell.value.ref) for cell in sheet._cells.values()
                      if cell.data_type == "f" and getattr(cell.value, "ref", None))
    result = defaultdict(list)
    for number in active:
        cells = {name: sheet.cell(number, positions[name]) for name in keys + fields}
        blocked = {}
        for name, cell in cells.items():
            if cell.data_type in ("e", "f"):
                blocked[name] = "含公式或错误值"
            elif any(r.min_row <= number <= r.max_row and
                     r.min_col <= positions[name] <= r.max_col for r in restricted):
                blocked[name] = "位于合并或公式区域"
            elif type(cell.value) in (int, float) and not isfinite(cell.value):
                blocked[name] = "含无效数字"
            elif name in keys and type(cell.value) in (int, float):
                if cell.number_format not in ("General", "0") or abs(cell.value) >= 10**15:
                    blocked[name] = "数字键含特殊格式或超过 15 位，请确认前导零及精度"
        # Do not coalesce unmatchable keys. A formatted number still takes part
        # in duplicate detection so its plain numeric twin cannot be used.
        if any(blank(cells[k].value) or cells[k].data_type in ("f", "e") for k in keys):
            identity = object()
        else:
            identity = tuple(token(cells[k].value) for k in keys)
        result[identity].append(Row(number, cells, blocked))
    return result


def decide(before, after, keys, carry, watch, edits):
    reasons = []
    for label, group in (("旧表", before), ("新表", after)):
        if len(group) > 1:
            reasons.append(f"{label}键重复")
        for row in group:
            for key in keys:
                if key in row.blocked:
                    reasons.append(f"{label}键「{key}」{row.blocked[key]}")
                elif blank(row.cells[key].value):
                    reasons.append(f"{label}空键「{key}」")
    if reasons:
        return "review", list(dict.fromkeys(reasons)), []
    if not after:
        return "removed", ["新表未见此键"], []
    if not before:
        return "added", ["旧表未见此键"], []
    old, new = before[0], after[0]
    for name in watch:
        problem = old.blocked.get(name) or new.blocked.get(name)
        if problem:
            reasons.append(f"业务列「{name}」{problem}")
        elif token(old.cells[name].value) != token(new.cells[name].value):
            reasons.append(f"业务列「{name}」已变化")
    if reasons:
        return "review", reasons, []

    copied = []
    for name in carry:
        source, target = old.cells[name], new.cells[name]
        problem = old.blocked.get(name) or new.blocked.get(name)
        if problem:
            reasons.append(f"手填列「{name}」{problem}")
        elif blank(source.value):
            continue
        elif target.value is not None:
            if token(source.value) != token(target.value):
                reasons.append(f"手填列「{name}」值冲突")
        elif target.comment or target.hyperlink:
            reasons.append(f"目标「{name}」已有批注或链接")
        elif isinstance(source.value, (time, date, timedelta)) != is_date_format(target.number_format):
            reasons.append(f"手填列「{name}」日期格式不兼容")
        else:
            copied.append(name)
            edits[target.coordinate] = source.value
    if reasons:
        return "review", reasons, copied
    return ("copied", [], copied) if copied else ("unchanged", ["旧值为空或两侧值相同"], [])


def reconcile(old, new, keys, carry, watch):
    old_headers, new_headers = headers(old), headers(new)
    mode = "explicit" if watch else "automatic"
    keys, carry, watch = columns(old_headers, new_headers, keys, carry, watch)
    new_labels = append_headers(new, new_headers, carry)
    fields = carry + watch
    left = index_rows(old, old_headers, keys, fields)
    right = index_rows(new, new_headers, keys, fields)
    edits, details = new_labels.copy(), []
    summary = dict(old_rows=sum(map(len, left.values())), new_rows=sum(map(len, right.values())),
                   copied_cells=0, copied_rows=0, review_rows=0, review_old_rows=0,
                   removed_rows=0, added_rows=0, unchanged_rows=0)
    for identity in dict.fromkeys([*right, *left]):
        before, after = left.get(identity, []), right.get(identity, [])
        exemplar = (after or before)[0]
        status, reasons, copied = decide(before, after, keys, carry, watch, edits)
        if status == "review":
            summary["review_rows"] += len(after)
            summary["review_old_rows"] += len(before)
        elif status == "removed":
            summary["removed_rows"] += len(before)
        elif status in ("added", "unchanged"):
            summary[status + "_rows"] += len(after)
        if copied:
            summary["copied_rows"] += 1
            summary["copied_cells"] += len(copied)
        details.append({
            "key": {name: display(exemplar.cells[name]) for name in keys},
            "old": [row.snapshot(fields) for row in before],
            "new": [row.snapshot(fields) for row in after],
            "status": status, "reasons": reasons, "copied": copied,
        })
    report = {"summary": summary, "details": details, "key": keys, "carry": carry,
              "appended_columns": list(new_labels.values()),
              "watch": watch, "watch_mode": mode, "old_sheet": old.title, "new_sheet": new.title}
    return report, edits
