"""Three synthetic work orders, one removed, one moved and one split."""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def generate(folder):
    for name, title, rows in (
        ("old.xlsx", "旧表", [("A01", 4, "待检"), ("A02", 8, "缺料"), ("A03", 6, "催单")]),
        ("new.xlsx", "新表", [("A02", 8, None), ("A03", 4, None), ("A03", 2, None)]),
    ):
        book = Workbook()
        sheet = book.active
        sheet.title = title
        sheet.append(["工单号", "数量", "备注"])
        for row in rows:
            sheet.append(row)
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="075B48")
            cell.font = Font(color="FFFFFF", bold=True)
            sheet.column_dimensions[cell.column_letter].width = 18
        for cell in sheet["C"][1:]:
            cell.fill = PatternFill("solid", fgColor="EAF4E8")
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        with (folder / name).open("xb") as stream:
            book.save(stream)
        book.close()
