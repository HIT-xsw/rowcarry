import io
import json
import os
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.worksheet.formula import ArrayFormula

from rowcarry.cli import main


def write_book(path, rows, modify=None):
    book = Workbook()
    sheet = book.active
    for row in rows:
        sheet.append(row)
    if modify:
        modify(sheet)
    book.save(path)
    book.close()


class RowCarryTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.old, self.new = self.root / "上周.xlsx", self.root / "本周.xlsx"
        self.out = self.root / "核对 结果"
        self.options = ["--key", "工单号", "--carry", "备注"]
        self.header = ["工单号", "数量", "备注"]

    def invoke(self, *args, expected=0):
        start = os.getcwd()
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()) as err:
            code = main([*map(str, args), "-o", str(self.out)])
        self.assertEqual(start, os.getcwd())
        self.assertEqual(code, expected, err.getvalue())
        if code:
            return err.getvalue()
        self.report = json.loads((self.out / "report.json").read_text(encoding="utf-8"))
        self.html = (self.out / "report.html").read_text(encoding="utf-8")
        self.book = load_workbook(self.out / "result.xlsx")
        self.addCleanup(self.book.close)
        return self.book.active

    def compare(self, before, after, *args, old_setup=None, new_setup=None):
        write_book(self.old, [self.header, *before], old_setup)
        write_book(self.new, [self.header, *after], new_setup)
        original = [p.read_bytes() for p in (self.old, self.new)]
        sheet = self.invoke("run", self.old, self.new, *self.options, *args)
        self.assertEqual(original, [p.read_bytes() for p in (self.old, self.new)])
        return sheet

    def test_demo_and_refuse_overwrite(self):
        sheet = self.invoke("demo")
        self.assertEqual(list(sheet.values)[1:], [("A02", 8, "缺料"), ("A03", 4, None), ("A03", 2, None)])
        self.assertEqual(self.report["summary"]["review_rows"], 2)
        self.assertEqual(self.report["summary"]["removed_rows"], 1)
        groups = {r["key"]["工单号"]: r for r in self.report["details"]}
        self.assertEqual(groups["A01"]["old"][0]["values"]["备注"], "待检")
        self.assertEqual(groups["A02"]["old"][0]["row"], 3)
        self.assertEqual(groups["A02"]["new"][0]["row"], 2)
        self.assertEqual(groups["A03"]["status"], "review")
        existing = {p.name: p.read_bytes() for p in self.out.iterdir()}
        self.assertIn("已存在", self.invoke("demo", expected=1))
        self.assertEqual(existing, {p.name: p.read_bytes() for p in self.out.iterdir()})

    def test_composite_key_column_order_and_named_sheets(self):
        def move(sheet):
            sheet.title = "昨天" if sheet["A1"].value == "工单号" else "今天"
            sheet.parent.create_sheet("封面", 0)["A1"] = "保留封面"

        write_book(self.old, [["工单号", "行号", "数量", "备注", "人员"],
                              ["a", "b|c", 1, "乙", "李"], ["a|b", "c", 1, "甲", "王"]], move)
        write_book(self.new, [["备注", "人员", "数量", "行号", "工单号"],
                              [None, None, 1, "c", "a|b"], [None, "张", 1, "b|c", "a"]], move)
        cover = self.invoke("run", self.old, self.new, *self.options, "--old-sheet", "昨天",
                            "--new-sheet", "今天", "--key", "行号", "--carry", "人员", "--watch", "数量")
        self.assertEqual(cover["A1"].value, "保留封面")
        self.assertEqual(list(self.book["今天"].values)[1:],
                         [("甲", "王", 1, "c", "a|b"), ("乙", "张", 1, "b|c", "a")])
        self.assertEqual(self.report["summary"]["copied_cells"], 3)
        self.assertEqual(self.report["summary"]["review_rows"], 1)
        self.assertIn("值冲突", self.html)

    def test_both_sides_must_be_unique(self):
        sheet = self.compare([["A", 1, "甲"], ["A", 2, "乙"], ["B", 1, "丙"]],
                             [["B", 1], ["A", 1], ["B", 1], ["C", 2]])
        self.assertEqual([c.value for c in sheet["C"][1:]], [None] * 4)
        self.assertEqual(self.report["summary"]["added_rows"], 1)
        self.assertEqual(self.report["summary"]["review_rows"], 3)
        self.assertIn("旧表键重复", self.html)
        self.assertIn("新表键重复", self.html)
        self.assertEqual(self.new.read_bytes(), (self.out / "result.xlsx").read_bytes())

    def test_no_coercion_or_zero_padding(self):
        identifiers = [None, "  ", "001", 1, "2", 3, False, 4, 1234567890123456, "X "]
        incoming = [None, "  ", "001", "1", 2, 3, 0, 4, 1234567890123456, "X"]
        sheet = self.compare([[k, 1, f"旧{i}"] for i, k in enumerate(identifiers)],
                             [[k, 1] for k in incoming],
                             old_setup=lambda s: setattr(s["A7"], "number_format", "000"))
        self.assertEqual([c.value for c in sheet["C"][1:]],
                         [None, None, "旧2", None, None, None, None, "旧7", None, None])
        self.assertIn("空键", self.html)
        self.assertIn("前导零", self.html)

    def test_default_watch_and_nonempty_targets(self):
        sheet = self.compare([["A", 1, "冲突"], ["B", 1, "变化"], ["C", 1, "原值"],
                              ["D", 1, 0], ["E", 1, False], ["F", 1, "同值"], ["G", 1, "  "]],
                             [["A", 1, "保留"], ["B", 2], ["C", 1, " "],
                              ["D", 1], ["E", 1], ["F", 1, "同值"], ["G", 1]])
        self.assertEqual([c.value for c in sheet["C"][1:]], ["保留", None, " ", 0, False, "同值", None])
        self.assertIs(sheet["C6"].value, False)
        self.assertEqual(self.report["watch"], ["数量"])
        self.assertEqual(self.report["summary"]["copied_cells"], 2)
        self.assertIn("已变化", self.html)

    def test_formula_errors_and_merged_cells(self):
        def protect(sheet):
            sheet.merge_cells("C7:C8")
            sheet["C9"] = ArrayFormula("C9:C10", "=B9:B10")
            sheet["C11"].comment = Comment("内部说明", "示例")

        keys = ["=1+1", "B", "C", "D", "E", "F", "G", "H", "I", "J"]
        before = [[k, 1, "备注"] for k in keys]
        after = [[k, 1, None] for k in keys]
        before[1][1], after[1][1] = "=1", "=1"
        before[2][2], after[3][2], before[4][2] = "=1", "=1", "#N/A"
        sheet = self.compare(before, after, new_setup=protect)
        self.assertEqual(self.report["summary"]["copied_cells"], 0)
        self.assertEqual(self.report["summary"]["review_rows"], len(keys))
        self.assertEqual(sheet["C5"].data_type, "f")
        self.assertEqual(sheet["C11"].comment.text, "内部说明")

    def test_literal_text_html_and_formula_injection(self):
        payloads = ['=HYPERLINK("https://invalid.example/","测试")', "+2", "-2", "@A1",
                    "#REF!", "</td><script>alert(1)</script>", " 中\r\n文 & < > "]

        def literal(sheet):
            for cell in sheet["C"][1:]:
                cell.data_type = "s"

        sheet = self.compare([[i, 1, text] for i, text in enumerate(payloads)],
                             [[i, 1] for i in range(len(payloads))], old_setup=literal)
        # Windows writers can normalise CRLF while creating the input fixture.
        original = load_workbook(self.old)
        try:
            expected = [c.value for c in original.active["C"][1:]]
        finally:
            original.close()
        self.assertEqual([c.value for c in sheet["C"][1:]], expected)
        self.assertTrue(all(c.data_type == "s" for c in sheet["C"][1:]))
        self.assertNotIn("<script>", self.html)
        self.assertIn("&lt;script&gt;", self.html)

    def test_appends_only_missing_carry_fields_after_unlabelled_data(self):
        write_book(self.old, [["工单号", "数量", "备注", "人员", "原因"], ["A", 1, "说明", "王", "断货"]])
        write_book(self.new, [["工单号", "数量", "人员"], ["A", 1, "王", None, "无表头，勿改"]])
        sheet = self.invoke("run", self.old, self.new, *self.options, "--carry", "人员", "--carry", "原因")
        self.assertEqual(list(sheet.values), [
            ("工单号", "数量", "人员", None, None, "备注", "原因"),
            ("A", 1, "王", None, "无表头，勿改", "说明", "断货")])
        self.assertEqual(self.report["appended_columns"], ["备注", "原因"])
        self.assertEqual(self.report["summary"]["copied_cells"], 2)
        with ZipFile(self.out / "result.xlsx") as archive:
            self.assertIn(b'dimension ref="A1:G2"', archive.read("xl/worksheets/sheet1.xml"))

    def test_new_header_is_added_even_when_no_rows_match(self):
        write_book(self.old, [self.header, ["A", 1, "说明"]])
        write_book(self.new, [self.header[:2], ["B", 1]])
        sheet = self.invoke("run", self.old, self.new, *self.options)
        self.assertEqual(sheet["C1"].value, "备注")
        self.assertIsNone(sheet["C2"].value)
        self.assertEqual(self.report["summary"]["copied_cells"], 0)

    def test_xfd_limit_and_missing_required_fields(self):
        write_book(self.old, [self.header, ["A", 1, "说明"]])
        write_book(self.new, [self.header[:2], ["A", 1]], lambda s: s.__setitem__("XFD2", "末列"))
        self.assertIn("XFD", self.invoke("run", self.old, self.new, *self.options, expected=1))
        for header in [["工单号"], ["数量"]]:
            write_book(self.new, [header, ["A", 1]])
            self.assertIn("缺少指定列", self.invoke("run", self.old, self.new, *self.options,
                                                    "--watch", "数量", expected=1))
        self.assertFalse(self.out.exists())

    def test_preserves_styles_formulas_filters_and_other_parts(self):
        def decorate(sheet):
            sheet["C2"].fill = PatternFill("solid", fgColor="336699")
            sheet["D2"] = "=B2*2"
            sheet.column_dimensions["A"].width = 30
            sheet.auto_filter.ref = "A1:C2"
            sheet.freeze_panes = "B2"
            sheet.parent.create_sheet("其他")["C3"] = "保留"

        sheet = self.compare([["A", 2, "说明"]], [["A", 2]], "--watch", "数量", new_setup=decorate)
        self.assertEqual(sheet["C2"].fill.fgColor.rgb[-6:], "336699")
        self.assertEqual(sheet["D2"].value, "=B2*2")
        self.assertEqual(sheet.auto_filter.ref, "A1:C2")
        self.assertEqual(sheet.freeze_panes, "B2")
        self.assertEqual(sheet.column_dimensions["A"].width, 30)
        with ZipFile(self.new) as before, ZipFile(self.out / "result.xlsx") as after:
            self.assertEqual(before.namelist(), after.namelist())
            changed = [p for p in before.namelist() if before.read(p) != after.read(p)]
            self.assertEqual(changed, ["xl/worksheets/sheet1.xml"])

    def test_dates_need_compatible_format(self):
        day = datetime(2026, 12, 1)
        sheet = self.compare([["A", 1, day], ["B", 2, day]], [["A", 1], ["B", 2]],
                             new_setup=lambda s: setattr(s["C2"], "number_format", "yyyy-mm-dd"))
        self.assertEqual(sheet["C2"].value, day)
        self.assertIsNone(sheet["C3"].value)
        self.assertIn("日期格式不兼容", self.html)

    def test_invalid_requests_return_codes_without_creating_output(self):
        write_book(self.old, [self.header, ["A", 1, "说明"]])
        write_book(self.new, [self.header, ["A", 1]])
        self.invoke("run", self.old, self.new, expected=2)
        self.invoke("run", self.old, self.old, *self.options, expected=1)
        for extra in [("--new-sheet", "不存在"), ("--key", "工单号"), ("--watch", "备注"),
                      ("--carry", "缺失列")]:
            self.invoke("run", self.old, self.new, *self.options, *extra, expected=1)
        write_book(self.new, [self.header], lambda s: setattr(s.protection, "sheet", True))
        self.assertIn("保护", self.invoke("run", self.old, self.new, *self.options, expected=1))
        for header in [["工单号", "数量", "备注", " 备注 "], ["工单号", "单价", "备注"]]:
            write_book(self.new, [header, ["A", 1]])
            self.invoke("run", self.old, self.new, *self.options, expected=1)
        self.assertFalse(self.out.exists())


if __name__ == "__main__":
    unittest.main()
