"""Check a shuffled, split and partially missing register against a plain scan."""

import io
import json
import random
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

from rowcarry.cli import main


def sample(rng):
    before = [[f"A{i // 2:03d}", str(i % 2), rng.randint(1, 10), rng.choice(["泵", "阀"]), f"备注{i:03d}"]
              for i in range(50)]
    after = [row[:-1] + [None] for row in before if rng.random() > 0.15]
    rng.shuffle(after)
    for table in (before, after):
        table.extend(rng.choice(table)[:] for _ in range(7))
        table[rng.randrange(len(table))][0] = None
    for row in after:
        if rng.random() < 0.20:
            row[2] += 5
        if rng.random() < 0.15:
            row[3] += "B"
        if rng.random() < 0.20:
            row[4] = "已填"
    return before, after


class RandomizedTests(unittest.TestCase):
    def test_two_key_two_watch_against_scan(self):
        rng = random.Random(230418)
        for run in range(80):
            with self.subTest(run=run), TemporaryDirectory() as folder:
                self.verify_case(Path(folder), *sample(rng), missing=run % 2 == 0)

    def verify_case(self, root, before, after, missing):
        header = ["工单号", "序号", "数量", "品名", "备注"]
        old, new, out = root / "old.xlsx", root / "new.xlsx", root / "out"
        for path, rows in ((old, before), (new, after)):
            book = Workbook()
            for row in [header] + rows:
                book.active.append(row[:-1] if missing and rows is after else row)
            book.save(path)
            book.close()
        with redirect_stdout(io.StringIO()):
            code = main(["run", str(old), str(new), "--key", "工单号", "--key", "序号",
                         "--watch", "数量", "--watch", "品名", "--carry", "备注", "-o", str(out)])
        self.assertEqual(code, 0)
        result = load_workbook(out / "result.xlsx")
        try:
            output = list(result.active.values)
        finally:
            result.close()
        self.assertEqual(list(output[0]), header)
        self.assertEqual(len(output), len(after) + 1)
        copies = 0
        for original, actual in zip(after, output[1:]):
            self.assertEqual(list(actual[:4]), original[:4])
            left = [o for o in before if o[:2] == original[:2]]
            right = [n for n in after if n[:2] == original[:2]]
            expected = None if missing else original[4]
            if (None not in original[:2] and len(left) == len(right) == 1
                    and left[0][2:4] == original[2:4] and expected is None):
                expected = left[0][4]
                copies += 1
            self.assertEqual(actual[4], expected)
        report = json.loads((out / "report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["summary"]["copied_cells"], copies)
        self.assertEqual(sum(len(d["old"]) for d in report["details"]), len(before))
        self.assertEqual(sum(len(d["new"]) for d in report["details"]), len(after))
