"""Command-line and in-process entry points. No change to the working directory."""

import argparse
import json
import sys
from pathlib import Path

from .demo import generate
from .match import reconcile
from .report import render
from .workbook import read_source, result_bytes


def parser():
    command = argparse.ArgumentParser(prog="rowcarry", description="换表留注 · 按业务键安全迁移手填列")
    sub = command.add_subparsers(dest="mode", required=True)
    run = sub.add_parser("run", help="核对旧表和新表，生成副本")
    demo = sub.add_parser("demo", help="生成合成工单并运行")
    run.add_argument("old", type=Path, help="旧表 .xlsx")
    run.add_argument("new", type=Path, help="新表 .xlsx")
    run.add_argument("--old-sheet", help="旧表工作表名，默认首张数据工作表")
    run.add_argument("--new-sheet", help="新表工作表名，默认首张数据工作表")
    run.add_argument("--key", action="append", required=True, help="键列，可重复指定复合键")
    run.add_argument("--carry", action="append", required=True, help="手填列，可重复指定")
    run.add_argument("--watch", action="append", default=[], help="核对列，可重复指定，默认其余同名列")
    for action in (run, demo):
        action.add_argument("-o", "--output", type=Path, required=True, help="尚不存在的结果目录")
    return command


def create_output(folder):
    try:
        folder.mkdir(parents=True, exist_ok=False)
    except FileExistsError:
        raise ValueError("输出路径已存在，请改用一个全新目录。") from None


def execute(args):
    folder = args.output
    if args.mode == "demo":
        create_output(folder)
        generate(folder)
        args.old, args.new = folder / "old.xlsx", folder / "new.xlsx"
        args.old_sheet = args.new_sheet = None
        args.key, args.carry, args.watch = ["工单号"], ["备注"], ["数量"]
    elif folder.exists() or folder.is_symlink():
        raise ValueError("输出路径已存在，请改用一个全新目录。")
    if args.old.samefile(args.new):
        raise ValueError("请分别选择旧文件和新文件。")
    _, old = read_source(args.old, args.old_sheet)
    data, new = read_source(args.new, args.new_sheet)
    try:
        if new.protection.sheet:
            raise ValueError("新工作表已受保护，无法填入备注。")
        report, edits = reconcile(old, new, args.key, args.carry, args.watch)
        report.update(old_file=args.old.name, new_file=args.new.name)
        workbook = result_bytes(data, new, edits)
    finally:
        old.parent.close()
        new.parent.close()
    html = render(report)
    metadata = json.dumps(report, indent=2, ensure_ascii=False, allow_nan=False)
    if args.mode != "demo":
        create_output(folder)
    for name, content in (("result.xlsx", workbook), ("report.html", html.encode("utf-8")),
                          ("report.json", metadata.encode("utf-8"))):
        with (folder / name).open("xb") as stream:
            stream.write(content)
    return report


def main(argv: list[str] | None = None) -> int:
    try:
        args = parser().parse_args(argv)
    except SystemExit as exc:
        return int(exc.code)
    try:
        report = execute(args)
    except Exception as exc:
        if sys.stderr is not None:
            print(f"换表留注未完成。{exc}", file=sys.stderr)
        return 1
    if sys.stdout is not None:
        print(json.dumps(report["summary"], ensure_ascii=False))
    return 0
