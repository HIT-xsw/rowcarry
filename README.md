# RowCarry · 换表留注

系统重新导出一张工单表，旧表里手填的备注该放在哪一行？RowCarry 用工单号或组合业务键定位记录，只在两边都唯一、核对列未变、目标单元格为空时填入旧值。原件保持不变。结果和核对单在本机生成。

| 工单号 | 旧表 | 新表 | 处理结果 |
| --- | --- | --- | --- |
| A01 | 第 2 行，待检 | 已消失 | 在“新表未见”中保留旧行、数量和备注 |
| A02 | 第 3 行，缺料 | 上移至第 2 行 | 在第 2 行填入“缺料” |
| A03 | 第 4 行，催单 | 拆到第 3、4 行 | 两行都留空，列入“待核对” |

## Windows 便携版

[下载 RowCarry v0.1.0 · Windows x64](https://github.com/HIT-xsw/rowcarry/releases/download/v0.1.0/RowCarry-v0.1.0-windows-x64.zip)　|　[发行说明与校验值](https://github.com/HIT-xsw/rowcarry/releases/tag/v0.1.0)

完整解压后双击 **RowCarry.exe**，不需要安装 Python。右上角的「运行示例」会生成一份新的合成样例及报告，结果目录可以自选。也可以先在浏览器里打开包内的 `example/report.html`。

选择旧表和新表，在工作表下拉框选好目标页。用“从表头选”指定匹配列、保留列和可选的核对列。打开结果表前，先看核对单里的重复记录与冲突。

示例的 A02 上移一行，仍保留“缺料”。A03 拆成两行，两行都要人工确认。A01 不在新表，原备注可在报告中找回。

![RowCarry 合成样例的报告截图](docs/preview.png)

Carry notes across refreshed Excel exports by matching unique keys. Review split orders, changed records and conflicts in an offline report.

## 从源码使用

如果要在本地启动图形界面，按下文安装依赖后执行 `python desktop.py`。图形界面使用 Tk，命令行处理不依赖图形桌面。Windows 可使用 Ctrl + Enter 开始处理。

### 在 Windows 上试跑

使用 Python 3.11，在项目根目录打开 PowerShell。安装依赖后可以离线运行，无需安装 Excel。

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m rowcarry demo -o demo-output
```

macOS 或 Linux 可用 `python3.11 -m venv .venv` 创建环境，将命令中的解释器改成 `.venv/bin/python`。在已经激活的虚拟环境中可直接使用 `python`。

演示目录包含合成的 `old.xlsx`、`new.xlsx` 和下列三份结果。打开 `report.html`，先看 A03 的拆单明细，再到 `result.xlsx` 检查 A02。每次运行都要给 `-o` 一个尚不存在的目录，重复运行请换名。

## 处理自己的文件

```powershell
python -m rowcarry run "上周.xlsx" "本周.xlsx" --key 工单号 --carry 备注 --watch 数量 -o "核对结果-01"
```

工单号可能重复时，可以增加行号组成复合键。下面的命令会分别迁移备注和跟进人，核对物料与数量。

```powershell
python -m rowcarry run "上周.xlsx" "本周.xlsx" --old-sheet 昨日 --new-sheet 今日 --key 工单号 --key 行号 --carry 备注 --carry 跟进人 --watch 物料 --watch 数量 -o "核对结果-02"
```

| 参数 | 约定 |
| --- | --- |
| `--old-sheet`、`--new-sheet` | 工作表名称，默认各自的第一张数据工作表。首行为表头，从第 2 行起读取，包括隐藏行，跳过整行无值的记录。 |
| `--key` | 必填，可重复。每一列都必须在两张表中存在，按组合精确匹配。 |
| `--carry` | 必填，可重复。旧表必须有该列。新表缺列时，在副本最右侧追加表头，不占用已有的无表头数据列。超过 XFD 列会停止。 |
| `--watch` | 可重复。显式指定时仅核对列出的业务列。省略时自动核对除键和手填列以外的所有有名列，两边的业务表头须一致。如果没有其他有名列，只按键和目标状态判断。 |
| `-o`、`--output` | 全新目录。已有目录和文件均不会覆盖。输入校验失败时，普通 `run` 不会新建结果目录。 |

列顺序可以不同。列名忽略首尾空白，重复表头、公式表头、缺失必需列和跨用途重复指定的列名都会报错。无表头列会保留，但不参与自动核对。

## 如何读核对单

- **result.xlsx** 是新文件的副本，只在选定工作表写入允许迁移的值和需要补建的表头。新表已有的列宽、单元格样式、公式及其他工作表保留。写入后用 openpyxl 重新读取并检查每个写入位置。没有写入时结果文件与新文件逐字节相同。
- **report.html** 是中文离线核对单，可按“待核对”“新表未见”“已填入”“新表新增”“无需填入”定位。按键分组，同时展示两边原始行号、填入前的值和处理原因。
- **report.json** 是 UTF-8 结构化明细。`key`、`carry`、`watch`、`appended_columns` 记录选列和新增列。`details` 每项包含 `key`、`old`、`new`、`status`、`reasons` 和 `copied`。两侧各为原始记录列表，`row` 从 Excel 的第 1 行起计，`values` 是手填列和核对列的原值。日期、时间按文本展示。

| `summary` 字段 | 计数单位 |
| --- | --- |
| `old_rows`、`new_rows` | 旧表和新表中有数据的行数 |
| `copied_cells`、`copied_rows` | 实际迁移的单元格和新表行数，不含新增表头 |
| `review_rows`、`review_old_rows` | 待核对组涉及的新表及旧表行数。A03 拆单分别计 2 和 1 |
| `removed_rows`、`added_rows` | 只在旧表或只在新表出现的可识别唯一行数 |
| `unchanged_rows` | 已匹配且无需填写的行数 |

多列分别处理。一个手填列冲突时，其他符合条件的空列仍可填入，因此 `copied_rows` 和 `review_rows` 可能重叠。先检查待核对的列和行，再分发结果。

## 哪些情况需要人工确认

- 空键、重复键、键或核对列含公式、错误值、合并区域或数组公式区域时，不填该组。业务值发生变化时整行跳过。无法识别的键逐行列出，不把两个空键当成同一工单。
- 文本键区分大小写和空格，`"001"`、`"1"` 和数字 `1` 分开处理。数字键使用特殊格式（如 `000`）或绝对值达到 10¹⁵ 时转人工核对。源文件已经丢失的前导零或精度无法恢复，长编号应在导出时存为文本。
- 手填列只迁移值。已有内容（包括空格）、公式、错误、合并区域、批注或链接不会被覆盖。空白旧值不迁移，数字 0 与布尔值 False 可迁移。日期和时间只迁移到有日期时间格式的目标格。旧表的字体、批注、超链接和富文本格式不会一起迁移。
- 内容以 `=` 等开头的普通文本仍按文本写入。核对单会转义表格内容，无外部脚本或网络请求。新工作簿已有的公式及外部链接仍然保留，请只处理可信的本地文件。报告中含原始数据，分享前请检查隐私。
- 仅支持普通、未加密的 `.xlsx`。新工作表受保护、含宏或数字签名的文件不适用。工具不会重算公式。追加列不自动扩展已有 Excel 表格对象、筛选或打印范围，后续排序前请确认范围包含新增列，避免再次错位。处理大型表格时需要容纳工作簿和核对单的可用内存。

## 测试与调用

```powershell
python -m unittest discover -s tests -v
python -m rowcarry run --help
```

测试只使用临时目录中的合成工作簿，覆盖移行、拆单、复合键、补列、前导零、日期、合并区域、公式、值冲突、HTML 转义、样式与其他工作表保留、拒绝覆盖等情形。`tests/test_randomized.py` 使用固定种子 230418，生成 80 对乱序表格，逐行对照独立的全表查找结果。

```python
from rowcarry.cli import main

code = main(["run", "上周.xlsx", "本周.xlsx", "--key", "工单号",
             "--carry", "备注", "--watch", "数量", "-o", "核对结果-03"])
```

`main` 成功返回 0，文件或处理错误返回 1，命令行参数错误返回 2。它不切换工作目录，不启动浏览器。

## 本次验证

Windows x64、Python 3.11 共通过 14 项自动测试。Windows 便携程序还用另一组独立生成的样例做了端到端复测，核对输入文件前后的字节，确认已存在的结果目录不会被覆盖。

13 行旧记录与 12 行新记录，以编号和工序组成复合键。核对了改量、已有新备注、空键、重复键、公式、前导零和相似标识。带保留列的版本只写入 4 格，去掉保留列后会新增列并写入 5 格。逐格回读，并确认其他页公式、冻结窗格和样式仍在。另有 80 轮固定随机种子对照。

以上使用合成数据。处理真实资料前建议先拿一份副本试用。报告可能包含文件路径、原文或业务信息，提交问题时请提供最小脱敏样例。

## 自行构建 Windows 程序

在干净的 Windows x64 Python 3.11 虚拟环境中执行以下命令。程序出现在 `dist/RowCarry.exe`。发布包未签名，校验文件见同一发行页。

```powershell
python -m pip install -r requirements.txt -r requirements-build.txt
python -m unittest discover -s tests -v
python build_windows.py
```

打包依赖的声明和许可文本见 [THIRD_PARTY.txt](THIRD_PARTY.txt)。
