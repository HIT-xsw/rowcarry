"""Offline report: all workbook data is rendered as escaped text, never HTML."""

from html import escape


STATUS = {
    "review": "待核对",
    "removed": "新表未见",
    "copied": "已填入",
    "added": "新表新增",
    "unchanged": "无需填入",
}

STYLE = """
* {box-sizing:border-box}
body {margin:0;background:#f5f6f2;color:#202c27;font:15px/1.6 system-ui,"Microsoft YaHei",sans-serif}
main {max-width:1200px;margin:auto;padding:36px 4vw 80px}
header {background:#075b48;color:white;padding:22px 30px;border-radius:12px}
h1 {margin:0;font-size:clamp(24px,4vw,36px);letter-spacing:.04em}
header b {color:#e1f692;font-size:14px;letter-spacing:.12em}
header p {margin:8px 0 0;overflow-wrap:anywhere}
.stats {display:grid;grid-template-columns:repeat(auto-fit,minmax(125px,1fr));gap:10px;margin:16px 0}
.stats div {background:#fff;padding:12px 16px;border:1px solid #dee4dc;border-radius:8px}
strong {display:block;font:600 29px/1.35 system-ui;color:#075b48}
nav {display:flex;gap:8px;flex-wrap:wrap;margin-top:22px}
a {display:inline-block;color:#075b48;background:white;border:1px solid #b1c9bc;
   padding:5px 12px;border-radius:6px;text-decoration:none}
a:hover,a:focus {background:#e1f692}
section {margin-top:32px}
h2 {font-size:19px;display:flex;align-items:center;justify-content:space-between}
h2 a {font-size:13px;font-weight:400}
section:target h2 {text-decoration:underline;text-underline-offset:6px}
#review h2,#removed h2 {color:#884510}
.scroll {overflow:auto;border:1px solid #dde2da;border-radius:8px;background:white}
table {border-collapse:collapse;width:100%;text-align:left;min-width:665px;table-layout:fixed}
td,th {padding:12px 15px;overflow-wrap:anywhere;vertical-align:top}
td {border-top:1px solid #e0e5df;white-space:pre-wrap}
th {background:#e9eee8;color:#374c40}
td+td {border-left:1px solid #e5ebe4}
td:first-child,th:first-child {width:20%}
td div+div {border-top:1px dashed #bdc9bf;margin-top:8px;padding-top:8px}
small {font-size:13px;color:#5b675e}
footer {margin-top:30px;color:#58665d}
@media print {body {background:white} nav,h2 a {display:none} tr {break-inside:avoid}
main {padding:0} .scroll {overflow:visible} table {min-width:0;font-size:10pt}}
"""


def values(mapping):
    def fmt(value):
        if value is None:
            return "<small>（空）</small>"
        if isinstance(value, str):
            return "「" + escape(value) + "」"
        return escape(str(value))

    return "<br>".join(f"{escape(name)}　{fmt(value)}" for name, value in mapping.items())


def snapshots(rows):
    return "".join(f'<div><small>第 {r["row"]} 行</small><br>{values(r["values"])}</div>'
                   for r in rows) or "—"


def detail_row(item):
    actions = (["已填入「" + name + "」" for name in item["copied"]] + item["reasons"])
    return (f'<tr><td>{values(item["key"])}</td><td>{snapshots(item["old"])}</td>'
            f'<td>{snapshots(item["new"])}</td><td>{"<br>".join(map(escape, actions))}</td></tr>')


def render(report):
    s = report["summary"]
    stats = (("旧表行数", "old_rows"), ("新表行数", "new_rows"), ("填入单元格", "copied_cells"),
             ("待核对新行", "review_rows"), ("待核对旧行", "review_old_rows"), ("新表未见", "removed_rows"))
    cards = "".join(f"<div>{name}<strong>{s[field]}</strong></div>" for name, field in stats)
    sections, links = [], []
    for status, label in STATUS.items():
        rows = [detail_row(item) for item in report["details"] if item["status"] == status]
        if not rows:
            continue
        links.append(f'<a href="#{status}">{label} · {len(rows)} 组</a>')
        sections.append(f"""
        <section id="{status}"><h2>{label} · {len(rows)} 组<a href="#top">回到顶部</a></h2>
        <div class="scroll"><table><thead><tr>
        <th>匹配键</th><th>旧表</th><th>新表（填入前）</th><th>处理结果</th>
        </tr></thead><tbody>{"".join(rows)}</tbody></table></div></section>""")
    fields = "　 · 　".join(label + "　" + escape("、".join(report[name]) or "无")
                           for label, name in (("匹配键", "key"), ("手填列", "carry"), ("业务核对", "watch")))
    files = " → ".join(escape(report[side + "_file"] + " / " + report[side + "_sheet"])
                       for side in ("old", "new"))
    additions = ""
    if report["appended_columns"]:
        names = escape("、".join(report["appended_columns"]))
        additions = f"<p>已在新表最右侧追加手填列「{names}」。原筛选范围和 Excel 表格范围保持不变。</p>"
    return f"""<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>换表留注 · 核对单</title><style>{STYLE}</style></head>
<body><main id="top"><header><b>ROWCARRY</b><h1>换表留注 · 核对单</h1>
<p>{files}</p><p>{fields}</p></header><div class="stats">{cards}</div>
<p>共向 result.xlsx 的 {s["copied_rows"]} 行填入 {s["copied_cells"]} 个值。
按键分组核对，行号对应原 Excel。多列迁移时，待核对行也可能已填入其他空白列。</p>
{additions}<nav>{"".join(links)}</nav>{"".join(sections)}
<footer>仅供本地核对。表内「」表示文本，空白字符按原样保留。请妥善保管含原始信息的核对单。</footer>
</main></body></html>"""
