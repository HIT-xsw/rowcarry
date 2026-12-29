"""Fill a small set of cells without rebuilding unrelated Excel features."""

from collections import defaultdict
from datetime import date, time, timedelta
from io import BytesIO
from zipfile import ZipFile

from defusedxml.ElementTree import fromstring
from defusedxml.minidom import parseString
from openpyxl import load_workbook
from openpyxl.packaging.relationship import get_dependents
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel
from openpyxl.xml.constants import REL_NS, SHEET_MAIN_NS


def read_source(path, title):
    if path.suffix.lower() != ".xlsx":
        raise ValueError(f"仅支持 .xlsx 文件，请检查「{path.name}」。")
    data = path.read_bytes()
    with ZipFile(BytesIO(data)) as archive:
        if any(item.lower().endswith("vbaproject.bin") or item.startswith("_xmlsignatures/")
               for item in archive.namelist()):
            raise ValueError(f"「{path.name}」含宏或数字签名，请先导出普通 .xlsx 副本。")
    book = load_workbook(BytesIO(data), data_only=False, keep_links=False)
    if not book.worksheets:
        raise ValueError(f"「{path.name}」没有数据工作表。")
    sheet = next((s for s in book.worksheets if title is None or s.title == title), None)
    if sheet is None:
        raise ValueError(f"「{path.name}」没有工作表「{title}」。")
    return data, sheet


def sheet_path(archive, title):
    workbook = fromstring(archive.read("xl/workbook.xml"))
    relationships = get_dependents(archive, "xl/_rels/workbook.xml.rels")
    for sheet in workbook.iter(f"{{{SHEET_MAIN_NS}}}sheet"):
        if sheet.get("name") == title:
            identity = sheet.attrib[f"{{{REL_NS}}}id"]
            for relation in getattr(relationships, "Relationship", relationships):
                if relation.Id == identity and relation.TargetMode != "External":
                    return relation.Target
    raise ValueError("无法定位新工作表的内部路径。")


def children(element, tag):
    return [c for c in element.childNodes
            if c.namespaceURI == SHEET_MAIN_NS and c.localName == tag]


def node(parent, tag):
    name = f"{parent.prefix}:{tag}" if parent.prefix else tag
    return parent.ownerDocument.createElementNS(SHEET_MAIN_NS, name)


def set_value(cell, value, epoch):
    for child in children(cell, "is") + children(cell, "v"):
        cell.removeChild(child)
    if children(cell, "f"):
        raise ValueError("检测到目标区域中含有公式，已停止写入。")
    if isinstance(value, str):
        # inlineStr explicitly stores text, including leading =, +, - and @.
        cell.setAttribute("t", "inlineStr")
        container = node(cell, "is")
        text = container.appendChild(node(cell, "t"))
        text.setAttribute("xml:space", "preserve")
    else:
        if isinstance(value, (date, time, timedelta)):
            value = to_excel(value, epoch)
        if isinstance(value, bool):
            cell.setAttribute("t", "b")
            value = int(value)
        else:
            cell.setAttribute("t", "n")
        container = text = node(cell, "v")
    text.appendChild(cell.ownerDocument.createTextNode(str(value)))
    cell.insertBefore(container, cell.firstChild)


def expand_dimension(sheet, pending):
    dimensions = children(sheet, "dimension")
    if not dimensions:
        # Dimension is optional. Derive actual bounds if the producer omitted it.
        addresses = [coordinate_to_tuple(c.getAttribute("r"))
                     for c in sheet.getElementsByTagNameNS(SHEET_MAIN_NS, "c")]
        last_row = max(row for row, _ in addresses)
        last_col = max(col for _, col in addresses)
        first_col = first_row = 1
        dim = node(sheet, "dimension")
        properties = children(sheet, "sheetPr")
        sheet.insertBefore(dim, properties[0].nextSibling if properties else sheet.firstChild)
    else:
        dim = dimensions[0]
        first_col, first_row, last_col, last_row = range_boundaries(dim.getAttribute("ref"))
    for row, edits in pending.items():
        first_row, last_row = min(first_row, row), max(last_row, row)
        for col, _, _ in edits:
            first_col, last_col = min(first_col, col), max(last_col, col)
    dim.setAttribute("ref", f"{get_column_letter(first_col)}{first_row}:{get_column_letter(last_col)}{last_row}")


def fill_sheet(raw, edits, epoch):
    pending = defaultdict(list)
    for address, value in edits.items():
        row, col = coordinate_to_tuple(address)
        pending[row].append((col, address, value))
    with parseString(raw) as doc:
        expand_dimension(doc.documentElement, pending)
        table, = children(doc.documentElement, "sheetData")
        for row in children(table, "row"):
            number = int(row.getAttribute("r"))
            if number not in pending:
                continue
            if row.hasAttribute("spans"):
                row.removeAttribute("spans")
            cells = {coordinate_to_tuple(c.getAttribute("r"))[1]: c for c in children(row, "c")}
            for column, address, value in sorted(pending.pop(number)):
                cell = cells.get(column)
                if cell is None:
                    cell = node(row, "c")
                    cell.setAttribute("r", address)
                    following = next((c for idx, c in cells.items() if idx > column), None)
                    row.insertBefore(cell, following or next(iter(children(row, "extLst")), None))
                set_value(cell, value, epoch)
        if pending:
            raise ValueError("结果行定位失败，已停止写入。")
        return doc.toxml(encoding="utf-8").replace(b"\r", b"&#13;")


def result_bytes(data, sheet, edits):
    if not edits:
        return data
    output = BytesIO()
    with ZipFile(BytesIO(data)) as source, ZipFile(output, "w") as result:
        destination = sheet_path(source, sheet.title)
        for part in source.infolist():
            content = source.read(part)
            if part.filename == destination:
                content = fill_sheet(content, edits, sheet.parent.epoch)
            result.writestr(part, content)

    # Re-open before exposing a result. Literal formulas must remain text.
    book = load_workbook(output, data_only=False, keep_links=False)
    try:
        updated = book[sheet.title]
        for address, expected in edits.items():
            cell = updated[address]
            if (cell.value != expected or cell.data_type in ("e", "f")
                    or cell.style_id != sheet[address].style_id):
                raise ValueError(f"结果回读未通过，请检查新表「{address}」的值和格式。")
    finally:
        book.close()
    return output.getvalue()
