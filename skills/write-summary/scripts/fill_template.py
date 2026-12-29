# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "openpyxl", "lxml"]
# ///
"""填表第二步：核对来源与限制，再把内容写进模板的副本。原模板不动，版式与公式不动。

  fill_template.py --folder "D:\\素材" --template 考核表 --values 填写内容.json --check-only
  fill_template.py --folder "D:\\素材" --template 考核表 --values 填写内容.json --out 考核表_张三.docx

填写内容.json 以字段编号为键，写法见 references/form-filling.md。任何一项没通过核对，就一个字都不写。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import copy
import re
import zipfile
from datetime import datetime
from pathlib import Path

from common import (
    EXCEL_NEW,
    EXCEL_OLD,
    FIELDS,
    OUT_DIR,
    W14,
    WORD_NEW,
    WORD_OLD,
    DocxView,
    Evidence,
    children,
    die,
    display_width,
    est_lines,
    load_json,
    one_line,
    open_docx,
    para_text,
    prompts,
    protected_paths,
    safe_output,
    save_docx,
    segments,
    setup,
    sha256,
    squash,
    w,
    word_count,
    work_path,
)
from inspect_template import DATE_GAP, underline_blanks

PENDING = "【待补充：{}】"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# ---------- 核对 ----------

def as_text(value):
    return "" if value is None else str(value)


def check_entry(field, entry, evidence, errors, warns):
    name = f"{field['id']} {field['label'].rstrip('：:')}"
    if "skip" in entry or "pending" in entry:
        return
    if field["type"] == "list":
        return check_list(field, entry, evidence, errors, warns)
    values = entry.get("check") if field["type"] == "check" else entry.get("value")
    if values in (None, "", []):
        errors.append(f"{name}：没有内容。缺材料请写 pending，有意留空请写 skip")
        return
    if field.get("reserved") and not entry.get("confirmed"):
        errors.append(f"{name}：是签批栏，应由他人填写。用户明确要求代填时，加 confirmed 说明")
    if field["type"] == "check":
        values = [values] if isinstance(values, str) else values
        for option in values:
            if option not in field["options"]:
                errors.append(f"{name}：没有“{option}”这个选项，可选 {'、'.join(field['options'])}")
        text = ""
    else:
        text = as_text(values)
    if field.get("options") and field["type"] != "check" and text not in field["options"]:
        errors.append(f"{name}：“{text}”不在下拉选项里，可选 {'、'.join(field['options'])}")
    if field.get("limit"):
        low, high = field["limit"]
        count = word_count(text)
        if high and count > high:
            errors.append(f"{name}：{count} 字，超过 {high} 字上限")
        if low and count < low:
            warns.append(f"{name}：{count} 字，不足 {low} 字")
    trace(name, text, entry, evidence, errors, warns)


def trace(name, text, entry, evidence, errors, warns):
    if entry.get("confirmed"):
        warns.append(f"{name}：按用户确认写入（{entry['confirmed']}）")
        return
    bad, soft = evidence.check(text, entry.get("source"))
    errors += [f"{name}：{item}" for item in bad]
    warns += [f"{name}：{item}" for item in soft]
    if not bad and text and len(text) <= 30 and not re.search(r"\d", text):
        got = evidence.gather(entry.get("source"))
        if not got["user"] and squash(text) not in squash(got["loose"]):
            warns.append(f"{name}：“{text}”不是素材原话，请确认")


def check_list(field, entry, evidence, errors, warns):
    name = f"{field['id']} {field['label'].rstrip('：:')}"
    rows = entry.get("rows")
    if not rows:
        errors.append(f"{name}：多行登记要写 rows")
        return
    columns = {column["name"]: column for column in field["columns"]}
    if len(rows) > len(field["rows"]) and not (field["kind"] == "word" and entry.get("add_rows")):
        hint = "可加 \"add_rows\": true 按原格式增行" if field["kind"] == "word" else "Excel 增行会影响公式，请让用户处理模板或精简条目"
        errors.append(f"{name}：有 {len(rows)} 条，表里只有 {len(field['rows'])} 行。{hint}")
    for number, row in enumerate(rows, 1):
        for key, value in row.items():
            if key == "source":
                continue
            column = columns.get(key)
            if column is None:
                errors.append(f"{name} 第{number}条：没有“{key}”这一列，可用 {'、'.join(columns)}")
            elif column.get("formula"):
                errors.append(f"{name} 第{number}条：“{key}”是公式列，会自动计算，不能填")
            elif column.get("options") and as_text(value) not in column["options"]:
                errors.append(f"{name} 第{number}条：“{value}”不在“{key}”的下拉选项里")
            elif column.get("limit") and column["limit"][1] and word_count(as_text(value)) > column["limit"][1]:
                errors.append(f"{name} 第{number}条：“{key}”超过 {column['limit'][1]} 字")
        text = "；".join(as_text(value) for key, value in row.items()
                        if key != "source" and not columns.get(key, {}).get("serial"))
        trace(f"{name} 第{number}条", text, {"source": row.get("source") or entry.get("source"),
                                           "confirmed": entry.get("confirmed")}, evidence, errors, warns)


# ---------- Word 写入 ----------

def set_t(element, text):
    element.text = text
    element.set(XML_SPACE, "preserve")


def replace_range(paragraph, start, end, new):
    """替换段落中 [start, end) 的文字；新文字沿用起点处的字符格式。"""
    position, placed = 0, False
    for element, text, _ in segments(paragraph):
        left, right = position, position + len(text)
        position = right
        if right <= start or left >= end:
            continue
        head, tail = text[:max(0, start - left)], text[max(0, end - left):] if end < right else ""
        if element.tag == w("t"):
            set_t(element, head + ("" if placed else new) + tail)
            placed = True
        elif element.tag == w("tab"):
            fresh = element.makeelement(w("t"), {})
            set_t(fresh, "" if placed else new)
            element.getparent().replace(element, fresh)
            placed = True
    return placed


def first_rpr(tc):
    """空白格的字体依次取：格内已有 run、段落标记的格式。"""
    for paragraph in children(tc, "p"):
        for run in paragraph.iter(w("r")):
            if run.find(w("rPr")) is not None:
                return copy.deepcopy(run.find(w("rPr")))
        props = paragraph.find(w("pPr"))
        mark = props.find(w("rPr")) if props is not None else None
        if mark is not None and len(mark):
            return copy.deepcopy(mark)
    return None


def borrowed_rpr(cell, table):
    """格子自身没有格式时，借同行、再借全表最近标签的字体字号，但不带加粗。"""
    ranked = sorted((other for other in table.cells if other is not cell),
                    key=lambda other: (other.row != cell.row, abs(other.row - cell.row), abs(other.col - cell.col)))
    for other in ranked:
        found = first_rpr(other.tc)
        if found is not None:
            for tag in ("b", "bCs", "color", "highlight", "u", "spacing"):
                for node in found.findall(w(tag)):
                    found.remove(node)
            return found
    return None


def open_control(control):
    """让内容控件退出“单击此处输入”的提示状态，返回可写入的内容节点。"""
    showing = control.find(f"{w('sdtPr')}/{w('showingPlcHdr')}")
    if showing is not None:
        showing.getparent().remove(showing)
    return control.find(w("sdtContent"))


def fill_control(paragraph, index, text):
    found = prompts(paragraph)
    if len(found) < index:
        return False
    content = open_control(found[index - 1])
    models = [run.find(w("rPr")) for run in paragraph.iterchildren(w("r")) if run.find(w("rPr")) is not None]
    for child in list(content):
        content.remove(child)
    put_text(content, text, copy.deepcopy(models[0]) if models else None, keep=True)
    return True


def put_text(paragraph, text, rpr, keep=False):
    """往段落里写字。keep 为真时接在原有文字后面。"""
    if not keep:
        for child in list(paragraph):
            if child.tag not in (w("pPr"), w("bookmarkStart"), w("bookmarkEnd"), w("sdt")):
                paragraph.remove(child)
        outer = next(paragraph.iterancestors(w("sdt")), None)
        if outer is not None:
            open_control(outer)
        control = paragraph.find(w("sdt"))
        if control is not None:
            paragraph = open_control(control)
            for child in list(paragraph):
                paragraph.remove(child)
    run = paragraph.makeelement(w("r"), {})
    if rpr is not None:
        style = rpr.find(w("rStyle"))
        if style is not None and "laceholder" in (style.get(w("val")) or ""):
            rpr.remove(style)
        run.append(copy.deepcopy(rpr))
    element = run.makeelement(w("t"), {})
    set_t(element, text)
    run.append(element)
    paragraph.append(run)


def write_block(tc, target, text, rpr, keep=False):
    """从 target 段开始写入，多段文字复制同一段落格式。返回最后一段。"""
    lines = [line for line in text.split("\n")]
    put_text(target, lines[0], rpr, keep)
    last = target
    for line in lines[1:]:
        fresh = target.makeelement(w("p"), {})
        props = target.find(w("pPr"))
        if props is not None:
            fresh.append(copy.deepcopy(props))
        put_text(fresh, line, rpr)
        last.addnext(fresh)
        last = fresh
    return last


def fill_cell(cell, table, text):
    paragraphs = list(children(cell.tc, "p"))
    write_block(cell.tc, paragraphs[0], text, first_rpr(cell.tc) if first_rpr(cell.tc) is not None else borrowed_rpr(cell, table))


def cell_chars(cell):
    width = cell.tc.find(f"{w('tcPr')}/{w('tcW')}")
    try:
        return max(10, int(width.get(w("w"))) / 20 / 5.5) if width.get(w("type"), "dxa") == "dxa" else 70
    except (AttributeError, TypeError, ValueError):
        return 70


def append_cell(cell, table, text, after=None):
    """标签与正文同格：优先写进标签下面的空行，并吃掉相应数量的占位空行，避免表格被撑长。"""
    paragraphs = list(children(cell.tc, "p"))
    texts = [para_text(p).strip() for p in paragraphs]
    start = next((i for i, item in enumerate(texts) if (after in item if after else item)), 0)
    label = paragraphs[start]
    rpr = first_rpr(cell.tc)
    if rpr is not None:
        for tag in ("b", "bCs"):
            for node in rpr.findall(w(tag)):
                rpr.remove(node)
    blanks = []
    for item, paragraph in zip(texts[start + 1:], paragraphs[start + 1:]):
        if item:
            break
        blanks.append(paragraph)
    if blanks:
        own = blanks[0].find(f"{w('pPr')}/{w('rPr')}")
        write_block(cell.tc, blanks[0], text, copy.deepcopy(own) if own is not None and len(own) else rpr)
        for paragraph in blanks[1:max(1, min(len(blanks), est_lines(text, cell_chars(cell))))]:
            paragraph.getparent().remove(paragraph)
    elif len(text) <= 40 and "\n" not in text:
        put_text(label, text, rpr, keep=True)
    else:
        fresh = label.makeelement(w("p"), {})
        props = label.find(w("pPr"))
        if props is not None:
            fresh.append(copy.deepcopy(props))
        label.addnext(fresh)
        write_block(cell.tc, fresh, text, rpr)


def tick(paragraph, option):
    """把选项旁边的方框改成 ☑。"""
    pieces = segments(paragraph)
    text = "".join(piece for _, piece, _ in pieces)
    at = text.find(option)
    if at < 0:
        return False
    before = max((text.rfind(box, 0, at) for box in "□☐○"), default=-1)
    after = min((i for i in (text.find(box, at + len(option)) for box in "□☐○") if i >= 0), default=-1)
    gap_before = text[before + 1:at].strip() if before >= 0 else "x"
    spot = before if gap_before == "" else after
    if spot < 0:
        return False
    position = 0
    for element, piece, _ in pieces:
        if position <= spot < position + len(piece):
            if element.tag == w("sym"):
                wing2 = (element.get(w("font")) or "").lower() == "wingdings 2"
                element.set(w("char"), "F052" if wing2 else "F0FE")
            else:
                inner = spot - position
                set_t(element, piece[:inner] + "☑" + piece[inner + 1:])
            for parent in element.iterancestors(w("sdt")):
                flag = parent.find(f"{w('sdtPr')}/{{{W14}}}checkbox/{{{W14}}}checked")
                if flag is not None:
                    flag.set(f"{{{W14}}}val", "1")
            return True
        position += len(piece)
    return False


def fill_word(spec, plan, out):
    doc = open_docx(spec["template"])
    view = DocxView(doc)
    tables = {table.addr: table for table in view.tables}
    failed = []

    def table_of(addr):
        return tables[addr.rsplit(".R", 1)[0]]

    def paragraphs_at(addr):
        item = view.at[addr]
        return list(children(item.tc, "p")) if hasattr(item, "tc") else [item]

    # 同一段里的下划线空和控件从后往前填，前面的位置才不会变
    plan = sorted(plan, key=lambda pair: -pair[0].get("index", 0))
    for field, entry in plan:
        kind, addr = field["type"], field["addr"]
        text = PENDING.format(entry["pending"]) if "pending" in entry else as_text(entry.get("value"))
        done = True
        if kind == "cell":
            fill_cell(view.at[addr], table_of(addr), text)
        elif kind == "append":
            append_cell(view.at[addr], table_of(addr), text, entry.get("after"))
        elif kind == "replace":
            done = False
            for paragraph in paragraphs_at(addr):
                at = para_text(paragraph).find(field["find"])
                if at >= 0:
                    done = replace_range(paragraph, at, at + len(field["find"]), text)
                    break
        elif kind == "underline":
            done = False
            for paragraph in paragraphs_at(addr):
                blanks = underline_blanks(paragraph)
                if field.get("within") and one_line(para_text(paragraph), 80) != field["within"] and len(paragraphs_at(addr)) > 1:
                    continue
                if len(blanks) >= field["index"]:
                    start, end, _ = blanks[field["index"] - 1]
                    room = display_width(para_text(paragraph)[start:end]) - display_width(text)
                    filler = " " if "_" not in para_text(paragraph)[start:end] else "_"
                    done = replace_range(paragraph, start, end, text + filler * max(0, room))
                    break
        elif kind == "control":
            done = any(fill_control(paragraph, field["index"], text) for paragraph in paragraphs_at(addr))
        elif kind == "date":
            done = False
            for paragraph in paragraphs_at(addr):
                match = DATE_GAP.search(para_text(paragraph))
                if match:
                    lead = re.match(r"[ \u3000\xa0]*", match.group()).group()
                    done = replace_range(paragraph, match.start(), match.end(), lead + text)
                    break
        elif kind == "check":
            if "pending" in entry:
                continue
            options = entry["check"] if isinstance(entry["check"], list) else [entry["check"]]
            done = all(any(tick(p, option) for p in paragraphs_at(addr)) for option in options)
        elif kind == "list":
            fill_word_list(tables[addr], field, entry)
        if not done:
            failed.append(f"{field['id']} {field['label']}")
    save_docx(doc, out)
    return failed


def fill_word_list(table, field, entry):
    rows = [{field["columns"][0]["name"]: PENDING.format(entry["pending"])}] if "pending" in entry else entry["rows"]
    grid = {}
    for cell in table.cells:
        grid.setdefault(cell.row, {})[cell.col] = cell
    cols = {column["name"]: column["col"] for column in field["columns"]}
    serial = [column["col"] for column in field["columns"] if column.get("serial")]
    last_tr, spare = table.trs[field["rows"][-1] - 1], copy.deepcopy(table.trs[field["rows"][-1] - 1])
    for number, row in enumerate(rows):
        if number < len(field["rows"]):
            line = grid[field["rows"][number]]
        else:
            fresh = copy.deepcopy(spare)
            last_tr.addnext(fresh)
            last_tr = fresh
            tcs = list(children(fresh, "tc"))
            line = {}
            for (col, model), tc in zip(sorted(grid[field["rows"][-1]].items()), tcs):
                line[col] = type(model)(model.addr, tc, model.row, col, model.colspan, "")
            for col in serial:
                for paragraph in children(line[col].tc, "p"):
                    put_text(paragraph, str(number + 1), first_rpr(line[col].tc))
        for key, value in row.items():
            if key != "source":
                fill_cell(line[cols[key]], table, as_text(value))


# ---------- Excel 写入：直接改工作表 XML，其余部件原样复制 ----------

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def x(tag):
    return f"{{{S}}}{tag}"


class ExcelPatch:
    """openpyxl 重存会丢图片、形状和部分条件格式，所以只用它读，写入时直接改 XML。"""

    def __init__(self, path):
        import openpyxl
        from lxml import etree
        self.etree, self.path = etree, path
        self.book = openpyxl.load_workbook(path, keep_vba=False)
        with zipfile.ZipFile(path) as package:
            self.workbook = etree.fromstring(package.read("xl/workbook.xml"))
            rels = etree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
            targets = {rel.get("Id"): rel.get("Target") for rel in rels}
            self.parts, self.xml = {}, {}
            if self.workbook.tag != x("workbook"):
                die("这是 Strict Open XML 格式，请先用 Excel 另存为普通 xlsx")
            for sheet in self.workbook.iter(x("sheet")):
                target = targets.get(sheet.get(f"{{{R}}}id"), "")
                part = target.lstrip("/") if target.startswith("/") else "xl/" + target
                if "worksheets/" in part:
                    self.parts[sheet.get("name")] = part
                    self.xml[part] = etree.fromstring(package.read(part))
        self.touched, self.notes = set(), []
        self.date1904 = self.workbook.find(x("workbookPr")) is not None and \
            self.workbook.find(x("workbookPr")).get("date1904") in ("1", "true")

    def used_by_formula(self, sheet, coordinate):
        from openpyxl.utils import coordinate_to_tuple, range_boundaries
        row, col = coordinate_to_tuple(coordinate)
        for other in self.book.worksheets:
            for line in other.iter_rows():
                for cell in line:
                    if cell.data_type != "f":
                        continue
                    formula = getattr(cell.value, "text", None) or str(cell.value)
                    for name, area in re.findall(
                            r"(?:('[^']+'|[\w\u4e00-\u9fff]+)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)", formula):
                        if (name.strip("'") or other.title) != sheet:
                            continue
                        left, top, right, bottom = range_boundaries(area.replace("$", ""))
                        if left <= col <= right and top <= row <= bottom:
                            return True
        return False

    def convert(self, cell, value, label):
        """按单元格格式决定写成数字、日期还是文字。"""
        style = cell.number_format or "General"
        if isinstance(value, bool):
            return "b", "1" if value else "0"
        if isinstance(value, (int, float)):
            return "n", repr(value)
        text = str(value)
        plain = text.replace(",", "").strip()
        if cell.is_date or re.search(r"[ymd]", re.sub(r'"[^"]*"|\[[^\]]*\]', "", style.lower())):
            match = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*(?:[-/.月]\s*(\d{1,2})\s*日?|月)?", text.strip())
            if match:
                day = datetime(int(match.group(1)), int(match.group(2)), int(match.group(3) or 1))
                return "n", str((day - (datetime(1904, 1, 1) if self.date1904 else datetime(1899, 12, 30))).days)
        if "%" in style and re.fullmatch(r"-?\d+(\.\d+)?%", plain):
            return "n", repr(round(float(plain[:-1]) / 100, 10))
        if style != "@" and re.fullmatch(r"-?\d+(\.\d+)?", plain) and len(plain) <= 11 and not re.match(r"0\d", plain):
            if self.used_by_formula(cell.parent.title, cell.coordinate):
                self.notes.append(f"{label}：参与公式计算，已按数字写入")
                return "n", plain
        return "s", text

    def put(self, sheet, coordinate, value, label):
        from openpyxl.utils import column_index_from_string, get_column_letter
        ws = self.book[sheet]
        for area in ws.merged_cells.ranges:
            if coordinate in area:
                coordinate = f"{get_column_letter(area.min_col)}{area.min_row}"
        cell = ws[coordinate]
        if cell.data_type == "f":
            raise ValueError(f"{label}：{coordinate} 是公式单元格，拒绝写入")
        if ws.protection.sheet and cell.protection.locked:
            raise ValueError(f"{label}：{coordinate} 被模板锁定，拒绝写入")
        kind, content = self.convert(cell, value, label)
        root = self.xml[self.parts[sheet]]
        data = root.find(x("sheetData"))
        letters, number = re.match(r"([A-Z]+)(\d+)", coordinate).groups()
        row = next((item for item in data if item.get("r") == number), None)
        if row is None:
            row = data.makeelement(x("row"), {"r": number})
            place = sum(1 for item in data if int(item.get("r")) < int(number))
            data.insert(place, row)
        node = next((item for item in row if item.get("r") == coordinate), None)
        if node is None:
            node = row.makeelement(x("c"), {"r": coordinate})
            style = row.get("s") or next((c.get("style") for c in root.iter(x("col"))
                                          if int(c.get("min")) <= column_index_from_string(letters) <= int(c.get("max"))), None)
            if style:
                node.set("s", style)
            index = column_index_from_string(letters)
            place = sum(1 for item in row if column_index_from_string(re.match(r"[A-Z]+", item.get("r")).group()) < index)
            row.insert(place, node)
        for child in list(node):
            node.remove(child)
        node.attrib.pop("t", None)
        if kind == "s":
            node.set("t", "inlineStr")
            text = self.etree.SubElement(self.etree.SubElement(node, x("is")), x("t"))
            text.text = content
            text.set(XML_SPACE, "preserve")
        else:
            if kind == "b":
                node.set("t", "b")
            self.etree.SubElement(node, x("v")).text = content
        self.touched.add((sheet, coordinate))
        if kind == "s":
            self.fit(ws, cell, content, row, label)

    def fit(self, ws, cell, text, row, label):
        """估算文字能否显示完整；未固定行高的行交给 Excel 自动调整。"""
        area = next((a for a in ws.merged_cells.ranges if cell.coordinate in a), None)
        cols = range(area.min_col, area.max_col + 1) if area else [cell.column]
        rows = range(area.min_row, area.max_row + 1) if area else [cell.row]

        def width(index):
            for dim in ws.column_dimensions.values():
                if dim.min and dim.min <= index <= dim.max and dim.width:
                    return dim.width
            return ws.sheet_format.defaultColWidth or 8.43
        size = cell.font.sz or 11
        units = sum(width(index) for index in cols) * 11 / size
        wrap = cell.alignment.wrap_text
        if cell.alignment.shrink_to_fit:
            return
        need = est_lines(text, units) if wrap else 1
        if not wrap and display_width(text) > units:
            self.notes.append(f"{label}：模板该格未设自动换行，文字较长，可能显示不全")
            return
        height = sum(ws.row_dimensions[index].height or ws.sheet_format.defaultRowHeight or 15 for index in rows)
        if need * size * 1.35 <= height:
            return
        if not area and row.get("customHeight") not in ("1", "true"):
            row.attrib.pop("ht", None)
        else:
            self.notes.append(f"{label}：约需 {need} 行，模板行高固定，可能显示不全，建议压缩文字或请用户调高行")

    def save(self, out):
        """让 Excel/WPS 打开时重算；清掉公式旧缓存，避免预览里显示模板的过期结果。"""
        for root in self.xml.values():
            for node in root.iter(x("c")):
                formula = node.find(x("f"))
                value = node.find(x("v"))
                if formula is not None and value is not None and "[" not in (formula.text or ""):
                    node.remove(value)
                    node.attrib.pop("t", None)
        calc = self.workbook.find(x("calcPr"))
        if calc is None:
            calc = self.workbook.makeelement(x("calcPr"), {})
            anchor = next((self.workbook.find(x(tag)) for tag in ("definedNames", "externalReferences", "functionGroups", "sheets")
                           if self.workbook.find(x(tag)) is not None))
            anchor.addnext(calc)
        calc.set("fullCalcOnLoad", "1")
        fresh = dict(self.xml)
        fresh["xl/workbook.xml"] = self.workbook
        with zipfile.ZipFile(self.path) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                body = source.read(item.filename)
                if item.filename in fresh:
                    body = self.etree.tostring(fresh[item.filename], xml_declaration=True, encoding="UTF-8", standalone=True)
                target.writestr(item, body)


def fill_excel(spec, plan, out):
    from openpyxl.utils import get_column_letter
    patch, failed = ExcelPatch(spec["template"]), []
    for field, entry in plan:
        label = f"{field['id']} {field['label']}"
        sheet, _, coordinate = field["addr"].rpartition("!") if field["type"] != "list" else (field["addr"], "", "")
        try:
            if field["type"] == "list":
                if "pending" in entry:
                    column = next(c for c in field["columns"] if not c.get("formula") and not c.get("serial"))
                    patch.put(sheet, f"{get_column_letter(column['col'])}{field['rows'][0]}", PENDING.format(entry["pending"]), label)
                    continue
                cols = {column["name"]: get_column_letter(column["col"]) for column in field["columns"]}
                for number, row in zip(field["rows"], entry["rows"]):
                    for key, value in row.items():
                        if key != "source":
                            patch.put(sheet, f"{cols[key]}{number}", value, f"{label} 第{number}行")
                continue
            if "pending" in entry:
                if patch.used_by_formula(sheet, coordinate):
                    patch.notes.append(f"{label}：待补充（{entry['pending']}）。该格参与公式计算，写文字会报错，故留空")
                    continue
                value = PENDING.format(entry["pending"])
            elif field["type"] == "check":
                value = str(patch.book[sheet][coordinate].value)
                for option in entry["check"] if isinstance(entry["check"], list) else [entry["check"]]:
                    value = re.sub(rf"[□☐○](\s*{re.escape(option)})", r"☑\1", value) if re.search(rf"[□☐○]\s*{re.escape(option)}", value) \
                        else re.sub(rf"({re.escape(option)}\s*)[□☐○]", r"\1☑", value)
            elif field["type"] == "replace":
                value = str(patch.book[sheet][coordinate].value).replace(field["find"], as_text(entry["value"]))
            elif field["type"] == "append":
                old = str(patch.book[sheet][coordinate].value)
                value = old + ("\n" if len(as_text(entry["value"])) > 40 else "") + as_text(entry["value"])
            else:
                value = entry["value"]
            patch.put(sheet, coordinate, value, label)
        except ValueError as error:
            failed.append(str(error))
    if not failed:
        patch.save(out)
    return failed, patch


# ---------- 保真自检 ----------

def compare_word(before, after):
    problems = []
    with zipfile.ZipFile(before) as a, zipfile.ZipFile(after) as b:
        for name in ("word/styles.xml", "word/numbering.xml", "word/theme/theme1.xml"):
            if (name in a.namelist()) and (name not in b.namelist()):
                problems.append(f"{name} 丢失")
        media = lambda z: sorted(z.getinfo(n).CRC for n in z.namelist() if "/media/" in n)
        if media(a) != media(b):
            problems.append("图片有变化")
    one, two = open_docx(before), open_docx(after)
    from lxml import etree
    layout = lambda d, tag: [etree.tostring(node) for node in d.element.body.iter(w(tag))]
    for tag, name in (("sectPr", "页面设置"), ("tblPr", "表格样式"), ("tblGrid", "列宽")):
        if layout(one, tag) != layout(two, tag):
            problems.append(f"{name}有变化")
    return problems, "页面设置、表格样式、列宽、图片与模板一致"


def compare_excel(before, after, touched):
    import openpyxl
    problems = []
    with zipfile.ZipFile(before) as a, zipfile.ZipFile(after) as b:
        if a.namelist() != b.namelist():
            problems.append("文件部件有增减")
        for name in a.namelist():
            if "worksheets/sheet" not in name and name != "xl/workbook.xml" and a.read(name) != b.read(name):
                problems.append(f"{name} 有变化")
    one, two = openpyxl.load_workbook(before), openpyxl.load_workbook(after)
    formulas = 0
    for left in one.worksheets:
        right = two[left.title]
        if {str(r) for r in left.merged_cells.ranges} != {str(r) for r in right.merged_cells.ranges}:
            problems.append(f"{left.title} 合并单元格有变化")
        if {k: v.width for k, v in left.column_dimensions.items()} != {k: v.width for k, v in right.column_dimensions.items()}:
            problems.append(f"{left.title} 列宽有变化")
        for row in left.iter_rows():
            for cell in row:
                other = right[cell.coordinate]
                formulas += cell.data_type == "f"
                if list(cell._style or [0] * 9) != list(other._style or [0] * 9):
                    problems.append(f"{left.title}!{cell.coordinate} 格式有变化")
                same = (getattr(cell.value, "text", cell.value) == getattr(other.value, "text", other.value))
                if (left.title, cell.coordinate) not in touched and not same:
                    problems.append(f"{left.title}!{cell.coordinate} 内容被意外改动")
    return problems, f"{formulas} 个公式、合并单元格、列宽、单元格格式及图片图表与模板一致"


# ---------- 主流程 ----------

def pick_spec(work, wanted):
    """找到要填的那份模板的字段清单。解析过多份模板时必须指明，免得编号对错表。"""
    lists = sorted((work / FIELDS).glob("*.json"))
    if not lists:
        die("还没有解析模板，请先运行 inspect_template.py")
    if wanted:
        known = WORD_NEW | WORD_OLD | EXCEL_NEW | EXCEL_OLD
        stem = Path(wanted).stem if Path(wanted).suffix.lower() in known else wanted
        lists = [path for path in lists if path.stem == stem] or [path for path in lists if stem in path.stem]
    if len(lists) != 1:
        die("请用 --template 指明是哪份模板：" + "、".join(path.stem for path in sorted((work / FIELDS).glob("*.json"))))
    return load_json(lists[0])


def main():
    setup()
    parser = argparse.ArgumentParser(description="核对并填写模板副本")
    parser.add_argument("--folder")
    parser.add_argument("--work")
    parser.add_argument("--template", help="模板文件名；只解析过一份模板时可省略")
    parser.add_argument("--values", required=True, help="填写内容.json")
    parser.add_argument("--out", help="成品文件名或完整路径；只写文件名时放进 写总结_输出")
    parser.add_argument("--year", help="所属年度，正文里的该年份不要求出处")
    parser.add_argument("--samples", nargs="*", default=[], help="历年范文的文件名，引用它们作事实来源时会提醒")
    parser.add_argument("--check-only", action="store_true")
    args = parser.parse_args()
    work = work_path(args.folder, args.work)
    spec, values = pick_spec(work, args.template), load_json(args.values)
    print(f"模板：{Path(spec['original']).name}\n")
    if sha256(spec["template"]) != spec["sha256"]:
        die("模板在解析之后被改过，请重新运行 inspect_template.py")
    evidence = Evidence(work, args.year, args.samples)
    known = {field["id"]: {**field, "kind": spec["kind"]} for field in spec["fields"]}

    errors, warns, plan, pending, skipped = [], [], [], [], []
    for key, entry in values.items():
        if key.startswith("_"):
            continue
        field = known.get(key)
        if field is None and isinstance(entry, dict) and "addr" in entry:  # 清单没识别出来的位置，按地址补填
            field = {"id": key, "type": "replace" if entry.get("find") else "cell", "addr": entry["addr"],
                     "find": entry.get("find"), "label": entry.get("label", entry["addr"]), "kind": spec["kind"]}
        if field is None:
            errors.append(f"没有字段 {key}")
            continue
        if not isinstance(entry, dict):
            errors.append(f"{key}：应写成对象，如 {{\"value\": …, \"source\": …}}")
            continue
        check_entry(field, entry, evidence, errors, warns)
        if "skip" in entry:
            skipped.append(f"{key} {field['label']}（{entry['skip']}）")
            continue
        if "pending" in entry:
            pending.append(f"{key} {field['label']}：{entry['pending']}")
        plan.append((field, entry))
    untouched = [f"{field['id']} {field['label']}" for key, field in known.items()
                 if key not in values and not field.get("reserved")]

    for title, items in (("未通过，必须先改", errors), ("请留意", warns), ("待补充", pending), ("有意留空", skipped),
                         ("清单里还没处理的字段", untouched)):
        if items:
            print(f"## {title}（{len(items)}）")
            for item in items:
                print("- " + item)
            print()
    if errors:
        print("没有写出任何文件。")
        sys.exit(1)
    if args.check_only:
        print("核对通过，可以写入。")
        return
    if not args.out:
        die("请用 --out 指定成品文件名")

    template = Path(spec["template"])
    out = Path(args.out)
    if not out.is_absolute():
        out = (Path(args.folder) / OUT_DIR if args.folder else work.parent) / out
    out = safe_output(out.with_suffix(template.suffix), protected_paths(work) | {template, Path(spec["original"])})
    if spec["kind"] == "word":
        failed = fill_word(spec, plan, out)
        problems, good = compare_word(template, out)
    else:
        failed, patch = fill_excel(spec, plan, out)
        if failed:
            die("；".join(failed))
        for note in patch.notes:
            print("- " + note)
        problems, good = compare_excel(template, out, patch.touched)
    for item in failed:
        print(f"没能写入，请人工处理：{item}")
    print("版式自检：" + ("；".join(problems[:10]) if problems else good))
    if sha256(spec["original"]) and spec["template"] == spec["original"] and sha256(template) != spec["sha256"]:
        die("原模板发生变化，请立即检查")
    print(f"成品：{out}")
    sys.exit(1 if failed or problems else 0)


if __name__ == "__main__":
    main()
