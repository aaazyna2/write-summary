# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "openpyxl", "lxml", "pypdfium2", "pillow", "pywin32; sys_platform == 'win32'"]
# ///
"""填表第一步：解析空白模板，列出所有待填字段、字数限制、可选项和公式。

  inspect_template.py --folder "D:\\素材" --template "D:\\素材\\考核表.docx"

结果写入工作目录的 字段清单/<模板名>.json，并打印成表格。旧格式（.doc/.xls/.wps/.et）会先转换。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import re
from pathlib import Path

from common import (
    EXCEL_NEW,
    EXCEL_OLD,
    FIELDS,
    WORD_NEW,
    WORD_OLD,
    Cell,
    DocxView,
    children,
    die,
    one_line,
    open_docx,
    para_text,
    parse_limit,
    prompts,
    save_json,
    segments,
    setup,
    sha256,
    w,
    work_path,
)

RESERVED = re.compile(r"签字|签名|签章|盖章|公章|评语|审核人|审批人|主管领导|"
                      r"(审核|审批|考核|评审|推荐|单位|部门|学院|学校|系部|组织|领导|党委|支部|小组|委员会|基层)[^，。\s]{0,6}意见")
PLACEHOLDER = re.compile(r"\{\{[^{}]+\}\}|【[^】]*填[^】]*】|\[[^\]]*填写[^\]]*\]|<[^<>]*填写[^<>]*>")
BOX = re.compile(r"[□☐○]")
DATE_GAP = re.compile(r"[ \u3000\xa0_]*年[ \u3000\xa0_]+月[ \u3000\xa0_]+日")
NOTE = re.compile(r"^(填表说明|填报说明|填写说明|注意事项|说明|备注|注)[：:\s]|填写要求|不得超过|请勿改动|另附")


def options_of(text):
    """拆出勾选项。兼容“□优秀 □合格”和“优秀□ 合格□”。"""
    flat = re.sub(r"\s+", " ", text).strip()
    first = BOX.search(flat)
    before = flat[:first.start()].strip(" ：:（(")
    if first.start() == 0 or before == "" or flat[first.start() - 1] in "：: （(" and not BOX.search(flat[-1]):
        items = re.findall(r"[□☐○☑☒]\s*([^□☐○☑☒]*)", flat)
    else:
        items = re.findall(r"([^□☐○☑☒\s：:]+)\s*[□☐○☑☒]", flat)
    return [item.strip(" 　、，,;；/）)") for item in items if item.strip(" 　、，,;；/）)")]


def underline_blanks(paragraph):
    """找“姓名：______”以及带下划线的空格。返回 [(起, 止, 标签)]。"""
    text, flags = "", []
    for _, piece, run in segments(paragraph):
        props = run.find(w("rPr")) if run is not None else None
        line = props.find(w("u")) if props is not None else None
        lined = line is not None and line.get(w("val"), "single") != "none"
        text += piece
        flags += [lined] * len(piece)
    date = DATE_GAP.search(text)
    if date:
        flags[date.start():date.end()] = [False] * (date.end() - date.start())
        text = text[:date.start()] + "x" * (date.end() - date.start()) + text[date.end():]
    marks = "".join("_" if char in "_＿" or (char in " \u3000\xa0\t" and flag) else "x" for char, flag in zip(text, flags))
    found = []
    for match in re.finditer(r"_{2,}", marks):
        label = re.split(r"[\s_＿，,；;。]+", text[:match.start()].rstrip(" ：:\u3000"))[-1]
        found.append((match.start(), match.end(), label))
    return found


def label_for(cell, cells, by_col):
    """给空白格找标签：矩阵式表格用“行名 / 列名”，普通表单取左侧最近的文字，再不行取上方表头。"""
    row = [other for other in cells if other.row == cell.row]
    filled = [bool(not other.blank and not other.extra.get("formula")) for other in row]
    left = [other for other in cells if other.col < cell.col and not other.blank
            and other.row <= cell.row < other.row + other.rowspan]
    above = [other for other in by_col.get(cell.col, []) if other.row < cell.row and not other.blank]
    top = above[-1] if above else None
    if len(row) >= 3 and filled == sorted(filled, reverse=True):
        shape, header, number = {other.col for other in row}, None, cell.row - 1
        while (line := [other for other in cells if other.row == number]) and shape <= {other.col for other in line}:
            header, number = line, number - 1
        if header and not any(other.blank for other in header):
            head = next(other.text for other in header if other.col == cell.col)
            return " / ".join(one_line(part, 24) for part in (left[0].text if left else "", head) if part)
    if left:
        return one_line(left[-1].text, 30)
    return one_line(top.text, 30) if top else "（未找到标签）"


def list_blocks(cells):
    """找“一行表头 + 至少两行空行”的登记区，合并成一个字段，免得逐格罗列。"""
    rows = {}
    for cell in cells:
        rows.setdefault(cell.row, []).append(cell)
    blocks, used = [], set()
    for number in sorted(rows):
        header = [cell for cell in rows[number] if cell.rowspan == 1]
        if number in used or len(header) < 2 or any(c.blank or len(c.text) > 40 for c in header):
            continue
        shape = [(cell.col, cell.colspan) for cell in header]
        body, current = [], number + 1
        while current in rows:
            line = rows[current]
            if [(cell.col, cell.colspan) for cell in line] != shape or any(cell.rowspan > 1 for cell in line):
                break
            fillable = [cell for cell in line if cell.blank]
            if not fillable or any(not cell.blank and not cell.extra.get("formula")
                                   and not (cell is line[0] and re.fullmatch(r"\s*\d+\s*", cell.text)) for cell in line):
                break
            body.append(current)
            current += 1
        if len(body) >= 2:
            sample = rows[body[0]]
            section = next((c.text for c in cells if c.rowspan > 1 and c.row <= number < c.row + c.rowspan
                            and c.col < header[0].col and not c.blank), "")
            blocks.append({"section": section, "header": header, "rows": body, "sample": sample})
            used.update(range(number, current))
    return blocks


def make_field(fields, **data):
    data = {"id": f"F{len(fields) + 1:02d}", **{k: v for k, v in data.items() if v not in (None, [], "", {})}}
    fields.append(data)
    return data


def list_field(fields, block, addr):
    columns = []
    for head, cell in zip(block["header"], block["sample"]):
        column = {"name": one_line(head.text, 40), "col": cell.col}
        if cell.extra.get("formula"):
            column["formula"] = True
        elif not cell.blank:
            column["serial"] = True
        limit = parse_limit(head.text)
        if limit:
            column["limit"] = limit
        if cell.extra.get("options"):
            column["options"] = cell.extra["options"]
        columns.append(column)
    make_field(fields, type="list", addr=addr, label=one_line(block["section"], 20) or "登记区",
               rows=block["rows"], columns=columns)


def table_fields(fields, cells, addr, is_word):
    by_col, covered = {}, set()
    for cell in cells:
        for col in range(cell.col, cell.col + cell.colspan):
            by_col.setdefault(col, []).append(cell)
    blocks = {row: block for block in list_blocks(cells) for row in block["rows"]}
    for cell in cells:
        block = blocks.get(cell.row)
        if block:
            if cell.row not in covered:
                list_field(fields, block, addr)
                covered.update(block["rows"])
            continue
        text = cell.text.strip()
        if cell.blank:
            label = label_for(cell, cells, by_col)
            near = next((c.text for c in cells if c.row == cell.row and c.col < cell.col and not c.blank
                         and parse_limit(c.text)), "")
            make_field(fields, type="cell", addr=cell.addr, label=label, limit=parse_limit(near) or parse_limit(label),
                       options=cell.extra.get("options"), format=cell.extra.get("format"),
                       reserved=bool(RESERVED.search(label)) or None)
            continue
        if cell.extra.get("formula"):
            continue
        if is_word:
            near = label_for(cell, cells, by_col)
            near = "" if near == "（未找到标签）" else near
            for paragraph in children(cell.tc, "p"):
                word_marks(fields, paragraph, cell.addr, near=near)
        elif BOX.search(text) and options_of(text):
            make_field(fields, type="check", addr=cell.addr, label=one_line(text, 30), options=options_of(text))
        elif PLACEHOLDER.search(text):
            for match in PLACEHOLDER.finditer(text):
                make_field(fields, type="replace", addr=cell.addr, find=match.group(), label=match.group().strip("{}【】[]<> "))
        limit = parse_limit(text)
        spare = is_word and sum(1 for p in children(cell.tc, "p") if not para_text(p).strip())
        colon = len(text) <= 60 and text.endswith(("：", ":"))
        neighbour_blank = any(c.row == cell.row and c.col == cell.col + cell.colspan and c.blank for c in cells)
        if not neighbour_blank and not PLACEHOLDER.search(text) and (spare or colon or (limit and cell.colspan > 1)):
            first = one_line(text.split("\n")[0], 40)
            make_field(fields, type="append", addr=cell.addr, label=first, limit=limit,
                       reserved=bool(RESERVED.search(first)) or None)


def word_marks(fields, paragraph, addr, near=""):
    """段落内的占位符、下划线空、日期空、勾选框。"""
    text = para_text(paragraph)
    for match in PLACEHOLDER.finditer(text):
        make_field(fields, type="replace", addr=addr, find=match.group(), label=match.group().strip("{}【】[]<> "))
    if DATE_GAP.search(text):
        lead = re.split(r"[\s_]{2,}", DATE_GAP.split(text)[0].strip())[-1]
        make_field(fields, type="date", addr=addr, label=one_line(lead, 24).strip("：:") or "日期",
                   reserved=bool(RESERVED.search(text)) or None)
    for number, (_, _, label) in enumerate(underline_blanks(paragraph), 1):
        make_field(fields, type="underline", addr=addr, index=number, label=label or near or "下划线空",
                   within=one_line(text, 80), reserved=bool(RESERVED.search(label)) or None)
    if text.strip() or not addr.count(".C"):  # 整格只有一个提示控件时，已作为空白格列出
        for number, control in enumerate(prompts(paragraph), 1):
            props = control.find(w("sdtPr"))
            named = [props.find(w(tag)).get(w("val")) for tag in ("alias", "tag") if props.find(w(tag)) is not None]
            make_field(fields, type="control", addr=addr, index=number, label=next(filter(None, named), "") or near
                       or one_line(text, 24) or "内容控件", options=[item.get(w("displayText")) or item.get(w("value"))
                                                                for item in props.iter(w("listItem"))])
    if BOX.search(text) and options_of(text):
        make_field(fields, type="check", addr=addr, label=one_line(BOX.split(text)[0], 30) or near or "勾选",
                   options=options_of(text), within=one_line(text, 80))


def inspect_word(path):
    doc = open_docx(path)
    view, fields, notes = DocxView(doc), [], []
    for kind, addr, item in view.order:
        if kind == "p":
            word_marks(fields, item, addr)
            text = para_text(item).strip()
            if NOTE.search(text):
                notes.append(f"{addr}：{one_line(text, 300)}")
        else:
            table_fields(fields, item.cells, item.addr, True)
            notes += [f"{cell.addr}：{one_line(cell.text, 300)}" for cell in item.cells if NOTE.search(cell.text.strip())]
    for control in doc.element.body.iter(w("sdt")):
        choices = [item.get(w("displayText")) or item.get(w("value")) for item in control.iter(w("listItem"))]
        if choices:
            notes.append(f"下拉控件的可选项：{'、'.join(filter(None, choices))}")
    protection = doc.settings.element.find(w("documentProtection"))
    if protection is not None and protection.get(w("enforcement")) in ("1", "true", "on"):
        notes.append("模板启用了编辑保护，限制编辑的设置会原样保留")
    return fields, notes


def dropdowns(book, sheet):
    from openpyxl.utils import range_boundaries
    found = []
    for rule in sheet.data_validations.dataValidation:
        if rule.type != "list" or not rule.formula1:
            continue
        formula, options = rule.formula1, []
        if formula.startswith('"'):
            options = [item.strip() for item in formula.strip('"').split(",")]
        else:
            ref = formula.lstrip("=")
            if ref in book.defined_names:
                ref = book.defined_names[ref].attr_text
            name, _, area = ref.rpartition("!")
            source = book[name.strip("'")] if name else sheet
            try:
                left, top, right, bottom = range_boundaries(area.replace("$", ""))
                options = [str(cell.value) for row in source.iter_rows(top, bottom, left, right) for cell in row
                           if cell.value is not None]
            except Exception:
                options = []
        found.append((rule.sqref, options))
    return found


def inspect_excel(path):
    import openpyxl
    book = openpyxl.load_workbook(str(path))
    fields, notes = [], []
    for sheet in book.worksheets:
        if sheet.sheet_state != "visible":
            notes.append(f"工作表“{sheet.title}”是隐藏的，未列字段")
            continue
        merged, inside = {}, set()
        for area in sheet.merged_cells.ranges:
            merged[(area.min_row, area.min_col)] = area
            inside.update((r, c) for r in range(area.min_row, area.max_row + 1) for c in range(area.min_col, area.max_col + 1))
        rules = dropdowns(book, sheet)
        cells, formulas = [], 0
        for row in sheet.iter_rows(max_row=min(sheet.max_row, 1000)):
            for cell in row:
                key = (cell.row, cell.column)
                if key in inside and key not in merged:
                    continue
                text = "" if cell.value is None else str(cell.value)
                formula = text.startswith("=") or cell.data_type == "f"
                formulas += formula
                options = next((opts for area, opts in rules if cell.coordinate in area), None)
                border = cell.border
                framed = any(side is not None and side.style for side in (border.left, border.right, border.top, border.bottom))
                if not text.strip():
                    if sheet.protection.sheet and cell.protection.locked:
                        continue
                    if not (framed or options or key in merged):
                        left = sheet.cell(cell.row, cell.column - 1).value if cell.column > 1 else None
                        if not (isinstance(left, str) and left.strip().endswith(("：", ":"))):
                            continue
                area = merged.get(key)
                extra = {"formula": formula, "options": options,
                         "format": None if cell.number_format == "General" else cell.number_format}
                cells.append(Cell(f"{sheet.title}!{cell.coordinate}", None, cell.row, cell.column,
                                  area.max_col - area.min_col + 1 if area else 1, text,
                                  area.max_row - area.min_row + 1 if area else 1, extra))
                if NOTE.search(text.strip()):
                    notes.append(f"{sheet.title}!{cell.coordinate}：{one_line(text, 300)}")
        table_fields(fields, cells, sheet.title, False)
        if formulas:
            notes.append(f"工作表“{sheet.title}”有 {formulas} 个公式单元格，自动计算，不填写")
        if sheet.protection.sheet:
            notes.append(f"工作表“{sheet.title}”有保护，锁定单元格已排除")
    return fields, notes


def main():
    setup()
    parser = argparse.ArgumentParser(description="解析空白模板")
    parser.add_argument("--template", required=True)
    parser.add_argument("--folder")
    parser.add_argument("--work")
    args = parser.parse_args()
    template = Path(args.template).expanduser().resolve()
    if not template.is_file():
        die(f"模板不存在：{template}")
    work = work_path(args.folder or template.parent, args.work)
    source, suffix = template, template.suffix.lower()
    if suffix in WORD_OLD | EXCEL_OLD:
        from office import transform
        source = work / "格式转换" / (template.stem + (".docx" if suffix in WORD_OLD else ".xlsx"))
        try:
            transform(template, source)
        except RuntimeError as error:
            die(str(error))
        print(f"旧格式模板已转换为 {source.name}，成品将是 {source.suffix} 格式。\n")
    if source.suffix.lower() in WORD_NEW:
        kind, (fields, notes) = "word", inspect_word(source)
    elif source.suffix.lower() in EXCEL_NEW:
        kind, (fields, notes) = "excel", inspect_excel(source)
    else:
        die("模板只支持 Word 和 Excel。PDF 表单请先让用户提供 Word 版。")
    target = work / FIELDS / (template.stem + ".json")
    target.parent.mkdir(exist_ok=True)
    save_json(target, {"template": str(source), "original": str(template), "sha256": sha256(source),
                              "kind": kind, "fields": fields, "notes": notes})
    print(f"# 模板：{template.name}｜{len(fields)} 个待填字段\n\n| 编号 | 位置 | 标签 | 类型 | 限制与选项 |\n|---|---|---|---|---|")
    names = {"cell": "空白格", "append": "接在标签后", "replace": "占位符", "underline": "下划线空", "date": "日期空",
             "check": "勾选", "control": "内容控件", "list": "多行登记"}
    for field in fields:
        extra = []
        if field.get("limit"):
            low, high = field["limit"]
            extra.append(f"{low or ''}{'–' if low and high else '至少' if low else '≤'}{high or ''}字")
        if field.get("options"):
            extra.append("选项：" + "、".join(field["options"][:12]))
        if field.get("format"):
            extra.append(f"格式 {field['format']}")
        if field["type"] == "list":
            extra.append(f"{len(field['rows'])} 行；列：" + "、".join(
                column["name"] + ("（公式）" if column.get("formula") else "（序号）" if column.get("serial") else "")
                for column in field["columns"]))
        if field.get("reserved"):
            extra.append("签批栏，默认留空")
        place = field["addr"] + (f"（第 {field['rows'][0]}–{field['rows'][-1]} 行）" if field["type"] == "list" else "")
        print(f"| {field['id']} | {place} | {field['label']} | {names[field['type']]} | {'；'.join(extra)} |".replace("\n", " "))
    if notes:
        print("\n## 模板里的说明与限制")
        for note in notes:
            print("- " + note)
    print(f"\n字段清单：{target}")


if __name__ == "__main__":
    main()
