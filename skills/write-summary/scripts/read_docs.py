# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "openpyxl", "python-pptx", "pypdfium2", "pillow", "lxml", "pywin32; sys_platform == 'win32'"]
# ///
"""第二步：把素材提取成带定位的纯文本，存到工作目录，再按需精读。

  read_docs.py --folder "D:\\素材"                            提取全部可读文件，只打印概览
  read_docs.py --folder "D:\\素材" --files 考核通知 论文清单   只处理文件名包含这些词的
  read_docs.py --folder "D:\\素材" --files 考核通知 --show     提取并打印正文
  read_docs.py --folder "D:\\素材" --transcript 证书.jpg 转写.txt   把看图得到的文字登记为该图片的内容

定位写法：Word 段落 [P3]、表格行 [T1.R2]；Excel 行 [工作表!5]；PDF [第3页]；PPT [第5张]；文本 [L12]。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import re
from datetime import date, datetime, time
from pathlib import Path

from common import (
    EXCEL_NEW,
    EXCEL_OLD,
    INDEX,
    INVENTORY,
    OLD,
    PPT_NEW,
    READABLE,
    TEXT,
    WORD_NEW,
    WORD_OLD,
    DocxView,
    die,
    load_json,
    one_line,
    open_docx,
    para_text,
    save_json,
    setup,
    w,
    word_count,
    work_path,
)

MAX_ROWS = 3000
CLASSIFIED = re.compile(r"(绝密|机密|秘密)\s*[★☆]")
SENSITIVE = [("身份证号", re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")),
             ("手机号", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
             ("银行卡号", re.compile(r"(?<!\d)62\d{14,17}(?!\d)"))]


def read_docx(path):
    doc = open_docx(path)
    out = []
    for kind, addr, item in DocxView(doc).order:
        if kind == "p":
            text = para_text(item).strip()
            if text:
                out.append(f"[{addr}] " + text.replace("\n", " / "))
        else:
            rows = {}
            for cell in item.cells:
                if not cell.blank:
                    rows.setdefault(cell.row, []).append(f"C{cell.col}: " + re.sub(r"\s*\n\s*", " / ", cell.text.strip()))
            out += [f"[{addr}.R{number}] " + " | ".join(cells) for number, cells in sorted(rows.items())]
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes"):
            from lxml import etree
            root = etree.fromstring(rel.target_part.blob)
            for number, note in enumerate(root.iter(w("footnote")), 1):
                text = "".join(para_text(p) for p in note.iter(w("p"))).strip()
                if text:
                    out.append(f"[脚注{number}] {text}")
    return out


def show_value(cell):
    value = cell.value
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d") if value.time() == time(0) else value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, (int, float)):
        if "%" in (cell.number_format or ""):
            return format(round(value * 100, 6), ".10g") + "%"
        return format(value, ".12g")
    return re.sub(r"\s*\n\s*", " / ", str(value).strip())


def read_xlsx(path):
    import openpyxl
    values = openpyxl.load_workbook(str(path), data_only=True)
    formulas = openpyxl.load_workbook(str(path))
    out = []
    for sheet in values.worksheets:
        state = "" if sheet.sheet_state == "visible" else "（隐藏工作表）"
        out.append(f"## 工作表 {sheet.title}{state}")
        for number, row in enumerate(sheet.iter_rows(), 1):
            if number > MAX_ROWS:
                out.append(f"## 只提取了前 {MAX_ROWS} 行，后面还有")
                break
            cells = []
            for cell in row:
                if cell.value is not None and str(cell.value).strip():
                    cells.append(f"{cell.column_letter}: {show_value(cell)}")
                else:
                    raw = formulas[sheet.title][cell.coordinate].value
                    if isinstance(raw, str) and raw.startswith("="):
                        cells.append(f"{cell.column_letter}: （公式未计算 {raw}）")
            if cells:
                out.append(f"[{sheet.title}!{row[0].row}] " + " | ".join(cells))
    return out


def read_pptx(path):
    from pptx import Presentation

    def texts(shapes):
        for shape in shapes:
            if shape.shape_type == 6:
                yield from texts(shape.shapes)
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    yield " | ".join(one_line(cell.text, 500) for cell in row.cells)
            elif shape.has_text_frame and shape.text_frame.text.strip():
                yield re.sub(r"\s*[\n\v]\s*", " / ", shape.text_frame.text.strip())

    out = []
    for number, slide in enumerate(Presentation(str(path)).slides, 1):
        out += [f"[第{number}张] {text}" for text in texts(slide.shapes)]
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            out.append(f"[第{number}张] 备注：" + one_line(slide.notes_slide.notes_text_frame.text, 2000))
    return out


def read_pdf(path, image_dir, stem):
    import pypdfium2

    from office import render_pdf
    document = pypdfium2.PdfDocument(str(path))
    out, empty = [], []
    for number in range(len(document)):
        text = document[number].get_textpage().get_text_bounded().replace("\r", "")
        lines = [line.strip() for line in text.split("\n") if line.strip()]
        if sum(map(len, lines)) < 10:
            empty.append(number + 1)
        out += [f"[第{number + 1}页] {line}" for line in lines]
    total = len(document)
    document.close()
    images = []
    if empty and len(empty) >= total / 2:
        image_dir.mkdir(parents=True, exist_ok=True)
        _, images = render_pdf(path, image_dir, stem, pages=10)
    return out, empty, images


def read_text(path):
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        for encoding in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(encoding)
                break
            except UnicodeDecodeError:
                text = raw.decode("utf-8", "replace")
    return [f"[L{number}] {line.strip()}" for number, line in enumerate(text.splitlines(), 1) if line.strip()]


def extract(path, rel, work):
    """返回索引记录；正文写入 提取文本/。"""
    suffix, flat = path.suffix.lower(), re.sub(r"[\\/]", "__", rel)
    record = {"path": rel, "status": "已提取"}
    source = path
    if suffix in OLD:
        from office import transform
        target = ".docx" if suffix in WORD_OLD else ".xlsx" if suffix in EXCEL_OLD else ".pptx"
        source = work / "格式转换" / (flat + target)
        if not source.exists():
            transform(path, source)
        record["converted"] = source.relative_to(work).as_posix()
        suffix = target
    if suffix in WORD_NEW:
        lines = read_docx(source)
    elif suffix in EXCEL_NEW:
        lines = read_xlsx(source)
    elif suffix in PPT_NEW:
        lines = read_pptx(source)
    elif suffix in TEXT:
        lines = read_text(source)
    else:
        lines, empty, images = read_pdf(source, work / "扫描页", Path(flat).stem)
        if images:
            record["images"] = [image.relative_to(work).as_posix() for image in images]
            record["status"] = "扫描件，需看图识别"
        elif empty:
            record["status"] = f"已提取，但第 {'、'.join(map(str, empty[:8]))} 页没有文字"
    text = "\n".join(lines)
    record["classified"] = bool(CLASSIFIED.search(text[:1500]))
    record["words"] = word_count(re.sub(r"(?m)^\[[^\]]+\]\s?", "", text))
    record["sensitive"] = {name: len(pattern.findall(text)) for name, pattern in SENSITIVE if pattern.search(text)}
    return record, text, flat


def add_transcript(rel, text_file, inventory, index, work):
    hits = [path for path in inventory if path == rel or Path(path).name == rel]
    if len(hits) != 1:
        die(f"素材里{'没有' if not hits else '有多个'}：{rel}")
    rel = hits[0]
    lines = [line.strip() for line in Path(text_file).read_text(encoding="utf-8-sig").splitlines() if line.strip()]
    target = work / "提取文本" / (re.sub(r"[\\/]", "__", rel) + ".txt")
    text = "\n".join(f"[L{number}] {line}" for number, line in enumerate(lines, 1))
    target.write_text(text, encoding="utf-8")
    index[rel] = {"path": rel, "status": "看图转写，关键数字请用户核对", "text": target.relative_to(work).as_posix(),
                  "words": word_count(text), "sensitive": {}, "sha256": inventory[rel]["sha256"]}
    print(f"已登记 {rel} 的转写文字，共 {len(lines)} 行。")


def main():
    setup()
    parser = argparse.ArgumentParser(description="提取素材文本")
    parser.add_argument("--folder", required=True)
    parser.add_argument("--work")
    parser.add_argument("--files", nargs="*", help="文件名包含的词；不写则处理全部")
    parser.add_argument("--show", action="store_true", help="打印正文")
    parser.add_argument("--max-chars", type=int, default=12000, help="--show 时每个文件最多打印多少字符")
    parser.add_argument("--transcript", nargs=2, metavar=("素材", "转写.txt"), help="登记图片或扫描件的转写文字")
    parser.add_argument("--allow-classified", action="store_true", help="用户明确同意后才可读取带密级标志的文件")
    args = parser.parse_args()
    folder = Path(args.folder).expanduser().resolve()
    work = work_path(folder, args.work)
    if not (work / INVENTORY).exists():
        die("还没有盘点，请先运行 scan_folder.py")
    inventory = {item["path"]: item for item in load_json(work / INVENTORY)["files"]}
    index_path = work / INDEX
    index = {item["path"]: item for item in load_json(index_path)["files"]} if index_path.exists() else {}
    (work / "提取文本").mkdir(exist_ok=True)
    if args.transcript:
        add_transcript(*args.transcript, inventory, index, work)
        return save_json(index_path, {"folder": str(folder), "files": list(index.values())})
    wanted = [path for path, item in inventory.items() if item["type"] in READABLE
              and (not args.files or any(word in path for word in args.files))]
    if not wanted:
        die("没有匹配到可读文件")

    print("| 文件 | 字数 | 状态 |\n|---|---|---|")
    texts = {}
    for rel in wanted:
        item, old = inventory[rel], index.get(rel)
        if item["category"] == "疑似涉密" and not args.allow_classified:
            print(f"| {rel} | — | 文件名疑似涉密，未读取，请先问用户 |")
            continue
        if old and old.get("sha256") == item["sha256"] and old.get("text"):
            record = old
            texts[rel] = (work / old["text"]).read_text(encoding="utf-8")
        else:
            try:
                record, text, flat = extract(folder / rel, rel, work)
            except Exception as error:
                index[rel] = {"path": rel, "status": f"读取失败：{one_line(str(error), 120)}"}
                print(f"| {rel} | — | {index[rel]['status']} |")
                continue
            record["sha256"] = item["sha256"]
            if record["classified"] and not args.allow_classified:
                index[rel] = {"path": rel, "status": "正文带密级标志，未保存内容，请先问用户"}
                print(f"| {rel} | — | {index[rel]['status']} |")
                continue
            target = work / "提取文本" / (flat + ".txt")
            target.write_text(text, encoding="utf-8")
            record["text"] = target.relative_to(work).as_posix()
            index[rel], texts[rel] = record, text
        extra = "；含" + "、".join(f"{k}{v}处" for k, v in record["sensitive"].items()) if record["sensitive"] else ""
        print(f"| {rel} | {record['words']} | {record['status']}{extra} |")
        for image in record.get("images", []):
            print(f"| ↳ 待看图 | | {work / image} |")
    save_json(index_path, {"folder": str(folder), "files": list(index.values())})
    print(f"\n提取文本保存在：{work / '提取文本'}")
    pictures = [item["path"] for item in inventory.values() if item["category"] == "图片"]
    if pictures and not args.files:
        print(f"另有 {len(pictures)} 张图片需要看图识别：" + "、".join(pictures[:20]))
    if args.show:
        for rel, text in texts.items():
            print(f"\n===== {rel} =====\n{text[:args.max_chars]}")
            if len(text) > args.max_chars:
                print(f"（只显示前 {args.max_chars} 个字符，全文共 {len(text)}，请直接读提取文本文件）")


if __name__ == "__main__":
    main()
