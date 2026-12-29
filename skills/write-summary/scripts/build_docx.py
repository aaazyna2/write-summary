# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "lxml"]
# ///
"""写总结：把核对通过的草稿排成 Word。来源标注自动去掉，另存为新文件。

  build_docx.py --folder "D:\\素材" --draft 草稿.md --out 2026年度工作总结.docx --year 2026 --like 2025年总结.docx

--like  照某份范文的页面设置、标题和正文格式排版；不写则用公文常用版式。
草稿写法：# 总标题；^^ 居中的署名或副题；## 一级标题；### 二级标题；- 列表；| 表格 |；>>> 右对齐落款；**加粗**
"""
import sys

sys.dont_write_bytecode = True
import argparse
import copy
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

from check_draft import clean, run, samples_text
from common import (
    INDEX,
    OUT_DIR,
    Evidence,
    children,
    die,
    load_json,
    one_line,
    open_docx,
    para_text,
    protected_paths,
    safe_output,
    setup,
    w,
    work_path,
)

H1 = re.compile(r"^[一二三四五六七八九十]+、")
H2 = re.compile(r"^（[一二三四五六七八九十]+）")
NUMBERING = re.compile(r"^([一二三四五六七八九十]+、|（[一二三四五六七八九十]+）)")


def parse(draft):
    out, table = [], []

    def flush():
        if table:
            rows = [[cell.strip() for cell in line.strip().strip("|").split("|")] for line in table]
            out.append(("table", [row for row in rows if not all(re.fullmatch(r":?-+:?", cell) for cell in row)]))
            table.clear()

    for line in clean(draft).split("\n"):
        text = line.strip()
        if text.startswith("|"):
            table.append(text)
            continue
        flush()
        if not text:
            continue
        for mark, kind in (("### ", "h2"), ("## ", "h1"), ("# ", "title"), ("^^", "center"), (">>>", "right")):
            if text.startswith(mark):
                out.append((kind, text[len(mark):].strip()))
                break
        else:
            out.append(("body", re.sub(r"^[-*]\s+", "", text)))
    flush()
    return out


def installed(name):
    if sys.platform != "win32":
        return False
    import winreg
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                for index in range(winreg.QueryInfoKey(key)[1]):
                    if name in winreg.EnumValue(key, index)[0]:
                        return True
        except OSError:
            continue
    return False


# ---------- 照范文排版 ----------

def learn(doc):
    """从范文里各取一个代表段落：总标题、署名、一级标题、二级标题、正文、落款。"""
    paragraphs = [p for p in children(doc.element.body, "p") if para_text(p).strip()]
    if not paragraphs:
        die("范文里没有正文段落，无法参照排版")

    def jc(p):
        node = p.find(f"{w('pPr')}/{w('jc')}")
        return node.get(w("val")) if node is not None else ""

    def centered(p):
        if jc(p) == "center":
            return True
        style = p.find(f"{w('pPr')}/{w('pStyle')}")
        return style is not None and style.get(w("val"), "").lower() in ("title", "a3", "a5")

    long = [p for p in paragraphs if len(para_text(p)) >= 40 and not centered(p)]

    def look(p):
        props = p.find(w("pPr"))
        run_ = next(p.iter(w("r")), None)
        rpr = run_.find(w("rPr")) if run_ is not None else None
        size = rpr.find(w("sz")).get(w("val")) if rpr is not None and rpr.find(w("sz")) is not None else ""
        style = props.find(w("pStyle")).get(w("val")) if props is not None and props.find(w("pStyle")) is not None else ""
        return style, size, jc(p)
    common = Counter(look(p) for p in long).most_common(1)
    body = next(p for p in long if look(p) == common[0][0]) if common else paragraphs[-1]
    title = next((p for p in paragraphs[:4] if centered(p)), paragraphs[0])
    after = paragraphs[paragraphs.index(title) + 1:]
    found = {"title": title, "body": body}
    found["center"] = next((p for p in after[:3] if centered(p)), None)
    heading_style = lambda p, level: re.fullmatch(rf"(heading ?)?{level}", (look(p)[0] or "").lower()) is not None
    short = [p for p in after if len(para_text(p)) <= 45]
    found["h1"] = next((p for p in short if H1.match(para_text(p).strip()) or heading_style(p, 1)), None)
    found["h2"] = next((p for p in short if H2.match(para_text(p).strip()) or heading_style(p, 2)), None)
    found["right"] = next((p for p in paragraphs[-3:] if jc(p) in ("right", "end")), None)
    return found


def like_paragraph(model, text, bold_rpr=None):
    """复制范文段落的格式，写入新文字。"""
    fresh = model.makeelement(w("p"), {})
    props = model.find(w("pPr"))
    if props is not None:
        props = copy.deepcopy(props)
        for tag in ("sectPr", "numPr", "pageBreakBefore"):
            for node in props.findall(w(tag)):
                props.remove(node)
        fresh.append(props)
    sized = [r for r in model.iter(w("r")) if "".join(t.text or "" for t in r.iter(w("t"))).strip()]
    source = max(sized, key=lambda r: len("".join(t.text or "" for t in r.iter(w("t")))), default=None)
    rpr = source.find(w("rPr")) if source is not None else None
    for index, piece in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not piece:
            continue
        run_ = fresh.makeelement(w("r"), {})
        own = copy.deepcopy(rpr) if rpr is not None else run_.makeelement(w("rPr"), {})
        for tag in ("highlight", "color") if index % 2 == 0 else ("highlight",):
            for node in own.findall(w(tag)):
                own.remove(node)
        if index % 2 and own.find(w("b")) is None:
            fonts = own.find(w("rFonts"))
            bold = own.makeelement(w("b"), {})
            own.insert(1 if fonts is not None else 0, bold)
        if len(own):
            run_.append(own)
        node = run_.makeelement(w("t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
        node.text = piece
        run_.append(node)
        fresh.append(run_)
    return fresh


def build_like(sample, parts, out):
    doc = open_docx(sample)
    for key in [key for key, rel in doc.part.rels.items() if rel.reltype.endswith("/vbaProject")]:
        doc.part.rels.pop(key)  # 成稿是 .docx，不能带着范文里的宏
    models = learn(doc)
    body = doc.element.body
    models = {kind: copy.deepcopy(p) if p is not None else None for kind, p in models.items()}
    final = body.find(w("sectPr"))
    for child in list(body):
        if child is not final:
            body.remove(child)
    notes = [f"范文里没有可参照的{name}，已用正文格式代替" for kind, name in
             (("h1", "一级标题"), ("h2", "二级标题")) if models[kind] is None and any(k == kind for k, _ in parts)]
    for kind, content in parts:
        if kind == "table":
            element = simple_table(doc, content, models["body"])._tbl
            body.remove(element)
        else:
            model = models.get(kind)
            element = like_paragraph(model if model is not None else models["body"], content)
            if model is None and kind in ("center", "right"):
                align(element, kind)
        final.addprevious(element) if final is not None else body.append(element)
    if models.get("title") is not None:
        doc.core_properties.title = next((text for kind, text in parts if kind == "title"), "")
    doc.core_properties.created = doc.core_properties.modified = datetime.now()
    leftovers = []
    for section in doc.sections:
        for area in (section.header, section.footer):
            text = "".join(p.text for p in area.paragraphs).strip()
            if text and not re.fullmatch(r"[\s\d\-—–第页共]*", text):
                leftovers.append(text)
    if leftovers:
        notes.append("页眉页脚沿用了范文文字，请检查是否过期：" + "；".join(dict.fromkeys(leftovers)))
    doc.save(str(out))
    return notes


def align(element, value):
    props = element.find(w("pPr"))
    if props is None:
        props = element.makeelement(w("pPr"), {})
        element.insert(0, props)
    for tag in ("jc", "ind"):
        for node in props.findall(w(tag)):
            props.remove(node)
    node = props.makeelement(w("jc"), {w("val"): value})
    mark = props.find(w("rPr"))
    mark.addprevious(node) if mark is not None else props.append(node)


def simple_table(doc, rows, model=None):
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.shared import Pt
    width = max(map(len, rows))
    table = doc.add_table(rows=0, cols=width)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders = table._tbl.tblPr.makeelement(w("tblBorders"), {})
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(borders.makeelement(w(side), {w("val"): "single", w("sz"): "4", w("space"): "0", w("color"): "auto"}))
    layout = table._tbl.tblPr.find(w("tblLayout"))
    layout.addprevious(borders) if layout is not None else table._tbl.tblPr.append(borders)
    for number, row in enumerate(rows):
        cells = table.add_row().cells
        for cell, text in zip(cells, row + [""] * (width - len(row))):
            paragraph = cell.paragraphs[0]
            run_ = paragraph.add_run(text.replace("**", ""))
            run_.bold = number == 0 or None
            run_.font.size = Pt(12)
            run_.font.name = "Times New Roman"
            run_._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "仿宋")
            paragraph.paragraph_format.alignment = 1 if len(text) <= 14 else 0
    return table


# ---------- 公文常用版式 ----------

def build_default(parts, out):
    import docx
    from docx.enum.text import WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    pick = lambda *names: next((name for name in names if installed(name)), names[-1])
    fonts = {"title": pick("方正小标宋简体", "方正小标宋_GBK", "华文中宋", "宋体"), "h1": "黑体",
             "h2": pick("楷体_GB2312", "楷体"), "body": pick("仿宋_GB2312", "仿宋")}
    doc = docx.Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin, section.bottom_margin = Cm(3.7), Cm(3.5)
    section.left_margin, section.right_margin = Cm(2.8), Cm(2.6)

    def style(run_, font, size, bold=None):
        run_.font.name, run_.font.size, run_.bold = "Times New Roman", Pt(size), bold
        run_._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)

    previous = None
    for kind, content in parts:
        if kind == "table":
            simple_table(doc, content)
            previous = kind
            continue
        paragraph = doc.add_paragraph()
        shape = paragraph.paragraph_format
        shape.space_before = shape.space_after = Pt(0)
        shape.line_spacing_rule, shape.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(35 if kind == "title" else 28)
        if kind in ("title", "center"):
            shape.alignment = 1
            shape.space_after = Pt(14 if kind == "center" else 7)
        elif kind == "right":
            shape.alignment = 2
            shape.right_indent = Pt(32)
            shape.space_before = Pt(28) if previous != "right" else Pt(0)
        else:
            shape.alignment = 3
            indent = paragraph._p.get_or_add_pPr().get_or_add_ind()
            indent.set(w("firstLineChars"), "200")
            indent.set(w("firstLine"), "640")
            shape.keep_with_next = kind in ("h1", "h2") or None
        for index, piece in enumerate(re.split(r"\*\*(.+?)\*\*", content)):
            if piece:
                style(paragraph.add_run(piece), fonts.get(kind, fonts["body"]), 22 if kind == "title" else 16,
                      True if index % 2 else None)
        previous = kind
    footer = section.footer.paragraphs[0]
    footer.alignment = 1
    for kind, text in (("t", "— "), ("begin", None), ("instr", " PAGE "), ("end", None), ("t", " —")):
        run_ = footer.add_run(text if kind == "t" else "")
        style(run_, "宋体", 14)
        if kind == "instr":
            node = run_._r.makeelement(w("instrText"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
            node.text = text
            run_._r.append(node)
        elif kind != "t":
            run_._r.append(run_._r.makeelement(w("fldChar"), {w("fldCharType"): kind}))
    doc.core_properties.title = next((text for kind, text in parts if kind == "title"), "")
    doc.core_properties.author = ""
    doc.save(str(out))
    return [f"版式：标题{fonts['title']}二号，正文{fonts['body']}三号，行距 28 磅"]


def main():
    setup()
    parser = argparse.ArgumentParser(description="草稿排成 Word")
    parser.add_argument("--folder")
    parser.add_argument("--work")
    parser.add_argument("--draft", required=True)
    parser.add_argument("--out", required=True, help="成品文件名或完整路径")
    parser.add_argument("--like", help="照哪份范文排版（文件名）")
    parser.add_argument("--year")
    parser.add_argument("--samples", nargs="*", default=[])
    args = parser.parse_args()
    work = work_path(args.folder, args.work)
    draft = Path(args.draft).read_text(encoding="utf-8-sig")
    evidence = Evidence(work, args.year, args.samples)
    result = run(draft, evidence, samples_text(evidence))
    if result["errors"]:
        print("草稿还有对不上出处的内容，先不出成稿：")
        for item in result["errors"]:
            print("- " + item)
        sys.exit(1)

    out = Path(args.out)
    if not out.is_absolute():
        out = (Path(args.folder) / OUT_DIR if args.folder else work.parent) / out
    out = safe_output(out.with_suffix(".docx"), protected_paths(work))
    parts = parse(draft)
    if args.like:
        path, reason = evidence.resolve(args.like)
        if path is None:
            die(reason)
        index = load_json(work / INDEX)
        record = evidence.files[path]
        sample = work / record["converted"] if record.get("converted") else Path(index["folder"]) / path
        if sample.suffix.lower() not in (".docx", ".docm"):
            die("只能参照 Word 范文排版")
        notes = [f"版式参照：{path}"] + build_like(sample, parts, out)
    else:
        notes = build_default(parts, out)
    for note in notes:
        print("- " + note)
    if result["pending"]:
        print(f"- 文中还有 {len(result['pending'])} 处待补充或待核实：" + "、".join(one_line(item, 30) for item in result["pending"]))
    print(f"- 字数：{result['words']}")
    print(f"成品：{out}")


if __name__ == "__main__":
    main()
