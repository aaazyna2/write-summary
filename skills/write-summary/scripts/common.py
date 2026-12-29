"""写总结 · 公共模块：路径约定、字数统计、Word 定位、来源核对。

被其他脚本导入，不单独运行。只读原始素材，任何写入都落在输出目录。
"""
import ast
import hashlib
import io
import json
import math
import re
import sys
import unicodedata
import zipfile
from pathlib import Path

OUT_DIR = "写总结_输出"
WORK_DIR = "_工作文件"
INVENTORY = "盘点.json"
INDEX = "提取索引.json"
FIELDS = "字段清单"  # 每份模板一个 JSON，互不覆盖

WORD_NEW, EXCEL_NEW, PPT_NEW = {".docx", ".docm"}, {".xlsx", ".xlsm"}, {".pptx", ".pptm"}
WORD_OLD, EXCEL_OLD, PPT_OLD = {".doc", ".wps", ".rtf", ".wpt", ".dot"}, {".xls", ".et"}, {".ppt", ".dps"}
OLD = WORD_OLD | EXCEL_OLD | PPT_OLD
TEXT = {".txt", ".md", ".markdown", ".csv", ".tsv"}
IMAGE = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff", ".heic"}
ARCHIVE = {".zip", ".rar", ".7z"}
READABLE = WORD_NEW | EXCEL_NEW | PPT_NEW | OLD | TEXT | {".pdf"}


def setup():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def die(message, code=2):
    print("错误：" + message)
    sys.exit(code)


def work_path(folder=None, work=None):
    """工作目录：默认 <素材文件夹>/写总结_输出/_工作文件。"""
    if work:
        path = Path(work)
    elif folder:
        path = Path(folder) / OUT_DIR / WORK_DIR
    else:
        die("需要 --folder 或 --work")
    path.mkdir(parents=True, exist_ok=True)
    return path.resolve()


def sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_json(path):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        die(f"找不到 {path}")
    except json.JSONDecodeError as error:
        die(f"{path} 不是合法 JSON：第 {error.lineno} 行 {error.msg}")


def save_json(path, data):
    Path(path).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def protected_paths(work):
    """盘点过的原始素材，任何脚本都不得写到这些路径上。"""
    inventory = Path(work) / INVENTORY
    if not inventory.exists():
        return set()
    data = load_json(inventory)
    return {(Path(data["folder"]) / item["path"]).resolve() for item in data["files"]}


def safe_output(path, forbidden=()):
    """避开原始文件；同名文件已存在时自动加 _v2、_v3，不覆盖。"""
    path = Path(path).resolve()
    if path in {Path(item).resolve() for item in forbidden}:
        die(f"输出路径与原始文件相同，已拒绝：{path}")
    path.parent.mkdir(parents=True, exist_ok=True)
    candidate, number = path, 2
    while candidate.exists():
        candidate = path.with_name(f"{path.stem}_v{number}{path.suffix}")
        number += 1
    return candidate


# ---------- 文本与数字 ----------

CJK = r"\u2e80-\u303f\u3040-\u30ff\u3100-\u312f\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef"
WORD_UNIT = re.compile(rf"[{CJK}‘’“”—…]|[^\s{CJK}‘’“”—…]+")
NUMBER = re.compile(r"(?<![\d.])(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?")


def word_count(text):
    """近似 Word 的“字数”：中文字符与标点各计 1，连续西文或数字计 1。"""
    return len(WORD_UNIT.findall(text))


def display_width(text):
    return sum(2 if unicodedata.east_asian_width(char) in "WFA" else 1 for char in text)


def canon(raw):
    raw = raw.replace(",", "")
    if len(raw) > 15:
        return raw
    value = float(raw)
    return str(int(value)) if value == int(value) else format(value, ".10g")


def numbers(text):
    return [canon(match.group()) for match in NUMBER.finditer(unicodedata.normalize("NFKC", text))]


def squash(text):
    """去空白、统一全半角，用于判断“原文里有没有这句话”。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)).lower()


def parse_limit(text):
    """识别“限300字”“不超过500字”“800-1000字”一类要求，返回 (下限, 上限)。"""
    text = unicodedata.normalize("NFKC", text)
    match = re.search(r"(\d{2,5})\s*[-—~至到]+\s*(\d{2,5})\s*字", text)
    if match:
        return int(match.group(1)), int(match.group(2))
    match = re.search(r"(\d{2,5})\s*字\s*(以上|起)|(?:不少于|不低于|至少)\s*(\d{2,5})\s*字", text)
    if match:
        return int(match.group(1) or match.group(3)), None
    match = re.search(r"(\d{2,5})\s*个?字(?!号|节)", text)
    if match:
        return None, int(match.group(1))
    return None


# ---------- 来源核对 ----------

ANCHOR_LINE = re.compile(r"^\[([^\]]+)\]\s?")
NO_RESULT = re.compile(r"（公式未计算 =.*?）(?= \| |$)")
COLUMN_MARK = re.compile(r"(?:(?<=^)|(?<= \| ))[A-Z]{1,3}\d{0,3}: ")


def split_line(line):
    """把提取文本的一行拆成 (定位, 正文)；定位和列号不参与数字核对。"""
    match = ANCHOR_LINE.match(line)
    if not match:
        return None, line
    return match.group(1), NO_RESULT.sub("（公式未计算）", COLUMN_MARK.sub("", line[match.end():]))


# 级别和奖项最容易被无意拔高：前一组必须在素材里原样出现，后一组只提醒
RANK = re.compile(r"国家级|省部级|省级|市级|县级|校级|院级|特等奖|[一二三]等奖|金奖|银奖|铜奖|CSSCI|SSCI|A&HCI|(?<![A-Z])SCI|CSCD|"
                  r"(?<![A-Z])EI(?![A-Z])|北大核心|中文核心|国家社科|国家自然")
ROLE = re.compile(r"主持|牵头|独立完成|负责人|第一作者|通讯作者|首次|首个|唯一|排名第.|第一名")


class Evidence:
    """按“文件名 定位”核对数字与名称是否真的出现在素材里。"""

    def __init__(self, work, year=None, samples=()):
        self.work = Path(work)
        index = self.work / INDEX
        if not index.exists():
            die("还没有提取素材，请先运行 read_docs.py")
        self.files = {item["path"]: item for item in load_json(index)["files"] if item.get("text")}
        self.year = str(year) if year else None
        self.samples = [str(name) for name in samples]
        self._cache = {}

    def lines(self, path):
        if path not in self._cache:
            raw = (self.work / self.files[path]["text"]).read_text(encoding="utf-8")
            anchor, rows = None, []
            for line in raw.split("\n"):
                found, body = split_line(line)
                anchor = found or anchor
                if anchor:
                    rows.append((anchor, body))
            self._cache[path] = rows
        return self._cache[path]

    def is_sample(self, path):
        return any(name in path for name in self.samples)

    def resolve(self, segment):
        """返回 (文件路径, 其后的定位文字)；认不出时返回 (None, 原因)。"""
        segment = segment.strip()
        hits = []
        for path in self.files:
            name = Path(path)
            for key in {path, path.replace("\\", "/"), name.name, name.stem}:
                if segment.startswith(key):
                    hits.append((len(key), path))
        if not hits:
            return None, f"素材里没有这个文件：{segment}"
        longest = max(length for length, _ in hits)
        paths = sorted({path for length, path in hits if length == longest})
        if len(paths) > 1:
            return None, f"有多个同名文件，请写相对路径：{'、'.join(paths)}"
        return paths[0], segment[longest:].strip()

    def anchors(self, path, rest):
        """拆出各个定位。工作表名可能带空格或连字符，先按已知表名匹配。"""
        found = []
        sheets = sorted({anchor.rsplit("!", 1)[0] for anchor, _ in self.lines(path) if "!" in anchor}, key=len, reverse=True)
        for sheet in sheets:
            pattern = re.compile(rf"'?{re.escape(sheet)}'?!(\$?[A-Z]*\$?\d+(?:\s*[-:：—~至]\s*[A-Z]*\d+)?)")
            found += [f"{sheet}!{match}" for match in pattern.findall(rest)]
            rest = pattern.sub(" ", rest)
        return found + [item for item in re.split(r"[\s,，、]+", re.sub(r"（[^）]*）", " ", rest)) if item]

    @staticmethod
    def _matches(anchor, wanted):
        if anchor == wanted or anchor.startswith(wanted + ".") or wanted.startswith(anchor + "."):
            return True
        if "!" in anchor and "!" in wanted:
            sheet, row = anchor.rsplit("!", 1)
            want_sheet, want = wanted.rsplit("!", 1)
            rows = [int(value) for value in re.findall(r"\d+", want)]
            return sheet == want_sheet.strip("'") and bool(rows) and min(rows) <= int(row) <= max(rows)
        ends = re.fullmatch(r"(.*?)(\d+)\D*[-—~至](?:.*?)(\d+)\D*", wanted)  # P3-P8、第2-3页、T1.R2-T1.R5
        if ends:
            single = re.match(rf"{re.escape(ends.group(1))}(\d+)", anchor)
            return bool(single) and int(ends.group(2)) <= int(single.group(1)) <= int(ends.group(3))
        return False

    def gather(self, source):
        """解析来源串。返回 dict：text、loose（整份文件文本）、allowed、errors、warns、user、paths。"""
        out = {"text": "", "loose": "", "allowed": set(), "errors": [], "warns": [], "user": False, "paths": []}
        calcs = []
        for segment in re.split(r"[；;]", source or ""):
            segment = segment.strip()
            if not segment:
                continue
            if segment.startswith("用户"):
                out["user"] = True
            elif re.match(r"计算[：:]", segment):
                calcs.append(re.split(r"[：:]", segment, maxsplit=1)[1])
            elif re.match(r"计数[：:]", segment):
                found = numbers(segment)
                out["allowed"].update(found)
                out["warns"].append(f"“{segment}”是逐条数出来的，请人工再数一遍")
            else:
                path, rest = self.resolve(segment)
                if path is None:
                    out["errors"].append(rest)
                    continue
                anchors = self.anchors(path, rest)
                out["paths"].append(path)
                if self.is_sample(path):
                    out["warns"].append(f"拿历年范文《{path}》当事实来源，请确认不是往年数据")
                rows = self.lines(path)
                whole = "\n".join(body for _, body in rows)
                out["loose"] += whole + "\n"
                if anchors:
                    for wanted in anchors:
                        part = [body for anchor, body in rows if self._matches(anchor, wanted)]
                        if part:
                            out["text"] += "\n".join(part) + "\n"
                        else:
                            out["warns"].append(f"《{path}》里找不到定位 {wanted}")
                else:
                    out["text"] += whole + "\n"
        for expression in calcs:
            self._calc(expression, out)
        return out

    def _calc(self, expression, out):
        clean = unicodedata.normalize("NFKC", expression).replace("×", "*").replace("÷", "/").replace(",", "")
        if "=" not in clean:
            out["errors"].append(f"计算式缺少等号：{expression}")
            return
        left, right = clean.split("=", 1)
        try:
            value = _arith(ast.parse(left.strip(), mode="eval").body)
        except Exception:
            out["errors"].append(f"计算式无法识别：{expression}")
            return
        match = re.search(r"-?\d+(?:\.\d+)?", right)
        if not match:
            out["errors"].append(f"计算式缺少结果：{expression}")
            return
        shown = float(match.group())
        if "%" in right:
            value *= 1 if "100" in left else 100
        digits = len(match.group().split(".")[1]) if "." in match.group() else 0
        if abs(value - shown) > 0.5 * 10 ** -digits + 1e-9:
            out["errors"].append(f"算错了：{expression}，应为 {value:.6g}")
            return
        known = set(numbers(out["loose"]))
        missing = [n for n in numbers(left) if n not in known and n not in {"1", "100", "1000", "10000"}]
        if missing and not out["user"]:
            out["errors"].append(f"计算式里的 {'、'.join(missing)} 在所引素材中找不到：{expression}")
            return
        out["allowed"].add(canon(match.group().lstrip("-")))

    def check(self, value, source):
        """核对一段文字。返回 (errors, warns)。"""
        if not (source or "").strip():
            return ["没有写来源"], []
        got = self.gather(source)
        errors, warns = list(got["errors"]), list(got["warns"])
        if got["user"] and not got["paths"]:
            return errors, warns
        body = re.sub(r"(?m)^\s*\d+\s*[.、)）](?!\d)", "", value)
        if got["user"]:  # 文件与用户口述并列：文件里没有的，算用户口述，但要提醒
            errors = _Softer(errors, warns)
        near, far = set(numbers(got["text"])), set(numbers(got["loose"]))
        for number in dict.fromkeys(numbers(body)):
            if number in got["allowed"] or number == self.year:
                continue
            as_ratio = canon(format(float(number) / 100, ".10g")) if len(number) <= 15 else None
            if number in near or (as_ratio in near and number + "%" in unicodedata.normalize("NFKC", body)):
                continue
            if number in far:
                warns.append(f"数字 {number} 不在所写定位处，但在同一文件别处出现，请核对定位")
            else:
                errors.append(f"数字 {number} 在所引素材中找不到")
        haystack = squash(got["loose"])
        for title in dict.fromkeys(re.findall(r"《([^》]{2,60})》", body)):
            if squash(title) not in haystack:
                errors.append(f"《{title}》在所引素材中找不到")
        plain = unicodedata.normalize("NFKC", body)
        for term in dict.fromkeys(RANK.findall(plain)):
            if squash(term) not in haystack:
                errors.append(f"“{term}”在所引素材中找不到，级别和奖项须照原文写")
        for term in dict.fromkeys(ROLE.findall(plain)):
            if squash(term) not in haystack:
                warns.append(f"“{term}”在所引素材中没有原话，请确认没有拔高")
        return list(errors), warns


class _Softer(list):
    """把“找不到出处”降为提醒，用在来源同时含用户口述的场合。"""

    def __init__(self, items, warns):
        super().__init__(items)
        self.warns = warns

    def append(self, item):
        self.warns.append(item + "，按用户口述处理，请确认")


def _arith(node):
    ops = {ast.Add: lambda a, b: a + b, ast.Sub: lambda a, b: a - b,
           ast.Mult: lambda a, b: a * b, ast.Div: lambda a, b: a / b}
    if isinstance(node, ast.BinOp) and type(node.op) in ops:
        return ops[type(node.op)](_arith(node.left), _arith(node.right))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.USub):
        return -_arith(node.operand)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return node.value
    raise ValueError("只支持四则运算")


# ---------- 打开与保存 Word ----------

DOCX_TYPE = b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
DOCM_TYPE = b"application/vnd.ms-word.document.macroEnabled.main+xml"


def _retype(source, target, old, new):
    """改写主文档的类型声明，其余部件原样复制。"""
    with zipfile.ZipFile(source) as package, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as fresh:
        for item in package.infolist():
            body = package.read(item.filename)
            fresh.writestr(item, body.replace(old, new) if item.filename == "[Content_Types].xml" else body)


def open_docx(path):
    """打开 .docx 或 .docm。python-docx 不认带宏文档的类型声明，只在内存里换掉，原件不动，宏也不会运行。"""
    import docx
    if Path(path).suffix.lower() != ".docm":
        return docx.Document(str(path))
    buffer = io.BytesIO()
    _retype(path, buffer, DOCM_TYPE, DOCX_TYPE)
    buffer.seek(0)
    return docx.Document(buffer)


def save_docx(doc, path):
    if Path(path).suffix.lower() != ".docm":
        doc.save(str(path))
        return
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    _retype(buffer, path, DOCX_TYPE, DOCM_TYPE)


# ---------- Word 文档定位 ----------

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def w(tag):
    return f"{{{W}}}{tag}"


_SKIP = {w("del"), w("moveFrom"), w("txbxContent"), w("pPr"), w("rPr"), w("drawing"), w("pict"),
         w("object"), f"{{{MC}}}AlternateContent"}
_BOX_OFF = {("wingdings", "A8"), ("wingdings", "6F"), ("wingdings", "71"), ("wingdings 2", "A3"),
            ("wingdings 2", "2A"), ("wingdings 2", "30")}
_BOX_ON = {("wingdings", "FE"), ("wingdings", "FC"), ("wingdings 2", "52"), ("wingdings 2", "50")}


def sym_text(element):
    key = ((element.get(w("font")) or "").lower(), (element.get(w("char")) or "").upper()[-2:])
    return "□" if key in _BOX_OFF else "☑" if key in _BOX_ON else ""


def is_prompt(control):
    """内容控件是否还停在“单击此处输入文字”的提示状态。"""
    return control.find(f"{w('sdtPr')}/{w('showingPlcHdr')}") is not None


def prompts(paragraph):
    return [node for node in paragraph.iter(w("sdt")) if is_prompt(node)]


def segments(paragraph):
    """按顺序产出 (元素, 文字, 所在 run)。不进入文本框，不含已删除的修订和内容控件的提示语。"""
    def walk(node, run):
        for child in node:
            if not isinstance(child.tag, str) or child.tag in _SKIP or (child.tag == w("sdt") and is_prompt(child)):
                continue
            if child.tag == w("r"):
                yield from walk(child, child)
            elif child.tag == w("t"):
                yield child, child.text or "", run
            elif child.tag == w("tab"):
                yield child, "\t", run
            elif child.tag in (w("br"), w("cr")):
                yield child, "\n", run
            elif child.tag == w("sym"):
                yield child, sym_text(child), run
            elif child.tag not in (w("p"), w("tbl")):
                yield from walk(child, run)
    outer = next(paragraph.iterancestors(w("sdt")), None)
    if outer is not None and is_prompt(outer):
        return []
    return list(walk(paragraph, None))


def para_text(paragraph):
    return "".join(text for _, text, _ in segments(paragraph))


def children(container, tag):
    """直接子元素，穿过内容控件（sdt）这层壳。"""
    for child in container:
        if child.tag == w(tag):
            yield child
        elif child.tag == w("sdt"):
            content = child.find(w("sdtContent"))
            if content is not None:
                yield from children(content, tag)


def cell_text(tc):
    return "\n".join(para_text(p) for p in children(tc, "p"))


class Cell:
    __slots__ = ("addr", "tc", "row", "col", "colspan", "rowspan", "text", "extra")

    def __init__(self, addr, tc, row, col, colspan, text, rowspan=1, extra=None):
        self.addr, self.tc, self.row, self.col = addr, tc, row, col
        self.colspan, self.rowspan, self.text, self.extra = colspan, rowspan, text, extra or {}

    @property
    def blank(self):
        return not self.text.strip()


class Table:
    def __init__(self, addr, tbl):
        self.addr, self.tbl, self.cells, self.trs = addr, tbl, [], list(children(tbl, "tr"))
        open_cells = {}
        for r, tr in enumerate(self.trs, 1):
            props = tr.find(w("trPr"))
            before = props.find(w("gridBefore")) if props is not None else None
            col = 1 + (int(before.get(w("val"))) if before is not None else 0)
            for tc in children(tr, "tc"):
                pr = tc.find(w("tcPr"))
                span = pr.find(w("gridSpan")) if pr is not None else None
                merge = pr.find(w("vMerge")) if pr is not None else None
                colspan = int(span.get(w("val"))) if span is not None else 1
                if merge is not None and merge.get(w("val"), "continue") == "continue" and col in open_cells:
                    open_cells[col].rowspan += 1
                else:
                    cell = Cell(f"{addr}.R{r}.C{col}", tc, r, col, colspan, cell_text(tc))
                    self.cells.append(cell)
                    open_cells.pop(col, None)
                    if merge is not None:
                        open_cells[col] = cell
                col += colspan


class DocxView:
    """给 Word 里每个段落、单元格一个稳定地址：P3、T1.R2.C3、页眉1.P1、BOX1.P1。"""

    def __init__(self, doc):
        self.doc, self.order, self.tables, self.at = doc, [], [], {}
        self._container(doc.element.body, "")
        seen = {"header": 0, "footer": 0}
        for rel in doc.part.rels.values():
            kind = rel.reltype.rsplit("/", 1)[-1]
            if kind in seen and not rel.is_external:
                seen[kind] += 1
                self._container(rel.target_part.element, f"{'页眉' if kind == 'header' else '页脚'}{seen[kind]}.")
        boxes = [box for box in doc.element.body.iter(w("txbxContent"))
                 if not any(parent.tag == f"{{{MC}}}Fallback" for parent in box.iterancestors())]
        for number, box in enumerate(boxes, 1):
            self._container(box, f"BOX{number}.")

    def _container(self, container, prefix):
        count = {"p": 0, "t": 0}

        def walk(node):
            for child in node:
                if child.tag == w("p"):
                    count["p"] += 1
                    addr = f"{prefix}P{count['p']}"
                    self.order.append(("p", addr, child))
                    self.at[addr] = child
                elif child.tag == w("tbl"):
                    count["t"] += 1
                    table = Table(f"{prefix}T{count['t']}", child)
                    self.tables.append(table)
                    self.order.append(("t", table.addr, table))
                    for cell in table.cells:
                        self.at[cell.addr] = cell
                        if cell.tc.find(w("tbl")) is not None:
                            self._container_tables(cell)
                elif child.tag == w("sdt"):
                    content = child.find(w("sdtContent"))
                    if content is not None:
                        walk(content)
        walk(container)

    def _container_tables(self, cell):
        for number, tbl in enumerate(children(cell.tc, "tbl"), 1):
            table = Table(f"{cell.addr}.T{number}", tbl)
            self.tables.append(table)
            self.order.append(("t", table.addr, table))
            for inner in table.cells:
                self.at[inner.addr] = inner


def one_line(text, limit=60):
    text = re.sub(r"\s+", " ", text).strip()
    return text if len(text) <= limit else text[:limit - 1] + "…"


def est_lines(text, chars_per_line):
    return sum(max(1, math.ceil(display_width(line) / max(2, chars_per_line))) for line in text.split("\n"))
