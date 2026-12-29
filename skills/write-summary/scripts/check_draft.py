# /// script
# requires-python = ">=3.10"
# ///
"""写总结：逐段核对草稿里的数字和名称有没有出处，顺便查套话和字数。

  check_draft.py --folder "D:\\素材" --draft 草稿.md --year 2026 --samples 2025年总结.docx

含事实的句子后面写来源：〔来源：文件名 定位；文件名 定位；计算：12+8=20〕
每处来源只管它前面、上一处来源之后的文字。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import re
from pathlib import Path

from common import RANK, Evidence, die, numbers, one_line, setup, squash, word_count, work_path

TAG = re.compile(r"〔来源[：:]([^〕]*)〕")
PENDING = re.compile(r"【待(?:补充|核实)[^】]*】")
HEADING_NO = re.compile(r"^(#+\s*|[-*]\s+|>>>\s*|\^\^\s*)?"
                        r"((第?[一二三四五六七八九十]+[、.章节]|（[一二三四五六七八九十]+）|\d+[.、）)](?!\d))\s*)?")
CLICHES = ["赋能", "抓手", "新篇章", "再上新台阶", "踔厉奋发", "笃行不怠", "砥砺前行", "奋楫扬帆", "行稳致远", "闭环",
           "全方位", "多维度", "深度融合", "提质增效", "走深走实", "落地生根", "开花结果", "保驾护航", "添砖加瓦",
           "取得了显著成效", "取得了长足进步", "奠定了坚实基础", "注入了新动能", "注入新活力", "发挥了重要作用",
           "具有重要意义", "在今后的工作中", "百尺竿头", "更上一层楼", "不忘初心", "综上所述", "总而言之", "与此同时",
           "值得一提的是", "众所周知", "高度重视", "充分发挥", "有效提升", "显著提升", "大幅提升"]
PATTERNS = [("“不是……而是……”句式", re.compile(r"(不仅仅?是|不是|并非)[^。；！？\n]{1,40}(而是|更是)")),
            ("“以……为……”连排", re.compile(r"以[^，。；\n]{1,16}为[^，。；\n]{1,8}[，、]\s*以[^，。；\n]{1,16}为"))]
CHINESE_COUNT = re.compile(r"([一二两三四五六七八九十]{1,3})(?=(篇|项|次|门|名|场|节|届|人次|万元|学时|课时|部|本))")


def chinese_number(text):
    digits = {char: value for value, char in enumerate("零一二三四五六七八九")}
    digits["两"] = 2
    if "十" in text:
        left, _, right = text.partition("十")
        return digits.get(left, 1) * 10 + digits.get(right, 0)
    return digits.get(text, 0)


def blocks(draft):
    """按空行切段；表格的来源可写在表后单独一行。"""
    out = []
    for part in re.split(r"\n\s*\n", draft.replace("\r", "")):
        part = part.strip()
        if not part:
            continue
        if TAG.sub("", part).strip() == "" and out:
            out[-1] += "\n" + part
        else:
            out.append(part)
    return out


def clean(text):
    return re.sub(r"[ \t]+\n", "\n", TAG.sub("", text)).strip()


def pairs(block):
    """把一段拆成 [文字, 来源]：每处来源只管它前面、上一处来源之后的文字。"""
    out, start = [], 0
    for match in TAG.finditer(block):
        out.append([block[start:match.start()], match.group(1)])
        start = match.end()
    if re.search(r"\w", block[start:]):
        out.append([block[start:], ""])
    merged = []
    for text, source in out:
        if merged and not re.search(r"\w", text):  # 紧挨着的两处来源共同支撑同一句
            merged[-1][1] += "；" + source
        else:
            merged.append([text, source])
    return merged


def judge(number, text, source, evidence):
    """核对一句（或一段）文字，返回 (errors, warns, 核对表的一行)。"""
    # 署名、落款日期不算业绩事实，不要求出处；标题只提醒
    lines = [line.strip() for line in PENDING.sub("", text).split("\n")]
    heading = " ".join(line for line in lines if line.startswith("#"))
    plain = "\n".join(HEADING_NO.sub("", line) for line in lines if not line.startswith((">>>", "^^", "#"))).strip()
    errors, warns = [], []
    extra = [n for n in numbers(HEADING_NO.sub("", heading)) if n != evidence.year]
    if extra:
        warns.append(f"第{number}段标题里有数字 {'、'.join(extra)}，请确认正文有出处")
    if not re.search(r"\w", plain):
        return errors, warns, None
    where = f"第{number}段“{one_line(plain, 18)}”"
    facts = [n for n in numbers(plain) if n != evidence.year]
    names = re.findall(r"《([^》]{2,60})》", plain) + RANK.findall(plain)
    if not source.strip():
        if facts or names:
            errors.append(f"{where}：有 {'、'.join(dict.fromkeys(facts + names))}，没写来源")
        elif len(plain) > 60 and not PENDING.search(text):
            warns.append(f"{where}：这部分没有来源，也没有具体事实，请确认是否必要")
        return errors, warns, None
    bad, soft = evidence.check(plain, source)
    got = evidence.gather(source)
    near = set(numbers(got["loose"])) | got["allowed"]
    for count, unit in CHINESE_COUNT.findall(plain):
        if not got["user"] and str(chinese_number(count)) not in near and squash(count + unit) not in squash(got["loose"]):
            soft.append(f"“{count}{unit}”在素材里没有直接写明，请再数一遍")
    errors += [f"{where}：{item}" for item in bad]
    warns += [f"{where}：{item}" for item in soft]
    row = (number, one_line(plain, 40), "、".join(dict.fromkeys(facts + names)) or "—", source,
           "未通过" if bad else "需复核" if soft else "通过")
    return errors, warns, row


def run(draft, evidence, samples_text=""):
    errors, warns, ledger = [], [], []
    for number, block in enumerate(blocks(draft), 1):
        for text, source in pairs(block):
            bad, soft, row = judge(number, text, source, evidence)
            errors += bad
            warns += soft
            if row:
                ledger.append(row)
    whole = clean(draft)
    style = []
    for phrase in CLICHES:
        count = whole.count(phrase)
        if count and phrase not in samples_text:
            style.append(f"{phrase}×{count}")
    for name, pattern in PATTERNS:
        found = len(pattern.findall(whole))
        if found:
            style.append(f"{name}×{found}")
    count = word_count(re.sub(r"(?m)^(#+|[-*]|>>>|\^\^)\s*|\*\*|^\|?[\s:|-]+\|?$", "", whole))
    return {"errors": errors, "warns": warns, "ledger": ledger, "style": style, "words": count,
            "pending": PENDING.findall(whole)}


def samples_text(evidence):
    return "".join(body for path in evidence.files if evidence.is_sample(path) for _, body in evidence.lines(path))


def main():
    setup()
    parser = argparse.ArgumentParser(description="核对总结草稿")
    parser.add_argument("--folder")
    parser.add_argument("--work")
    parser.add_argument("--draft", required=True)
    parser.add_argument("--year")
    parser.add_argument("--samples", nargs="*", default=[], help="历年范文文件名")
    parser.add_argument("--min-words", type=int)
    parser.add_argument("--max-words", type=int)
    args = parser.parse_args()
    work = work_path(args.folder, args.work)
    path = Path(args.draft)
    if not path.is_file():
        die(f"草稿不存在：{path}")
    evidence = Evidence(work, args.year, args.samples)
    result = run(path.read_text(encoding="utf-8-sig"), evidence, samples_text(evidence))

    print(f"字数（近似 Word 口径，不含来源标注）：{result['words']}")
    if args.max_words and result["words"] > args.max_words:
        result["errors"].append(f"超出字数上限 {args.max_words}")
    if args.min_words and result["words"] < args.min_words:
        result["warns"].append(f"低于字数下限 {args.min_words}")
    for title, items in (("没有出处或对不上，必须改", result["errors"]), ("需要复核", result["warns"]),
                         ("待补充、待核实", result["pending"])):
        if items:
            print(f"\n## {title}（{len(items)}）")
            for item in items:
                print("- " + item)
    if result["style"]:
        print("\n## 套话与句式（范文里没有的）\n- " + "、".join(result["style"]))
    ledger = work / "来源核对表.md"
    rows = ["| 段 | 内容 | 数字与名称 | 来源 | 结果 |", "|---|---|---|---|---|"]
    rows += ["| " + " | ".join(str(item).replace("|", "／").replace("\n", " ") for item in row) + " |" for row in result["ledger"]]
    ledger.write_text("# 来源核对表\n\n" + "\n".join(rows) + "\n", encoding="utf-8")
    print(f"\n来源核对表：{ledger}")
    print("核对通过。" if not result["errors"] else "核对未通过。")
    sys.exit(1 if result["errors"] else 0)


if __name__ == "__main__":
    main()
