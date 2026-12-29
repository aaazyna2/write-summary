# /// script
# requires-python = ">=3.10"
# ///
"""第三步：按关键词横向比对各文件里的数字，找出口径打架的地方。

  search_facts.py --folder "D:\\素材" --keywords 论文 授课 到账经费 就业率

只负责把同一关键词在不同文件里的说法摆到一起；是否真冲突（统计口径、时间段不同）由你判断，拿不准就问用户。
"""
import sys

sys.dont_write_bytecode = True
import argparse
import re
import unicodedata
from collections import defaultdict

from common import INVENTORY, Evidence, canon, load_json, one_line, setup, work_path

UNIT = r"万元|亿元|元|篇|项|部|门|次|人次|人|名|学时|课时|节|个|场|天|期|件|分|%|小时|平方米|家|户|份"
VALUE = re.compile(rf"((?:\d{{1,3}}(?:,\d{{3}})+|\d+)(?:\.\d+)?)\s*({UNIT})?")


def near_numbers(body, keyword, span=16):
    """关键词前后就近的数字；表格行里取同一行全部数字。"""
    body = unicodedata.normalize("NFKC", body)
    keyword = unicodedata.normalize("NFKC", keyword)
    for match in re.finditer(re.escape(keyword), body):
        if " | " in body:
            left, right = 0, len(body)
        else:
            left, right = max(0, match.start() - span), match.end() + span
        for number in VALUE.finditer(body[left:right]):
            tail = body[left + number.end():left + number.end() + 1]
            if tail in ("年", "月", "日", "-", ".") and not number.group(2):
                continue
            yield canon(number.group(1)), number.group(2) or ""


def main():
    setup()
    parser = argparse.ArgumentParser(description="跨文件比对数字")
    parser.add_argument("--folder")
    parser.add_argument("--work")
    parser.add_argument("--keywords", nargs="+", required=True)
    parser.add_argument("--limit", type=int, default=25, help="每个关键词最多列几处")
    args = parser.parse_args()
    work = work_path(args.folder, args.work)
    evidence = Evidence(work)
    category = {item["path"]: item["category"] for item in load_json(work / INVENTORY)["files"]}

    for keyword in args.keywords:
        hits, values = [], defaultdict(lambda: defaultdict(set))
        for path in evidence.files:
            for anchor, body in evidence.lines(path):
                if keyword in body:
                    hits.append((path, anchor, body))
                    if category.get(path) not in ("历年范文", "空白模板"):
                        for number, unit in near_numbers(body, keyword):
                            values[unit][number].add(path)
        print(f"\n## {keyword}：{len(hits)} 处")
        for path, anchor, body in hits[:args.limit]:
            old = "（历年范文，勿当本期数据）" if category.get(path) == "历年范文" else ""
            start = max(0, body.find(keyword) - 60)
            print(f"- {path} {anchor}{old}：{one_line(body[start:], 160)}")
        if len(hits) > args.limit:
            print(f"- 另有 {len(hits) - args.limit} 处未列出")
        for unit, found in values.items():
            files = set().union(*found.values())
            if unit and len(found) > 1 and len(files) > 1:
                detail = "；".join(f"{number}{unit}（{'、'.join(sorted(paths))}）" for number, paths in sorted(found.items()))
                print(f"⚠ 说法不一，需核实：{one_line(detail, 400)}")


if __name__ == "__main__":
    main()
