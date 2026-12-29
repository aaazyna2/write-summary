# /// script
# requires-python = ">=3.10"
# ///
"""第一步：盘点素材文件夹。只看文件名、大小、时间，不读正文，不改任何文件。

  scan_folder.py --folder "D:\\素材" --year 2026
  scan_folder.py --folder "D:\\素材" --verify      交付前核对原始文件是否一字未动
"""
import sys

sys.dont_write_bytecode = True
import argparse
import os
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from common import ARCHIVE, IMAGE, INVENTORY, OLD, OUT_DIR, READABLE, die, load_json, save_json, setup, sha256, work_path

SKIP_DIRS = {OUT_DIR, "node_modules", "__pycache__", "$RECYCLE.BIN", "System Volume Information"}
SKIP_FILES = {"thumbs.db", "desktop.ini"}
RULES = [
    ("疑似涉密", r"绝密|机密|涉密"),
    ("空白模板", r"模板|模版|空白|空表|样表|表样|待填|未填"),
    ("要求通知", r"通知|要求|办法|细则|填表说明|填报说明|评分标准|考核指标"),
    ("历年范文", r"范文|往年|历年|样例|参考稿|优秀总结"),
]
GENRE = re.compile(r"总结|述职|复盘|汇报|事迹|小结|结题|自评|自查|心得")
FORM = re.compile(r"(申报|登记|考核|审批|推荐|汇总|申请|鉴定|评审|评价|统计|备案)表")
VERSION = re.compile(r"[\s_\-（(]*(v\d+|V\d+|终稿|定稿|初稿|修改稿?|修订稿?|最终版?|最新版?|副本|copy|\d{1,2})[)）]?$")


def years(text):
    return [int(value) for value in re.findall(r"(?<!\d)(20\d{2})(?!\d)", text)]


def classify(rel, suffix, year):
    text = str(rel)
    for label, pattern in RULES:
        if re.search(pattern, text):
            return label
    if suffix in ARCHIVE:
        return "压缩包"
    if suffix in IMAGE:
        return "图片"
    if suffix not in READABLE:
        return "其他格式"
    found = years(rel.name) or years(text)
    if GENRE.search(rel.stem):
        if found and max(found) < year:
            return "历年范文"
        if found and year in found:
            return "本期已有稿"
        return "总结类文稿（年份待认）"
    if FORM.search(rel.stem):
        return "表格（空白或已填）"
    return "佐证材料"


def scan(folder, year):
    files = []
    for root, dirs, names in os.walk(folder):
        dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS and not d.startswith("."))
        for name in sorted(names):
            if name.startswith(("~$", ".")) or name.lower() in SKIP_FILES:
                continue
            path = Path(root) / name
            try:
                stat = path.stat()
                digest = sha256(path)
            except OSError as error:
                print(f"读不到，已跳过：{path}（{error.strerror}）")
                continue
            rel = path.relative_to(folder)
            suffix = path.suffix.lower()
            files.append({"path": rel.as_posix(), "type": suffix, "size": stat.st_size,
                          "modified": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d"),
                          "sha256": digest, "category": classify(rel, suffix, year), "old_format": suffix in OLD})
    return files


def verify(folder, work):
    record = load_json(work / INVENTORY)
    changed, missing = [], []
    for item in record["files"]:
        path = folder / item["path"]
        if not path.exists():
            missing.append(item["path"])
        elif sha256(path) != item["sha256"]:
            changed.append(item["path"])
    if changed or missing:
        for name in changed:
            print("内容有变化：" + name)
        for name in missing:
            print("文件不见了：" + name)
        print("请告诉用户，并确认是否为用户自己在期间改动。")
        sys.exit(1)
    print(f"原始素材核对通过：{len(record['files'])} 个文件与盘点时完全一致。")


def main():
    setup()
    parser = argparse.ArgumentParser(description="盘点素材文件夹")
    parser.add_argument("--folder", required=True)
    parser.add_argument("--year", type=int, default=datetime.now().year, help="本次总结所属年度")
    parser.add_argument("--work", help="工作目录，默认在素材文件夹的 写总结_输出 下")
    parser.add_argument("--verify", action="store_true", help="核对原始文件是否未被改动")
    args = parser.parse_args()
    folder = Path(args.folder).expanduser().resolve()
    if not folder.is_dir():
        die(f"文件夹不存在：{folder}")
    if args.verify:
        return verify(folder, work_path(folder, args.work))

    files = scan(folder, args.year)
    if not files:
        die("文件夹是空的，没有可用素材。请确认路径，或让用户把材料放进来。")
    work = work_path(folder, args.work)
    save_json(work / INVENTORY, {"folder": str(folder), "year": args.year, "files": files})

    print(f"# 盘点：{folder}\n共 {len(files)} 个文件，按 {args.year} 年度归类（根据文件名推断，需结合内容复核）。")
    groups = defaultdict(list)
    for item in files:
        groups[item["category"]].append(item)
    order = ["疑似涉密", "要求通知", "空白模板", "表格（空白或已填）", "历年范文", "本期已有稿",
             "总结类文稿（年份待认）", "佐证材料", "图片", "压缩包", "其他格式"]
    for label in order:
        items = sorted(groups.get(label, []), key=lambda item: item["modified"], reverse=True)
        if not items:
            continue
        print(f"\n## {label}（{len(items)}）")
        for item in items[:40]:
            size = f"{item['size'] / 1024:.0f}KB" if item["size"] < 1 << 20 else f"{item['size'] / (1 << 20):.1f}MB"
            print(f"- {item['path']}｜{size}｜{item['modified']}" + ("｜旧格式，读取时自动转换" if item["old_format"] else ""))
        if len(items) > 40:
            print(f"- 另有 {len(items) - 40} 个，见 {INVENTORY}")

    same = defaultdict(list)
    family = defaultdict(list)
    for item in files:
        same[item["sha256"]].append(item["path"])
        stem = Path(item["path"]).stem
        while VERSION.search(stem) and len(VERSION.sub("", stem)) >= 3:
            stem = VERSION.sub("", stem)
        family[(str(Path(item["path"]).parent), stem)].append(item["path"])
    duplicates = [names for names in same.values() if len(names) > 1]
    versions = [names for names in family.values() if len(names) > 1 and names not in duplicates]
    if duplicates or versions:
        print("\n## 需要留意")
        for names in duplicates:
            print("- 内容完全相同：" + "、".join(names))
        for names in versions:
            print("- 疑似同一文件的多个版本，请用户确认以哪份为准：" + "、".join(names))
    print(f"\n工作目录：{work}")


if __name__ == "__main__":
    main()
