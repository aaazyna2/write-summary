# /// script
# requires-python = ">=3.10"
# ///
"""打包发布文件到 dist/：技能 zip、SHA-256 校验值、本版更新说明。只用标准库。"""
import hashlib
import json
import re
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / "write-summary"


def build(out):
    version = json.loads((ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))["version"]
    out.mkdir(parents=True, exist_ok=True)
    target = out / f"write-summary-{version}.zip"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as package:
        for path in sorted(SKILL.rglob("*")):
            if path.is_file() and "__pycache__" not in path.parts:
                # 时间固定，同样的内容总是得到同样的校验值
                item = zipfile.ZipInfo(path.relative_to(SKILL.parent).as_posix(), (2026, 1, 1, 0, 0, 0))
                item.compress_type = zipfile.ZIP_DEFLATED
                item.external_attr = 0o644 << 16
                package.writestr(item, path.read_bytes())
    digest = hashlib.sha256(target.read_bytes()).hexdigest()
    target.with_name(target.name + ".sha256").write_text(f"{digest}  {target.name}\n", encoding="utf-8", newline="\n")

    log = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    notes = re.search(rf"^## \[{re.escape(version)}\][^\n]*\n(.*?)(?=^## \[|\Z)", log, re.M | re.S)
    if not notes:
        sys.exit(f"CHANGELOG.md 里没有 {version} 这一版")
    body = f"{notes.group(1).strip()}\n\n安装方法见仓库首页的 README。\n\nSHA-256：`{digest}`\n"
    (out / "notes.md").write_text(body, encoding="utf-8", newline="\n")
    return target


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    print(build(ROOT / "dist"))
