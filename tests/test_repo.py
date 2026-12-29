"""公共函数，以及仓库自身的一致性：技能规范、版本号、文档链接。"""
import json
import re
import sys
import zipfile

import pytest
import yaml

import common
from conftest import ROOT, SCRIPTS, SKILL


@pytest.mark.parametrize(("text", "count"), [("全年授课256学时。", 8), ("CSSCI 期刊2篇", 5), ("", 0)])
def test_word_count(text, count):
    assert common.word_count(text) == count


@pytest.mark.parametrize(("text", "limit"), [
    ("限300字", (None, 300)), ("不超过1200字", (None, 1200)), ("800-1000字", (800, 1000)),
    ("不少于500字", (500, None)), ("教字〔2026〕12号", None)])
def test_parse_limit(text, limit):
    assert common.parse_limit(text) == limit


def test_numbers_are_normalised():
    assert common.numbers("１２８学时，1,200元，95.0分") == ["128", "1200", "95"]


def test_output_never_lands_on_an_original(tmp_path):
    original = tmp_path / "表.docx"
    original.write_bytes(b"x")
    with pytest.raises(SystemExit):
        common.safe_output(original, [original])
    assert common.safe_output(original).name == "表_v2.docx"


def frontmatter():
    return yaml.safe_load((SKILL / "SKILL.md").read_text(encoding="utf-8").split("---")[1])


def test_skill_follows_the_specification():
    meta = frontmatter()
    assert meta["name"] == SKILL.name and re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", meta["name"])
    assert 0 < len(meta["description"]) <= 1024 and len(meta["compatibility"]) <= 500
    assert len((SKILL / "SKILL.md").read_text(encoding="utf-8").splitlines()) < 500


def test_versions_agree():
    version = frontmatter()["metadata"]["version"]
    plugin = json.loads((ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    assert plugin["version"] == version
    assert f'version = "{version}"' in (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert re.search(r"^## \[(.+?)\]", (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"), re.M).group(1) == version


def test_every_script_is_documented():
    guide = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    assert [p.name for p in SCRIPTS.glob("*.py") if p.name != "common.py" and p.name not in guide] == []


def test_relative_links_exist():
    broken = []
    for page in [*ROOT.glob("*.md"), *(ROOT / "docs").glob("*.md"), *(ROOT / "evals").glob("*.md")]:
        for link in re.findall(r"(?:\]\(|src=\"|href=\")([^)\"#\s]+)", page.read_text(encoding="utf-8")):
            if not link.startswith(("http", "mailto:", "../../")) and not (page.parent / link).exists():
                broken.append(f"{page.name} → {link}")
    assert broken == []


def test_package(tmp_path):
    sys.path.insert(0, str(ROOT / "tools"))
    import package
    target = package.build(tmp_path)
    with zipfile.ZipFile(target) as built:
        names = built.namelist()
    assert "write-summary/SKILL.md" in names and "write-summary/LICENSE.txt" in names
    assert all(name.startswith("write-summary/") and "__pycache__" not in name for name in names)
    first = target.read_bytes()
    assert package.build(tmp_path).read_bytes() == first, "同样的内容应当得到同样的压缩包"
    assert (tmp_path / "notes.md").read_text(encoding="utf-8").strip()


def test_skill_carries_the_license():
    assert (SKILL / "LICENSE.txt").read_text(encoding="utf-8") == (ROOT / "LICENSE").read_text(encoding="utf-8")


def test_scripts_stay_offline():
    network = re.compile(r"^\s*(?:import|from)\s+(?:socket|ssl|http|urllib|ftplib|smtplib|requests|httpx|aiohttp)\b", re.M)
    assert [p.name for p in SCRIPTS.glob("*.py") if network.search(p.read_text(encoding="utf-8"))] == []
