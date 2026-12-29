"""测试公共部分：生成虚构素材，像 AI 那样逐个调用命令行脚本。"""
import json
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "skills" / "write-summary"
SCRIPTS = SKILL / "scripts"
EXAMPLES = ROOT / "examples"
FORM = "2026年度考核登记表（空白）.docx"
SHEET = "业绩统计表模板.xlsx"
SAMPLE = "2025年度工作总结.docx"

sys.dont_write_bytecode = True
sys.path.insert(0, str(SCRIPTS))


class Result:
    def __init__(self, done):
        self.code = done.returncode
        self.out = done.stdout.decode("utf-8", "replace").replace("\r\n", "\n")
        self.err = done.stderr.decode("utf-8", "replace")


def run(script, *args, ok=True):
    """运行脚本。ok 为真时要求成功，为假时要求失败；两种情况都不允许抛出异常堆栈。"""
    path = Path(script) if Path(script).is_absolute() else SCRIPTS / script
    result = Result(subprocess.run([sys.executable, str(path), *map(str, args)], capture_output=True, timeout=300))
    assert "Traceback" not in result.err, result.err
    assert (result.code == 0) is ok, f"退出码 {result.code}\n{result.out}\n{result.err}"
    return result


class Folder:
    """一份素材文件夹，附带常用操作。"""

    def __init__(self, path):
        self.path = path
        self.out = path / "写总结_输出"
        self.work = self.out / "_工作文件"

    def run(self, script, *args, ok=True):
        return run(script, "--folder", self.path, *args, ok=ok)

    def prepare(self):
        self.run("scan_folder.py", "--year", 2026)
        self.run("read_docs.py")
        return self

    def text(self, name):
        found = [path for path in (self.work / "提取文本").glob("*.txt") if name in path.name]
        assert len(found) == 1, found
        return found[0].read_text(encoding="utf-8")

    def write(self, name, content):
        path = self.work / name
        path.write_text(content if isinstance(content, str) else json.dumps(content, ensure_ascii=False), encoding="utf-8")
        return path


def fresh(path):
    run(ROOT / "evals" / "make_fixtures.py", path)
    return Folder(path)


@pytest.fixture(scope="session")
def demo(tmp_path_factory):
    """盘点、提取、解析模板都已完成的素材文件夹。测试之间共用，不要改动其中的原件。"""
    folder = fresh(tmp_path_factory.mktemp("素材 含空格")).prepare()
    for name in (FORM, SHEET):
        folder.run("inspect_template.py", "--template", folder.path / "模板" / name)
    return folder


@pytest.fixture
def blank(tmp_path):
    """刚生成、尚未盘点的素材文件夹，可以随意改动。"""
    return fresh(tmp_path / "素材")


@pytest.fixture(scope="session")
def form_values():
    return json.loads((EXAMPLES / "form-values.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="session")
def sheet_values():
    return json.loads((EXAMPLES / "sheet-values.json").read_text(encoding="utf-8"))
