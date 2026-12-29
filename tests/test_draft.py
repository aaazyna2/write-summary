"""写总结：没有出处的事实过不了关，核对通过才出 Word。"""
import docx
import pytest

import common
from conftest import EXAMPLES, SAMPLE


def check(folder, text, ok, *args):
    draft = folder.write("测试草稿.md", text)
    return folder.run("check_draft.py", "--draft", draft, "--year", 2026, "--samples", SAMPLE, *args, ok=ok).out


def test_example_draft_passes(demo):
    out = demo.run("check_draft.py", "--draft", EXAMPLES / "draft.md", "--year", 2026, "--samples", SAMPLE,
                   "--max-words", 1200).out
    assert "核对通过" in out and "待补充" in out
    assert "授课!2-4" in (demo.work / "来源核对表.md").read_text(encoding="utf-8")


@pytest.mark.parametrize(("text", "reason"), [
    ("全年授课300学时。", "没写来源"),
    ("全年授课300学时。〔来源：2026教学工作量.xlsx〕", "数字 300 在所引素材中找不到"),
    ("指导的论文获省级优秀。〔来源：秋季教学小结.txt〕", "“省级”在所引素材中找不到"),
    ("发表《不存在的论文》。〔来源：2026论文清单.xlsx〕", "《不存在的论文》在所引素材中找不到"),
    ("共260学时。〔来源：2026教学工作量.xlsx；计算：96+64+96=260〕", "算错了"),
    ("共196学时。〔来源：2026教学工作量.xlsx；计算：100.5+95.5=196〕", "计算式里的"),
    ("访谈67人次。〔来源：没有这个文件.docx〕", "素材里没有这个文件"),
])
def test_unsupported_claims_are_rejected(demo, text, reason):
    assert reason in check(demo, text, False)


def test_last_year_as_source_is_questioned(demo):
    assert "历年范文" in check(demo, "全年共320学时。〔来源：2025年度工作总结.docx P5〕", True)


def test_wrong_location_is_questioned(demo):
    assert "不在所写定位处" in check(demo, "访谈67人次。〔来源：省社科课题结题说明.docx P2〕", True)


def test_word_limit(demo):
    assert "超出字数上限" in check(demo, "这一年上课占去大半时间。", False, "--max-words", 5)


def test_cliches_are_listed(demo):
    out = check(demo, "我们踔厉奋发，再上新台阶。", True)
    assert "踔厉奋发×1" in out and "再上新台阶×1" in out


def test_rejected_draft_makes_no_word_file(demo):
    draft = demo.write("测试草稿.md", "全年授课300学时。")
    demo.run("build_docx.py", "--draft", draft, "--out", "不该出现.docx", "--year", 2026, ok=False)
    assert not (demo.out / "不该出现.docx").exists()


@pytest.mark.parametrize("like", [None, SAMPLE])
def test_word_output(demo, like):
    args = ["--draft", EXAMPLES / "draft.md", "--out", f"总结{'范文版式' if like else '公文版式'}.docx", "--year", 2026,
            "--samples", SAMPLE, *(["--like", like] if like else [])]
    first, second = demo.run("build_docx.py", *args), demo.run("build_docx.py", *args)
    path = demo.out / args[3]
    doc = docx.Document(str(path))
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "共256学时" in text and "2026年12月29日" in text
    assert "来源" not in text and "320" not in text
    assert "_v2" in second.out and path.with_name(path.stem + "_v2.docx").exists(), "同名成品应另存，不覆盖"
    if like:
        sample = docx.Document(str(demo.path / "历年" / SAMPLE))
        assert doc.sections[0].left_margin == sample.sections[0].left_margin
        assert "请检查是否过期" in first.out and "2025年" in first.out


def test_macro_sample_leaves_no_macro_type(blank):
    source = blank.path / "历年" / SAMPLE
    common._retype(source, source.with_name("2025年度述职.docm"), common.DOCX_TYPE, common.DOCM_TYPE)
    blank.prepare()
    blank.run("build_docx.py", "--draft", EXAMPLES / "draft.md", "--out", "照宏范文.docx", "--year", 2026,
              "--like", "2025年度述职.docm")
    assert "共256学时" in "\n".join(p.text for p in docx.Document(str(blank.out / "照宏范文.docx")).paragraphs)
