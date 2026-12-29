"""盘点、提取、比对：看得全、读得准、不碰原件、不擅自读涉密内容。"""
import json
import zipfile

import common
from conftest import FORM


def categories(folder):
    data = json.loads((folder.work / "盘点.json").read_text(encoding="utf-8"))
    return {item["path"]: item["category"] for item in data["files"]}


def test_scan_sorts_files_by_role(demo):
    found = categories(demo)
    assert found["要求/关于做好2026年度考核工作的通知.docx"] == "要求通知"
    assert found[f"模板/{FORM}"] == "空白模板"
    assert found["历年/2025年度工作总结.docx"] == "历年范文"
    assert found["材料/2026教学工作量.xlsx"] == "佐证材料"
    assert found["材料/荣誉证书.png"] == "图片"


def test_scan_ignores_its_own_output(demo):
    assert not [path for path in categories(demo) if "写总结_输出" in path]


def test_scan_reports_versions_and_duplicates(blank):
    source = blank.path / "材料" / "工作量说明初稿.md"
    (blank.path / "材料" / "工作量说明终稿.md").write_text("改过的内容", encoding="utf-8")
    (blank.path / "材料" / "另存.md").write_bytes(source.read_bytes())
    out = blank.run("scan_folder.py", "--year", 2026).out
    assert "多个版本" in out and "工作量说明终稿.md" in out
    assert "内容完全相同" in out and "另存.md" in out


def test_empty_folder_gives_plain_message(tmp_path):
    from conftest import Folder
    assert "文件夹是空的" in Folder(tmp_path).run("scan_folder.py", ok=False).out


def test_text_carries_locations(demo):
    assert "[授课!2] A: 中国现代文学史 | B: 春季 | C: 96" in demo.text("教学工作量")
    assert "[T1.R1] C1: 姓名 | C2: 林知远" in demo.text("个人基本信息")
    assert "[第1张] 备注：讲座听众合计约230人" in demo.text("院务会汇报")


def test_gbk_text_is_decoded(demo):
    assert "[L2] 全年授课288学时。" in demo.text("秋季教学小结")


def test_classified_body_is_not_saved(demo):
    assert not list((demo.work / "提取文本").glob("*专项工作部署*"))
    index = (demo.work / "提取索引.json").read_text(encoding="utf-8")
    assert "正文带密级标志" in index and "某专项工作部署" not in index


def test_classified_name_is_not_opened(blank):
    (blank.path / "材料" / "机密名单.txt").write_text("内部内容", encoding="utf-8")
    blank.run("scan_folder.py", "--year", 2026)
    assert "文件名疑似涉密，未读取" in blank.run("read_docs.py").out
    assert not list((blank.work / "提取文本").glob("*机密名单*"))


def test_macro_document_is_readable(blank):
    source, target = blank.path / "材料" / "省社科课题结题说明.docx", blank.path / "材料" / "带宏说明.docm"
    common._retype(source, target, common.DOCX_TYPE, common.DOCM_TYPE)
    blank.prepare()
    assert "累计访谈67人次" in blank.text("带宏说明")


def test_broken_file_does_not_stop_the_rest(blank):
    (blank.path / "材料" / "坏文件.docx").write_bytes(b"not a zip")
    blank.run("scan_folder.py", "--year", 2026)
    assert "读取失败" in blank.run("read_docs.py").out
    assert "林知远" in blank.text("个人基本信息")


def test_conflicting_numbers_are_flagged(demo):
    out = demo.run("search_facts.py", "--keywords", "授课").out
    assert "说法不一" in out and "256学时" in out and "288学时" in out


def test_image_transcript_becomes_a_source(blank):
    blank.prepare()
    note = blank.write("转写.txt", "荣誉证书\n林知远同志获2026年度教学质量二等奖")
    blank.run("read_docs.py", "--transcript", "荣誉证书.png", note)
    draft = blank.write("草稿.md", "获2026年度教学质量二等奖。〔来源：荣誉证书.png L2〕")
    blank.run("check_draft.py", "--draft", draft, "--year", 2026)


def test_originals_stay_untouched(demo):
    assert "完全一致" in demo.run("scan_folder.py", "--verify").out


def test_verify_notices_a_change(blank):
    blank.prepare()
    (blank.path / "材料" / "工作量说明初稿.md").write_text("改了", encoding="utf-8")
    assert "内容有变化：材料/工作量说明初稿.md" in blank.run("scan_folder.py", "--verify", ok=False).out


def test_retype_keeps_every_part(demo, tmp_path):
    source, target = demo.path / "模板" / FORM, tmp_path / "a.docm"
    common._retype(source, target, common.DOCX_TYPE, common.DOCM_TYPE)
    with zipfile.ZipFile(source) as a, zipfile.ZipFile(target) as b:
        assert a.namelist() == b.namelist()
        assert [n for n in a.namelist() if a.read(n) != b.read(n)] == ["[Content_Types].xml"]
