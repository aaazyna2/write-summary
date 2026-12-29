"""填表：内容进对格子，版式、公式、图片不动，拿不准的不写。"""
import copy
import json
import zipfile

import docx
import openpyxl

import common
from conftest import FORM, SHEET


def fill(folder, template, values, *args, ok=True):
    path = folder.write("测试填写.json", values)
    return folder.run("fill_template.py", "--template", template, "--values", path, "--year", 2026, *args, ok=ok)


def rejected(folder, base, template=FORM, **changes):
    """改动示例中的几个字段，返回被拒绝的理由。"""
    values = {**copy.deepcopy(base), **changes}
    out = fill(folder, template, values, "--out", "不该出现", ok=False).out
    assert "没有写出任何文件" in out
    assert not list(folder.out.glob("不该出现*"))
    return out


def cells(path):
    return {cell.addr: cell.text for table in common.DocxView(common.open_docx(path)).tables for cell in table.cells}


def test_fields_are_recognised(demo):
    spec = json.loads((demo.work / "字段清单" / "2026年度考核登记表（空白）.json").read_text(encoding="utf-8"))
    fields = {field["label"]: field for field in spec["fields"]}
    assert fields["主要工作业绩（限300字）"]["limit"] == [None, 300]
    assert fields["自评等次"]["options"] == ["优秀", "合格", "基本合格", "不合格"]
    assert fields["论文发表"]["type"] == "list" and len(fields["论文发表"]["rows"]) == 3
    assert fields["学院考核意见"]["reserved"] and fields["本人签名"]["reserved"]


def test_word_form(demo, form_values):
    out = fill(demo, FORM, form_values, "--out", "考核表.docx").out
    assert "页面设置、表格样式、列宽、图片与模板一致" in out
    found = cells(demo.out / "考核表.docx")
    assert found["T1.R1.C2"] == "林知远"
    assert found["T1.R2.C6"] == "【待补充：入职年月】"
    assert found["T1.R3.C2"] == "110101198406150019"
    assert found["T1.R6.C2"] == "方言写作与地方经验"
    assert "共256学时" in found["T1.R8.C2"]
    assert "授权未办齐" in found["T1.R9.C1"] and "本人签名：" in found["T1.R9.C1"]
    assert "☑合格" in found["T1.R10.C2"] and "□优秀" in found["T1.R10.C2"]
    assert found["T1.R11.C2"] == "", "学院意见应当留空"


def test_macro_template_stays_macro_enabled(blank, form_values):
    template = blank.path / "模板" / "带宏考核表.docm"
    common._retype(blank.path / "模板" / FORM, template, common.DOCX_TYPE, common.DOCM_TYPE)
    blank.prepare().run("inspect_template.py", "--template", template)
    fill(blank, template.name, form_values, "--out", "带宏成品.docm")
    result = blank.out / "带宏成品.docm"
    with zipfile.ZipFile(result) as package:
        assert common.DOCM_TYPE in package.read("[Content_Types].xml")
    assert cells(result)["T1.R1.C2"] == "林知远"


def test_excel_form(demo, sheet_values):
    out = fill(demo, SHEET, sheet_values, "--out", "统计表.xlsx").out
    assert "图片图表与模板一致" in out and "故留空" in out
    before, after = demo.path / "模板" / SHEET, demo.out / "统计表.xlsx"
    sheet = openpyxl.load_workbook(after)["业绩统计"]
    assert [sheet[f"C{row}"].value for row in (5, 6, 7)] == [96, 64, 96]
    assert sheet["B7"].value == "秋季" and sheet["C9"].value == "=SUM(C5:C8)" and sheet["E5"].value == "=C5*D5"
    assert sheet["D2"].is_date and sheet["D2"].value.strftime("%Y-%m-%d") == "2026-12-29"
    assert sheet["B14"].value is None and sheet["C14"].value is None
    with zipfile.ZipFile(before) as a, zipfile.ZipFile(after) as b:
        parts = [name for name in a.namelist() if "/media/" in name or "/charts/" in name or "/drawings/" in name]
        assert parts and all(a.read(name) == b.read(name) for name in parts)


def test_check_only_writes_nothing(demo, form_values):
    before = set(demo.out.iterdir())
    assert "核对通过，可以写入" in fill(demo, FORM, form_values, "--check-only").out
    assert set(demo.out.iterdir()) == before


def test_too_long(demo, form_values):
    entry = {"value": "讲课。" * 101, "source": "用户口述"}
    assert "超过 300 字上限" in rejected(demo, form_values, F11=entry)


def test_unknown_number(demo, form_values):
    entry = {"value": "全年讲授300学时。", "source": "2026教学工作量.xlsx"}
    assert "数字 300 在所引素材中找不到" in rejected(demo, form_values, F11=entry)


def test_missing_source(demo, form_values):
    assert "没有写来源" in rejected(demo, form_values, F03={"value": "林知远"})


def test_approval_box_is_reserved(demo, form_values):
    entry = {"value": "同意", "source": "用户口述"}
    assert "签批栏" in rejected(demo, form_values, F15=entry)


def test_unknown_option(demo, form_values):
    assert "没有“良好”这个选项" in rejected(demo, form_values, F14={"check": ["良好"], "source": "用户确认"})


def test_too_many_rows(demo, form_values):
    rows = form_values["F10"]["rows"]
    entry = {"source": "2026论文清单.xlsx", "rows": rows + rows[:1]}
    assert "表里只有 3 行" in rejected(demo, form_values, F10=entry)
    fill(demo, FORM, {**form_values, "F10": {**entry, "add_rows": True}}, "--out", "增行.docx")
    assert len(docx.Document(str(demo.out / "增行.docx")).tables[0].rows) == 13


def test_dropdown_and_formula_columns(demo, sheet_values):
    row = {"课程": "写作基础", "学期": "夏季", "学时": 64, "折算学时": 76.8, "source": "用户口述"}
    out = rejected(demo, sheet_values, SHEET, F03={"rows": [row]})
    assert "“夏季”不在“学期”的下拉选项里" in out and "“折算学时”是公式列" in out


def test_template_must_be_named_when_ambiguous(demo, form_values):
    path = demo.write("测试填写.json", form_values)
    assert "请用 --template 指明" in demo.run("fill_template.py", "--values", path, "--check-only", ok=False).out


def test_originals_survive_filling(demo, form_values, sheet_values):
    fill(demo, FORM, form_values, "--out", "再填.docx")
    fill(demo, SHEET, sheet_values, "--out", "再填.xlsx")
    assert "完全一致" in demo.run("scan_folder.py", "--verify").out
