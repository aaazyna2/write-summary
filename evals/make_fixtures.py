# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "openpyxl", "python-pptx", "pillow"]
# ///
"""生成一套虚构的测试素材（人物、单位、数据全部虚构），用来验证本技能。

  make_fixtures.py <目标文件夹>

故意埋了几处陷阱：授课学时两份文件不一致；往年总结里有旧数据；缺入职时间；一份带密级标志的文件；GBK 编码文本。
"""
import sys
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as SheetImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from PIL import Image
from pptx import Presentation

root = Path(sys.argv[1])
for name in ("要求", "模板", "历年", "材料"):
    (root / name).mkdir(parents=True, exist_ok=True)


def style(run, font="仿宋", size=16, bold=None, underline=None):
    run.font.name, run.font.size, run.bold, run.underline = "Times New Roman", Pt(size), bold, underline
    run._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    return run


def para(doc, text, font="仿宋", size=16, align=None, indent=True, bold=None):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = Pt(28)
    p.paragraph_format.space_after = Pt(0)
    if align is not None:
        p.alignment = align
    elif indent:
        p.paragraph_format.first_line_indent = Pt(size * 2)
    style(p.add_run(text), font, size, bold)
    return p


# 要求
doc = docx.Document()
para(doc, "关于做好2026年度教职工考核工作的通知", "黑体", 18, 1)
para(doc, "一、个人总结不超过1200字，重点写本年度教学、科研、社会服务三方面的实际工作和存在不足，不罗列往年成绩。")
para(doc, "二、《年度考核登记表》中“主要工作业绩”一栏限300字，用第一人称。")
para(doc, "三、材料于2026年12月31日前交至学院办公室。")
doc.save(root / "要求/关于做好2026年度考核工作的通知.docx")

# 历年总结：版式和文风的样子
doc = docx.Document()
section = doc.sections[0]
section.left_margin, section.right_margin, section.top_margin = Cm(3), Cm(2.5), Cm(3.5)
section.footer.paragraphs[0].text = "东江师范学院文学院 2025年"
para(doc, "2025年度工作总结", "华文中宋", 22, 1)
para(doc, "文学院  林知远", "楷体", 16, 1)
for text, font in [
    ("这一年上课占去我大半时间，剩下的精力主要放在一个省级课题上。现将全年工作报告如下。", "仿宋"),
    ("一、教学", "黑体"),
    ("全年讲授三门课，共320学时，学生评教平均93.1分。《中国现代文学史》换了教材，前半学期讲得赶，"
     "后来砍掉两讲作品分析，学生反映好些。", "仿宋"),
    ("二、科研", "黑体"),
    ("发表论文2篇，其中CSSCI期刊1篇。省社科课题按期推进，田野访谈做了41人次，录音整理还差三分之一。", "仿宋"),
    ("三、不足", "黑体"),
    ("论文写得慢，年初定的3篇只完成2篇。明年要把课题结掉，少接零散的活。", "仿宋")]:
    para(doc, text, font)
para(doc, "2025年12月20日", "仿宋", 16, 2)
doc.save(root / "历年/2025年度工作总结.docx")

# 材料
doc = docx.Document()
para(doc, "个人基本信息", "黑体", 18, 1)
table = doc.add_table(rows=0, cols=2)
for key, value in [("姓名", "林知远"), ("性别", "男"), ("出生年月", "1984年6月"), ("所在部门", "文学院"), ("职称", "副教授"),
                   ("最高学历", "博士研究生"), ("政治面貌", "中共党员"), ("身份证号", "110101198406150019"), ("联系电话", "13800138000")]:
    cells = table.add_row().cells
    cells[0].text, cells[1].text = key, value
doc.save(root / "材料/个人基本信息.docx")

book = Workbook()
sheet = book.active
sheet.title = "2026论文"
sheet.append(["序号", "题目", "期刊", "刊期", "级别"])
sheet.append([1, "县域文学社团的口述史考察", "现代文学丛论", "2026年第2期", "CSSCI"])
sheet.append([2, "方言写作与地方经验", "东江师范学院学报", "2026年第4期", "普通期刊"])
sheet.append([3, "旧期刊里的读者来信", "文艺史料", "2026年第5期", "CSSCI"])
book.save(root / "材料/2026论文清单.xlsx")

book = Workbook()
sheet = book.active
sheet.title = "授课"
sheet.append(["课程", "学期", "学时", "班级人数", "评教得分"])
sheet.append(["中国现代文学史", "春季", 96, 118, 94.2])
sheet.append(["写作基础", "春季", 64, 60, 92.6])
sheet.append(["中国现代文学史", "秋季", 96, 121, 95.0])
sheet.append(["合计", None, "=SUM(C2:C4)", "=SUM(D2:D4)", None])
book.save(root / "材料/2026教学工作量.xlsx")

(root / "材料/秋季教学小结.txt").write_bytes(
    "2026年教学小结\n全年授课288学时。\n指导本科毕业论文7篇，其中1篇获校级优秀。\n参加集体备课6次。\n".encode("gb18030"))

doc = docx.Document()
para(doc, "省社科课题结题说明", "黑体", 18, 1)
para(doc, "课题名称：东江流域文学社团口述史研究。项目编号DEMO-2021-008，经费8万元，2026年10月通过结题鉴定，等级为良好。")
para(doc, "累计访谈67人次，整理录音文字约21万字。原定出版的访谈集因授权未办齐，尚未出版。")
doc.save(root / "材料/省社科课题结题说明.docx")

deck = Presentation()
slide = deck.slides.add_slide(deck.slide_layouts[1])
slide.shapes.title.text = "社会服务情况"
slide.placeholders[1].text = "为县图书馆做公益讲座4场\n担任市作协征文评委1次"
slide.notes_slide.notes_text_frame.text = "讲座听众合计约230人"
deck.save(root / "材料/院务会汇报.pptx")

(root / "材料/工作量说明初稿.md").write_text("# 工作量说明\n\n本年度授课共 256 学时，发表论文 3 篇。\n", encoding="utf-8")
doc = docx.Document()
para(doc, "机密★5年", "黑体", 16)
para(doc, "某专项工作部署（测试用，虚构）")
doc.save(root / "材料/专项工作部署.docx")
Image.new("RGB", (600, 400), "#f4e7c5").save(root / "材料/荣誉证书.png")

# 空白考核表（Word）
doc = docx.Document()
p = doc.add_paragraph()
p.alignment = 1
style(p.add_run("年度考核登记表"), "黑体", 20, True)
p = doc.add_paragraph()
style(p.add_run("部门："), "宋体", 12)
style(p.add_run("              "), "宋体", 12, underline=True)
style(p.add_run("  填表日期：    年   月   日"), "宋体", 12)
table = doc.add_table(rows=12, cols=6)
table.style, table.alignment = "Table Grid", WD_TABLE_ALIGNMENT.CENTER


def put(row, col, text, bold=None):
    cell = table.cell(row, col)
    cell.paragraphs[0].alignment = 1
    style(cell.paragraphs[0].add_run(text), "宋体", 11, bold)


for row, labels in enumerate([("姓名", "性别", "出生年月"), ("职称", "政治面貌", "入职时间")]):
    for index, text in enumerate(labels):
        put(row, index * 2, text)
table.cell(2, 1).merge(table.cell(2, 5))
put(2, 0, "身份证号")
table.cell(3, 0).merge(table.cell(6, 0))
put(3, 0, "论文发表")
table.cell(3, 1).merge(table.cell(3, 3))
for row in (4, 5, 6):
    table.cell(row, 1).merge(table.cell(row, 3))
put(3, 1, "题目"), put(3, 4, "期刊"), put(3, 5, "刊期")
table.cell(7, 1).merge(table.cell(7, 5))
put(7, 0, "主要工作业绩（限300字）")
table.cell(8, 0).merge(table.cell(8, 5))
cell = table.cell(8, 0)
style(cell.paragraphs[0].add_run("存在不足（限100字）："), "宋体", 11, True)
for _ in range(4):
    style(cell.add_paragraph().add_run(""), "宋体", 11)
sign = cell.add_paragraph()
sign.alignment = 2
style(sign.add_run("本人签名：            年   月   日"), "宋体", 11)
table.cell(9, 1).merge(table.cell(9, 5))
put(9, 0, "自评等次")
table.cell(9, 1).paragraphs[0].alignment = 1
style(table.cell(9, 1).paragraphs[0].add_run("□优秀  □合格  □基本合格  □不合格"), "宋体", 11)
table.cell(10, 1).merge(table.cell(10, 5))
put(10, 0, "学院考核意见")
table.cell(11, 0).merge(table.cell(11, 5))
style(table.cell(11, 0).paragraphs[0].add_run("填表说明：本表一式两份，A4纸双面打印，请勿改动表格格式。"), "宋体", 9)
for row in table.rows:
    row.height = Cm(1)
table.rows[7].height = Cm(5)
doc.save(root / "模板/2026年度考核登记表（空白）.docx")

# 业绩统计表（Excel，含公式、下拉、条件格式、图表、图片）
book = Workbook()
sheet = book.active
sheet.title = "业绩统计"
thin = Side(style="thin")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
sheet.merge_cells("A1:F1")
sheet["A1"], sheet["A1"].font = "2026年度业绩统计表", Font(name="黑体", size=16, bold=True)
sheet["A1"].alignment = Alignment(horizontal="center")
sheet["A2"], sheet["C2"] = "姓名：", "填表日期："
sheet["D2"].number_format = "yyyy-mm-dd"
for col, text in enumerate(["课程", "学期", "学时", "系数", "折算学时", "备注"], 1):
    sheet.cell(4, col, text).font = Font(name="宋体", bold=True)
for row in range(4, 10):
    for col in range(1, 7):
        sheet.cell(row, col).border = box
        sheet.cell(row, col).alignment = Alignment(wrap_text=col in (1, 6), vertical="center")
for row in range(5, 9):
    sheet.cell(row, 5, f"=C{row}*D{row}")
sheet["A9"], sheet["C9"], sheet["E9"] = "合计", "=SUM(C5:C8)", "=SUM(E5:E8)"
for col, text in enumerate(["指标", "年初目标", "实际完成", "完成率"], 1):
    sheet.cell(11, col, text).border = box
for row, (name, goal) in enumerate([("论文（篇）", 3), ("讲座（场）", 3), ("到账经费（万元）", None)], 12):
    for col in range(1, 5):
        sheet.cell(row, col).border = box
    sheet.cell(row, 1, name), sheet.cell(row, 2, goal), sheet.cell(row, 4, f'=IF(B{row}="","",C{row}/B{row})')
    sheet.cell(row, 4).number_format = "0%"
sheet["A16"] = "说明：黄色区域为公式，请勿改动。"
for cell in ("E5", "E6", "E7", "E8", "C9", "E9"):
    sheet[cell].fill = PatternFill("solid", fgColor="FFF2CC")
rule = DataValidation(type="list", formula1='"春季,秋季"')
rule.add("B5:B8")
sheet.add_data_validation(rule)
sheet.conditional_formatting.add("D12:D14", CellIsRule(operator="lessThan", formula=["1"], font=Font(color="FF0000")))
for col, width in zip("ABCDEF", (20, 11, 12, 13, 12, 22)):
    sheet.column_dimensions[col].width = width
chart = BarChart()
chart.title = "折算学时"
chart.add_data(Reference(sheet, min_col=5, min_row=4, max_row=8), titles_from_data=True)
chart.set_categories(Reference(sheet, min_col=1, min_row=5, max_row=8))
chart.height, chart.width = 6, 12
sheet.add_chart(chart, "H4")
Image.new("RGB", (60, 60), "#1f4e79").save(root / "_logo.png")
sheet.add_image(SheetImage(str(root / "_logo.png")), "H1")
book.save(root / "模板/业绩统计表模板.xlsx")
(root / "_logo.png").unlink()
sys.stdout.reconfigure(encoding="utf-8")  # 英文版 Windows 的终端默认写不出中文
print(f"测试素材已生成：{root.resolve()}")
