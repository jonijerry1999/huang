#!/usr/bin/env python3
"""
生成示例模版文件，供测试使用
运行: python create_sample_templates.py
"""

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def create_template1():
    doc = Document()

    # 标题
    title = doc.add_heading("通知书", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # 正文
    p1 = doc.add_paragraph()
    p1.add_run("尊敬的 ").font.size = Pt(12)
    run_xxx = p1.add_run("XXX")
    run_xxx.bold = True
    run_xxx.font.size = Pt(12)
    p1.add_run(" 先生/女士：").font.size = Pt(12)

    doc.add_paragraph()

    p2 = doc.add_paragraph()
    p2.add_run("    您好！经公司研究决定，兹任命 ").font.size = Pt(12)
    run_xxx2 = p2.add_run("XXX")
    run_xxx2.bold = True
    run_xxx2.font.size = Pt(12)
    p2.add_run(" 担任 ").font.size = Pt(12)
    run_ooo = p2.add_run("OOO")
    run_ooo.bold = True
    run_ooo.font.size = Pt(12)
    p2.add_run(" 一职，即日起生效。").font.size = Pt(12)

    doc.add_paragraph()

    p3 = doc.add_paragraph()
    p3.add_run("    请 ").font.size = Pt(12)
    run_xxx3 = p3.add_run("XXX")
    run_xxx3.bold = True
    run_xxx3.font.size = Pt(12)
    p3.add_run(" 尽快完成相关工作交接，履行 ").font.size = Pt(12)
    run_ooo2 = p3.add_run("OOO")
    run_ooo2.bold = True
    run_ooo2.font.size = Pt(12)
    p3.add_run(" 职责。").font.size = Pt(12)

    doc.add_paragraph()
    doc.add_paragraph()

    # 签名区域
    p_sign = doc.add_paragraph()
    p_sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sign.add_run("人力资源部\n____年____月____日").font.size = Pt(12)

    doc.save("模版1_通知书.docx")
    print("已生成: 模版1_通知书.docx")


def create_template2():
    doc = Document()

    # 标题
    title = doc.add_heading("工作证明", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # 正文
    p1 = doc.add_paragraph()
    p1.add_run("    兹证明 ").font.size = Pt(12)
    run_xxx = p1.add_run("XXX")
    run_xxx.bold = True
    run_xxx.font.size = Pt(12)
    p1.add_run(" 系我单位正式员工，现担任 ").font.size = Pt(12)
    run_ooo = p1.add_run("OOO")
    run_ooo.bold = True
    run_ooo.font.size = Pt(12)
    p1.add_run(" 职务。").font.size = Pt(12)

    doc.add_paragraph()

    p2 = doc.add_paragraph()
    p2.add_run("    该员工（XXX）工作表现良好，特此证明。").font.size = Pt(12)

    doc.add_paragraph()

    # 表格示例
    table = doc.add_table(rows=3, cols=2)
    table.style = "Table Grid"
    cells = table.rows[0].cells
    cells[0].text = "姓名"
    cells[1].text = "XXX"
    cells = table.rows[1].cells
    cells[0].text = "职务"
    cells[1].text = "OOO"
    cells = table.rows[2].cells
    cells[0].text = "单位"
    cells[1].text = "示例公司"

    doc.add_paragraph()
    doc.add_paragraph()

    # 签名区域
    p_sign = doc.add_paragraph()
    p_sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sign.add_run("（公章）\n____年____月____日").font.size = Pt(12)

    doc.save("模版2_工作证明.docx")
    print("已生成: 模版2_工作证明.docx")


if __name__ == "__main__":
    create_template1()
    create_template2()
    print("\n示例模版已创建完毕！")
    print("接下来编辑 names.csv 后运行：")
    print("  python batch_generator.py --template1 模版1_通知书.docx --template2 模版2_工作证明.docx --names names.csv")
