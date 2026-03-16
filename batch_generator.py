#!/usr/bin/env python3
"""
批量文档生成工具
用法: python batch_generator.py --template1 模版1.docx --template2 模版2.docx --names names.csv
"""

import argparse
import csv
import os
import sys
from copy import deepcopy
from pathlib import Path

try:
    from docx import Document
    from docx.oxml.ns import qn
except ImportError:
    print("请先安装依赖: pip install python-docx")
    sys.exit(1)


def replace_text_in_paragraph(paragraph, replacements: dict):
    """替换段落中的占位符，保留原始格式"""
    for run in paragraph.runs:
        for placeholder, value in replacements.items():
            if placeholder in run.text:
                run.text = run.text.replace(placeholder, value)

    # 处理跨 run 的占位符
    full_text = "".join(run.text for run in paragraph.runs)
    for placeholder, value in replacements.items():
        if placeholder in full_text:
            full_text = full_text.replace(placeholder, value)
            # 将全文放入第一个 run，清空其余
            if paragraph.runs:
                paragraph.runs[0].text = full_text
                for run in paragraph.runs[1:]:
                    run.text = ""
            break


def replace_in_table(table, replacements: dict):
    """替换表格中的占位符"""
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_text_in_paragraph(paragraph, replacements)


def replace_in_document(doc: "Document", replacements: dict):
    """替换文档中所有占位符（正文 + 表格 + 页眉/页脚）"""
    # 正文段落
    for paragraph in doc.paragraphs:
        replace_text_in_paragraph(paragraph, replacements)

    # 表格
    for table in doc.tables:
        replace_in_table(table, replacements)

    # 页眉和页脚
    for section in doc.sections:
        for header_footer in [section.header, section.footer,
                               section.even_page_header, section.even_page_footer,
                               section.first_page_header, section.first_page_footer]:
            try:
                for paragraph in header_footer.paragraphs:
                    replace_text_in_paragraph(paragraph, replacements)
                for table in header_footer.tables:
                    replace_in_table(table, replacements)
            except Exception:
                pass


def generate_documents(template_path: str, replacements: dict, output_path: str):
    """基于模版生成单个文档"""
    doc = Document(template_path)
    replace_in_document(doc, replacements)
    doc.save(output_path)


def load_names(csv_path: str) -> list[dict]:
    """从CSV文件加载名字对列表"""
    names = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            names.append(row)
    return names


def sanitize_filename(name: str) -> str:
    """清理文件名中的非法字符"""
    invalid_chars = r'\/:*?"<>|'
    for ch in invalid_chars:
        name = name.replace(ch, "_")
    return name.strip()


def main():
    parser = argparse.ArgumentParser(
        description="批量生成Word文档，将模版中的占位符替换为指定内容"
    )
    parser.add_argument("--template1", required=True, help="第一个Word模版路径")
    parser.add_argument("--template2", required=True, help="第二个Word模版路径")
    parser.add_argument("--names", required=True, help="CSV名字列表路径（含 XXX 和 OOO 列）")
    parser.add_argument("--output", default="output", help="输出目录（默认: output）")
    parser.add_argument(
        "--xxx-col", default="XXX", help="CSV中代表XXX替换内容的列名（默认: XXX）"
    )
    parser.add_argument(
        "--ooo-col", default="OOO", help="CSV中代表OOO替换内容的列名（默认: OOO）"
    )
    parser.add_argument(
        "--placeholder-xxx", default="XXX", help="模版中XXX占位符的实际文本（默认: XXX）"
    )
    parser.add_argument(
        "--placeholder-ooo", default="OOO", help="模版中OOO占位符的实际文本（默认: OOO）"
    )

    args = parser.parse_args()

    # 验证输入文件
    for path, label in [(args.template1, "模版1"), (args.template2, "模版2"), (args.names, "CSV")]:
        if not os.path.exists(path):
            print(f"错误: {label} 文件不存在: {path}")
            sys.exit(1)

    # 创建输出目录
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    # 加载名字列表
    names = load_names(args.names)
    if not names:
        print("CSV文件中没有数据！")
        sys.exit(1)

    # 检查列名是否存在
    first_row = names[0]
    if args.xxx_col not in first_row:
        print(f"错误: CSV中找不到列 '{args.xxx_col}'，当前列: {list(first_row.keys())}")
        sys.exit(1)
    if args.ooo_col not in first_row:
        print(f"错误: CSV中找不到列 '{args.ooo_col}'，当前列: {list(first_row.keys())}")
        sys.exit(1)

    template1_name = Path(args.template1).stem
    template2_name = Path(args.template2).stem

    success_count = 0
    error_count = 0

    print(f"开始生成文档，共 {len(names)} 条记录...")
    print("-" * 50)

    for i, row in enumerate(names, 1):
        xxx_value = row[args.xxx_col].strip()
        ooo_value = row[args.ooo_col].strip()

        if not xxx_value and not ooo_value:
            print(f"  跳过第 {i} 行（空行）")
            continue

        replacements = {
            args.placeholder_xxx: xxx_value,
            args.placeholder_ooo: ooo_value,
        }

        safe_xxx = sanitize_filename(xxx_value)
        safe_ooo = sanitize_filename(ooo_value)

        try:
            # 生成模版1的文档
            out1 = output_dir / f"{template1_name}_{safe_xxx}_{safe_ooo}.docx"
            generate_documents(args.template1, replacements, str(out1))

            # 生成模版2的文档
            out2 = output_dir / f"{template2_name}_{safe_xxx}_{safe_ooo}.docx"
            generate_documents(args.template2, replacements, str(out2))

            print(f"  [{i}/{len(names)}] ✓ XXX={xxx_value}, OOO={ooo_value}")
            print(f"         → {out1.name}")
            print(f"         → {out2.name}")
            success_count += 1

        except Exception as e:
            print(f"  [{i}/{len(names)}] ✗ XXX={xxx_value}, OOO={ooo_value} | 错误: {e}")
            error_count += 1

    print("-" * 50)
    print(f"完成！成功: {success_count} 条，失败: {error_count} 条")
    print(f"输出目录: {output_dir.resolve()}")


if __name__ == "__main__":
    main()
