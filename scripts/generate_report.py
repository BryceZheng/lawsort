#!/usr/bin/env python3
"""
Lawsort - Word 分析报告生成器

根据逐条穷举核查的结果数据，生成格式化的 Word 报告。
报告包含: 法律问题概述、涉及法律渊源、逐条分析表（法条原文 + 牵强程度 + 理由）、综合结论。

用法:
    python generate_report.py <分析数据JSON文件> [--output <输出docx路径>]

示例:
    python generate_report.py analysis_data.json
    python generate_report.py analysis_data.json --output /path/to/report.docx

JSON 数据格式:
{
    "legal_question": "法律问题概述文本",
    "sources": ["《XX法》", "《YY条例》"],
    "analyses": [
        {
            "source": "《XX法》",
            "article": "第X条",
            "original_text": "法条原文内容...",
    "relevance": "高度相关",
    "plausibility": "高度相关",
            "reason": "分析理由..."
        }
    ],
    "conclusion": "综合结论文本"
}

依赖:
    pip install python-docx
"""

import sys
import json
import argparse
from pathlib import Path
from datetime import datetime


def create_report(data, output_path):
    """根据分析数据生成 Word 报告。"""
    try:
        from docx import Document
        from docx.shared import Pt, Inches, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT
    except ImportError:
        print("错误: 需要安装 python-docx 库。请运行: pip install python-docx")
        sys.exit(1)

    doc = Document()

    # 设置默认字体（兼容不同操作系统）
    style = doc.styles["Normal"]
    font = style.font
    # 尝试使用跨平台兼容的中文字体
    import platform
    system = platform.system()
    if system == "Windows":
        font.name = "SimSun"
    elif system == "Darwin":
        font.name = "PingFang SC"
    else:
        font.name = "WenQuanYi Micro Hei"
    font.size = Pt(12)

    # === 标题页 ===
    title = doc.add_heading("法律问题调查与分析报告", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 生成日期
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    date_run = date_para.add_run(f"生成日期: {datetime.now().strftime('%Y年%m月%d日')}")
    date_run.font.size = Pt(11)
    date_run.font.color.rgb = RGBColor(128, 128, 128)

    doc.add_page_break()

    # === 一、法律问题概述 ===
    doc.add_heading("一、法律问题概述", level=1)
    question_text = data.get("legal_question", "未提供")
    doc.add_paragraph(question_text)

    # === 二、涉及法律渊源 ===
    doc.add_heading("二、涉及法律渊源", level=1)
    sources = data.get("sources", [])
    if sources:
        for i, source in enumerate(sources, 1):
            doc.add_paragraph(f"{i}. {source}")
    else:
        doc.add_paragraph("未指定法律渊源。")

    # === 三、逐条分析 ===
    doc.add_heading("三、逐条分析", level=1)

    analyses = data.get("analyses", [])

    if analyses:
        # 按法律渊源分组
        source_groups = {}
        for item in analyses:
            src = item.get("source", "未知来源")
            if src not in source_groups:
                source_groups[src] = []
            source_groups[src].append(item)

        for source_name, items in source_groups.items():
            doc.add_heading(source_name, level=2)

            # 创建分析表格
            table = doc.add_table(rows=1, cols=4)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            # 表头
            header_cells = table.rows[0].cells
            headers = ["条款", "牵强程度", "法条原文", "分析理由"]
            for i, header in enumerate(headers):
                header_cells[i].text = header
                # 设置表头加粗
                for paragraph in header_cells[i].paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.size = Pt(11)

            # 数据行
            for item in items:
                row = table.add_row()
                row.cells[0].text = item.get("article", "")
                row.cells[1].text = item.get("plausibility", "")
                row.cells[2].text = item.get("original_text", "")
                row.cells[3].text = item.get("reason", "")

                # 设置单元格字体大小
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.font.size = Pt(10)

            doc.add_paragraph("")  # 空行分隔

    # === 四、牵强程度说明 ===
    doc.add_heading("四、牵强程度说明", level=1)

    plausibility_levels = [
        ("高度相关", "条款直接规制该行为或情形，与待调查的法律问题高度吻合，无需额外论证即可适用。"),
        ("较强关联", "条款虽非直接规制，但有明确的法律适用路径或类推适用空间。"),
        ("一般关联", "条款有一定参考价值，但需要较强的法律论证才能适用。"),
        ("较弱关联", "条款仅在极特殊或扩张解释下才可能与待调查的法律问题产生关联，实际适用可能性较低。"),
        ("不相关", "条款与待调查的法律问题无任何关联。"),
    ]

    for level, desc in plausibility_levels:
        p = doc.add_paragraph()
        run = p.add_run(f"【{level}】")
        run.font.bold = True
        p.add_run(f" {desc}")

    # === 五、综合结论 ===
    doc.add_heading("五、综合结论", level=1)
    conclusion = data.get("conclusion", "未提供结论。")
    doc.add_paragraph(conclusion)

    # 保存文档
    doc.save(str(output_path))
    print(f"报告已生成: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="生成法律分析 Word 报告")
    parser.add_argument("data_file", help="分析数据 JSON 文件路径")
    parser.add_argument(
        "--output", "-o", help="输出 docx 文件路径 (默认为当前目录下的 法律分析报告.docx)"
    )
    args = parser.parse_args()

    data_path = Path(args.data_file).resolve()
    if not data_path.exists():
        print(f"错误: 数据文件不存在: {data_path}")
        sys.exit(1)

    with open(data_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    if args.output:
        output_path = Path(args.output).resolve()
    else:
        output_path = Path.cwd() / "法律分析报告.docx"

    create_report(data, output_path)


if __name__ == "__main__":
    main()
