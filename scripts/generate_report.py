#!/usr/bin/env python3
"""
Lawsort - Word 分析报告生成器

根据逐条穷举核查的结果数据，生成格式化的 Word 报告。
报告包含: 法律问题概述、涉及法律渊源、逐条分析表（法条原文 + 牵强程度 + 理由）、综合结论。

用法:
    python generate_report.py <分析数据JSON文件> [--output <输出docx路径>] [--all]

示例:
    python generate_report.py analysis_data.json
    python generate_report.py analysis_data.json --output /path/to/report.docx
    python generate_report.py analysis_data.json --all

默认模式（精简）：仅包含「高度相关」至「较弱关联」的条款。
完整模式（--all）：包含所有条款（含「不相关」），用于存档。

JSON 数据格式:
{
    "legal_question": "法律问题概述文本",
    "sources": ["《XX法》", "《YY条例》"],
    "analyses": [
        {
            "source": "《XX法》",
            "article": "第X条",
            "original_text": "法条原文内容...",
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
import platform
from pathlib import Path
from datetime import datetime


def add_page_numbers(doc):
    """在页脚中央添加页码。"""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    section = doc.sections[0]
    footer = section.footer
    para = footer.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run()

    for field_type in ("begin", "separate", "end"):
        if field_type == "begin":
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), "begin")
            run._r.append(fld)
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = " PAGE \\* MERGEFORMAT "
            run._r.append(instr)
        elif field_type == "separate":
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), "separate")
            run._r.append(fld)
        else:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), "end")
            run._r.append(fld)


def create_report(data, output_path, include_all=False):
    """根据分析数据生成 Word 报告。默认精简模式（排除不相关），传 include_all=True 生成完整版。"""
    try:
        from docx import Document
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.enum.table import WD_TABLE_ALIGNMENT
    except ImportError:
        print("错误: 需要安装 python-docx 库。请运行: pip install python-docx")
        sys.exit(1)

    doc = Document()

    # 设置默认字体（自动适配操作系统）
    # 必须通过 XML 同时设置 w:eastAsia，否则 Word 回退到模板默认的「ＭＳ 明朝」日文字体
    from docx.oxml.ns import qn as _qn
    from docx.oxml import OxmlElement as _OxmlElement

    system = platform.system()
    font_name = {"Windows": "Microsoft YaHei", "Darwin": "PingFang SC"}.get(system, "WenQuanYi Micro Hei")

    def _apply_cjk_font(style_elem, name, size_pt=None):
        """设置样式的四种字体属性（ascii/hAnsi/eastAsia/cs），覆盖模板日文字体默认值。"""
        rPr = style_elem.find(_qn("w:rPr"))
        if rPr is None:
            rPr = _OxmlElement("w:rPr")
            style_elem.append(rPr)
        rFonts = rPr.find(_qn("w:rFonts"))
        if rFonts is None:
            rFonts = _OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rFonts.set(_qn(attr), name)
        if size_pt is not None:
            sz = rPr.find(_qn("w:sz"))
            if sz is None:
                sz = _OxmlElement("w:sz")
                rPr.append(sz)
            sz.set(_qn("w:val"), str(int(size_pt * 2)))
            szCs = rPr.find(_qn("w:szCs"))
            if szCs is None:
                szCs = _OxmlElement("w:szCs")
                rPr.append(szCs)
            szCs.set(_qn("w:val"), str(int(size_pt * 2)))

    _apply_cjk_font(doc.styles["Normal"].element, font_name, size_pt=12)

    # 添加页码
    add_page_numbers(doc)

    # === 标题页 ===
    title = doc.add_heading("法律问题调查与分析报告", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    date_run = date_para.add_run(f"生成日期: {datetime.now().strftime('%Y年%m月%d日')}")
    date_run.font.size = Pt(11)
    date_run.font.color.rgb = RGBColor(128, 128, 128)

    doc.add_page_break()

    # === 一、法律问题概述 ===
    doc.add_heading("一、法律问题概述", level=1)
    doc.add_paragraph(data.get("legal_question", "未提供"))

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
    if not include_all:
        analyses = [item for item in analyses if item.get("plausibility") != "不相关"]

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

            table = doc.add_table(rows=1, cols=4)
            table.style = "Table Grid"
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False

            # 设置列宽（总计约 16cm，适配 A4 版心）
            col_widths = [Cm(2.0), Cm(2.5), Cm(7.0), Cm(4.5)]
            for col_idx, width in enumerate(col_widths):
                for cell in table.columns[col_idx].cells:
                    cell.width = width

            # 表头
            header_cells = table.rows[0].cells
            for i, header in enumerate(["条款", "牵强程度", "法条原文", "分析理由"]):
                header_cells[i].text = header
                for para in header_cells[i].paragraphs:
                    for run in para.runs:
                        run.font.bold = True
                        run.font.size = Pt(11)

            # 数据行
            for item in items:
                row = table.add_row()
                # 兼容旧版 relevance 字段
                plausibility = item.get("plausibility") or item.get("relevance", "")
                row.cells[0].text = item.get("article", "")
                row.cells[1].text = plausibility
                row.cells[2].text = item.get("original_text", "")
                row.cells[3].text = item.get("reason", "")

                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            run.font.size = Pt(10)

            doc.add_paragraph("")

    # === 四、牵强程度说明 ===
    doc.add_heading("四、牵强程度说明", level=1)

    for level, desc in [
        ("高度相关", "条款直接规制该行为或情形，与待调查的法律问题高度吻合，无需额外论证即可适用。"),
        ("较强关联", "条款虽非直接规制，但有明确的法律适用路径或类推适用空间。"),
        ("一般关联", "条款有一定参考价值，但需要较强的法律论证才能适用。"),
        ("较弱关联", "条款仅在极特殊或扩张解释下才可能与待调查的法律问题产生关联，实际适用可能性较低。"),
        ("不相关", "条款与待调查的法律问题无任何关联。"),
    ]:
        p = doc.add_paragraph()
        p.add_run(f"【{level}】").font.bold = True
        p.add_run(f" {desc}")

    # === 五、综合结论 ===
    doc.add_heading("五、综合结论", level=1)
    doc.add_paragraph(data.get("conclusion", "未提供结论。"))

    doc.save(str(output_path))
    print(f"报告已生成: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="生成法律分析 Word 报告")
    parser.add_argument("data_file", help="分析数据 JSON 文件路径")
    parser.add_argument(
        "--output", "-o",
        help="输出 docx 文件路径 (默认: 当前目录下的 法律分析报告.docx)",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="完整模式：报告包含所有条款（含「不相关」），用于存档。默认为精简模式（仅高度相关至较弱关联）",
    )
    args = parser.parse_args()

    data_path = Path(args.data_file).resolve()
    if not data_path.exists():
        print(f"错误: 数据文件不存在: {data_path}")
        sys.exit(1)

    with open(data_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    output_path = Path(args.output).resolve() if args.output else Path.cwd() / "法律分析报告.docx"

    create_report(data, output_path, include_all=args.all)


if __name__ == "__main__":
    main()
