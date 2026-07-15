#!/usr/bin/env python3
"""
Lawsort - 法条原文件转 Markdown 工具

将指定文件夹中的 txt / docx / pdf 法条原文件批量转换为 Markdown 格式。
转换后的 .md 文件保存在同目录下的 md_output/ 子文件夹中。

用法:
    python convert_to_md.py <文件夹路径> [--output <输出目录>]

示例:
    python convert_to_md.py /path/to/legal_docs
    python convert_to_md.py /path/to/legal_docs --output /path/to/output

依赖:
    pip install python-docx pypdf
"""

import sys
import os
import argparse
from pathlib import Path


def convert_txt_to_md(txt_path):
    """将 txt 文件内容转为 markdown（基本保持原样，仅添加标题层级）。"""
    # 尝试多种编码，兼容中文法条文件常见的 GBK/GB2312 编码
    encodings = ["utf-8", "gbk", "gb2312", "big5", "latin-1"]
    content = None
    for enc in encodings:
        try:
            with open(txt_path, "r", encoding=enc) as f:
                content = f.read()
            break
        except (UnicodeDecodeError, LookupError):
            continue

    if content is None:
        print(f"  错误: 无法解码文件 {txt_path.name}，请确认文件编码")
        return None

    # 如果文件名第一行不是标题，用文件名作为一级标题
    filename = txt_path.stem
    md_content = f"# {filename}\n\n{content}"
    return md_content


def convert_docx_to_md(docx_path):
    """将 docx 文件内容转为 markdown。"""
    try:
        from docx import Document
    except ImportError:
        print("错误: 需要安装 python-docx 库。请运行: pip install python-docx")
        return None

    doc = Document(str(docx_path))
    lines = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            lines.append("")
            continue

        style_name = para.style.name.lower() if para.style else ""

        # 根据段落样式映射为 markdown 标题层级
        if "heading 1" in style_name or "title" in style_name:
            lines.append(f"# {text}")
        elif "heading 2" in style_name:
            lines.append(f"## {text}")
        elif "heading 3" in style_name:
            lines.append(f"### {text}")
        elif "heading 4" in style_name:
            lines.append(f"#### {text}")
        elif "heading 5" in style_name:
            lines.append(f"##### {text}")
        elif "heading 6" in style_name:
            lines.append(f"###### {text}")
        elif "list" in style_name:
            lines.append(f"- {text}")
        else:
            lines.append(text)

        lines.append("")

    return "\n".join(lines)


def convert_pdf_to_md(pdf_path):
    """将 pdf 文件内容转为 markdown。"""
    try:
        from pypdf import PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfReader
        except ImportError:
            print("错误: 需要安装 pypdf 库。请运行: pip install pypdf")
            return None

    try:
        reader = PdfReader(str(pdf_path))
    except Exception as e:
        print(f"  错误: 无法读取 PDF 文件 {pdf_path.name}: {e}")
        return None

    lines = []
    for i, page in enumerate(reader.pages):
        try:
            text = page.extract_text()
        except Exception:
            text = None
        if text:
            if i > 0:
                lines.append("\n---\n")
            lines.append(text)

    if not lines:
        print(f"  警告: PDF 文件 {pdf_path.name} 未提取到文本（可能是扫描件）")
        return None

    # 添加文件名作为标题
    filename = pdf_path.stem
    md_content = f"# {filename}\n\n" + "\n".join(lines)
    return md_content


def convert_file(file_path, output_dir):
    """转换单个文件为 markdown 格式。"""
    suffix = file_path.suffix.lower()
    md_content = None

    if suffix == ".txt":
        md_content = convert_txt_to_md(file_path)
    elif suffix == ".docx":
        md_content = convert_docx_to_md(file_path)
    elif suffix == ".pdf":
        md_content = convert_pdf_to_md(file_path)
    else:
        print(f"  跳过不支持的文件类型: {file_path.name} ({suffix})")
        return False

    if md_content is None:
        print(f"  转换失败: {file_path.name}")
        return False

    # 写入输出文件
    md_filename = file_path.stem + ".md"
    md_path = output_dir / md_filename
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md_content)

    print(f"  转换成功: {file_path.name} -> {md_filename}")
    return True


def main():
    parser = argparse.ArgumentParser(
        description="将法条原文件 (txt/docx/pdf) 批量转换为 Markdown 格式"
    )
    parser.add_argument("input_dir", help="包含法条原文件的文件夹路径")
    parser.add_argument(
        "--output", "-o", help="输出目录 (默认为输入目录下的 md_output/)"
    )
    args = parser.parse_args()

    input_dir = Path(args.input_dir).resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        print(f"错误: 文件夹不存在或不是目录: {input_dir}")
        sys.exit(1)

    # 确定输出目录
    if args.output:
        output_dir = Path(args.output).resolve()
    else:
        output_dir = input_dir / "md_output"
    output_dir.mkdir(parents=True, exist_ok=True)

    # 支持的文件类型
    supported_extensions = {".txt", ".docx", ".pdf"}

    # 查找所有支持的文件
    files = [
        f
        for f in input_dir.iterdir()
        if f.is_file() and f.suffix.lower() in supported_extensions
    ]

    if not files:
        print(f"未在 {input_dir} 中找到 txt/docx/pdf 文件")
        sys.exit(0)

    print(f"找到 {len(files)} 个文件，开始转换...\n")

    success_count = 0
    fail_count = 0

    for file_path in sorted(files):
        if convert_file(file_path, output_dir):
            success_count += 1
        else:
            fail_count += 1

    print(f"\n转换完成: 成功 {success_count} 个, 失败 {fail_count} 个")
    print(f"输出目录: {output_dir}")


if __name__ == "__main__":
    main()
