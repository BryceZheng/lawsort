#!/usr/bin/env python3
"""
Lawsort - 法条原文件转 Markdown 工具

将指定文件夹中的 txt / docx / pdf / md 法条原文件批量转换为 Markdown 格式。
转换后的 .md 文件保存在同目录下的 md_output/ 子文件夹中。
已是 .md 格式的文件直接复制到输出目录，无需转换。

用法:
    python convert_to_md.py <文件夹路径> [--output <输出目录>]

示例:
    python convert_to_md.py /path/to/legal_docs
    python convert_to_md.py /path/to/legal_docs --output /path/to/output

依赖:
    pip install python-docx pypdf
"""

import sys
import shutil
import argparse
from pathlib import Path


def convert_txt_to_md(txt_path):
    """将 txt 文件内容转为 markdown。"""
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

    filename = txt_path.stem
    return f"# {filename}\n\n{content}"


def convert_docx_to_md(docx_path):
    """将 docx 文件内容转为 markdown，包含段落与表格。"""
    try:
        from docx import Document
    except ImportError:
        print("错误: 需要安装 python-docx 库。请运行: pip install python-docx")
        return None

    doc = Document(str(docx_path))
    lines = []

    # 段落处理
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            lines.append("")
            continue

        style_name = para.style.name.lower() if para.style else ""

        # 同时匹配英文样式名（"heading 1"）和中文样式名（"标题 1"）
        # 注意："标题" 用精确匹配，避免作为子字符串误匹配"标题 2"、"标题 3"等
        if any(s in style_name for s in ("heading 1", "标题 1", "title")) or style_name == "标题":
            lines.append(f"# {text}")
        elif any(s in style_name for s in ("heading 2", "标题 2")):
            lines.append(f"## {text}")
        elif any(s in style_name for s in ("heading 3", "标题 3")):
            lines.append(f"### {text}")
        elif any(s in style_name for s in ("heading 4", "标题 4")):
            lines.append(f"#### {text}")
        elif any(s in style_name for s in ("heading 5", "标题 5")):
            lines.append(f"##### {text}")
        elif any(s in style_name for s in ("heading 6", "标题 6")):
            lines.append(f"###### {text}")
        elif "list" in style_name:
            lines.append(f"- {text}")
        else:
            lines.append(text)

        lines.append("")

    # 表格处理（置于段落之后，保留表格内容）
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            if any(cells):
                lines.append(" | ".join(cells))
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
        print(f"  警告: PDF 文件 {pdf_path.name} 未提取到文本（可能是扫描件，请先进行 OCR 处理）")
        return None

    filename = pdf_path.stem
    return f"# {filename}\n\n" + "\n".join(lines)


def convert_file(file_path, output_dir):
    """转换单个文件为 markdown 格式。"""
    suffix = file_path.suffix.lower()

    # .md 文件直接复制
    if suffix == ".md":
        dest = output_dir / file_path.name
        shutil.copy2(file_path, dest)
        print(f"  复制（已是 Markdown）: {file_path.name}")
        return True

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

    md_path = output_dir / (file_path.stem + ".md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md_content)

    print(f"  转换成功: {file_path.name} -> {md_path.name}")
    return True


def main():
    parser = argparse.ArgumentParser(
        description="将法条原文件 (txt/docx/pdf/md) 批量转换为 Markdown 格式"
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

    output_dir = Path(args.output).resolve() if args.output else input_dir / "md_output"
    output_dir.mkdir(parents=True, exist_ok=True)

    supported_extensions = {".txt", ".docx", ".pdf", ".md"}

    files = [
        f for f in input_dir.iterdir()
        if f.is_file() and f.suffix.lower() in supported_extensions
    ]

    if not files:
        print(f"未在 {input_dir} 中找到 txt/docx/pdf/md 文件")
        sys.exit(0)

    print(f"找到 {len(files)} 个文件，开始处理...\n")

    success_count = 0
    fail_count = 0

    for file_path in sorted(files):
        if convert_file(file_path, output_dir):
            success_count += 1
        else:
            fail_count += 1

    print(f"\n处理完成: 成功 {success_count} 个, 失败/跳过 {fail_count} 个")
    print(f"输出目录: {output_dir}")


if __name__ == "__main__":
    main()
