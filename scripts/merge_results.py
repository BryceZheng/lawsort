#!/usr/bin/env python3
"""
Lawsort - 多 Sub-Agent 分析结果合并工具

将多个 sub-agent 产生的 JSON 分析结果文件合并为一个完整的 JSON 文件，
供 generate_report.py 生成最终的 Word 报告。

用法:
    python merge_results.py <JSON文件1> <JSON文件2> ... [--output <合并后JSON路径>]

示例:
    python merge_results.py group1.json group2.json group3.json --output merged.json
    python merge_results.py results/*.json --output merged.json

合并规则:
    - legal_question: 取第一个文件的值
    - sources: 合并所有文件的来源（去重）
    - analyses: 合并所有文件的分析条目
    - conclusion: 合并所有文件的结论文本
"""

import sys
import json
import argparse
import glob
from pathlib import Path


def merge_results(data_list):
    """合并多个分析数据字典。"""
    if not data_list:
        return {}

    merged = {
        "legal_question": data_list[0].get("legal_question", ""),
        "sources": [],
        "analyses": [],
        "conclusion": "",
    }

    # 合并 sources（去重）
    seen_sources = set()
    for data in data_list:
        for source in data.get("sources", []):
            if source not in seen_sources:
                seen_sources.add(source)
                merged["sources"].append(source)

    # 合并 analyses
    for data in data_list:
        analyses = data.get("analyses", [])
        merged["analyses"].extend(analyses)

    # 合并 conclusion
    conclusions = []
    for i, data in enumerate(data_list):
        conclusion = data.get("conclusion", "").strip()
        if conclusion:
            # 如果有多个结论，添加分节标记
            if len(data_list) > 1:
                group_label = f"\n\n--- 第{i+1}组分析结论 ---\n"
                conclusions.append(group_label + conclusion)
            else:
                conclusions.append(conclusion)

    if conclusions:
        merged["conclusion"] = "\n".join(conclusions)

    # 统计
    total_articles = len(merged["analyses"])
    level_counts = {}
    for item in merged["analyses"]:
        level = item.get("plausibility", "未知")
        level_counts[level] = level_counts.get(level, 0) + 1

    return merged, total_articles, level_counts


def expand_file_args(file_args):
    """展开通配符参数，返回实际文件路径列表。"""
    files = []
    for arg in file_args:
        # 处理通配符
        matched = sorted(glob.glob(arg))
        if matched:
            files.extend(matched)
        elif Path(arg).exists():
            files.append(arg)
        else:
            print(f"警告: 文件不存在: {arg}")
    return files


def main():
    parser = argparse.ArgumentParser(
        description="合并多个 sub-agent 的 JSON 分析结果"
    )
    parser.add_argument(
        "files",
        nargs="+",
        help="JSON 分析结果文件路径（支持通配符，如 results/*.json）",
    )
    parser.add_argument(
        "--output",
        "-o",
        default="merged_analysis.json",
        help="合并后的 JSON 文件路径 (默认: merged_analysis.json)",
    )
    args = parser.parse_args()

    # 展开通配符
    file_paths = expand_file_args(args.files)

    if not file_paths:
        print("错误: 未找到任何 JSON 文件")
        sys.exit(1)

    print(f"找到 {len(file_paths)} 个 JSON 结果文件，开始合并...\n")

    # 读取所有 JSON 文件
    data_list = []
    for fp in file_paths:
        path = Path(fp).resolve()
        if not path.exists():
            print(f"  跳过（文件不存在）: {path}")
            continue

        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            data_list.append(data)
            print(f"  已加载: {path.name} ({len(data.get('analyses', []))} 条分析)")
        except json.JSONDecodeError as e:
            print(f"  错误（JSON 解析失败）: {path.name}: {e}")
        except Exception as e:
            print(f"  错误: {path.name}: {e}")

    if not data_list:
        print("\n错误: 没有有效的 JSON 文件可合并")
        sys.exit(1)

    # 合并
    merged, total_articles, level_counts = merge_results(data_list)

    # 写入合并后的文件
    output_path = Path(args.output).resolve()
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(merged, f, ensure_ascii=False, indent=4)

    print(f"\n合并完成!")
    print(f"  合并文件数: {len(data_list)}")
    print(f"  法律渊源数: {len(merged['sources'])}")
    print(f"  分析条目数: {total_articles}")
    print(f"  等级分布:")
    for level in ["高度相关", "较强关联", "一般关联", "较弱关联", "不相关"]:
        count = level_counts.get(level, 0)
        if count > 0:
            print(f"    {level}: {count} 条")
    print(f"  输出文件: {output_path}")


if __name__ == "__main__":
    main()
