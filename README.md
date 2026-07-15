# Lawsort - 法律问题调查与法条核查工具

Lawsort 是一个 [WorkBuddy](https://www.codebuddy.cn/) 技能（Skill），用于系统化地调查法律问题。通过五阶段工作流，从法律问题出发，收集相关法条原文，逐条穷举核查法条适用性，最终生成包含牵强程度评估的 Word 分析报告。

## 功能特点

- **系统化工作流**：五阶段流程，从问题理解到报告生成，步步确认
- **逐条穷举核查**：内置 Exhaustive Enumeration Check 方法，确保不遗漏任何可能相关的法条
- **并行处理**：法规文件超过 10 个时，自动分组派发 sub-agent 并行核查，结果自动合并
- **多格式支持**：自动转换 txt / docx / pdf 法条原文件为 Markdown；.md 文件直通无需转换
- **DOCX 表格提取**：转换 Word 文档时同时提取段落和表格内容
- **牵强程度评估**：对每条法条标注五个等级的适用性评估
- **灵活报告模式**：支持完整报告（含不相关条款）和精简报告（仅含关联条款）
- **页码与列宽优化**：报告自动添加页脚页码，表格列宽按内容合理分配

## 牵强程度等级

| 等级 | 含义 |
|------|------|
| 高度相关 | 条款直接规制该行为或情形，与待调查的法律问题高度吻合，无需额外论证即可适用 |
| 较强关联 | 条款虽非直接规制，但有明确的法律适用路径或类推适用空间 |
| 一般关联 | 条款有一定参考价值，但需要较强的法律论证才能适用 |
| 较弱关联 | 条款仅在极特殊或扩张解释下才可能与待调查的法律问题产生关联，实际适用可能性较低 |
| 不相关 | 条款与待调查的法律问题无任何关联 |

## 目录结构

```
lawsort/
├── SKILL.md                      # 技能主文件（五阶段工作流）
├── scripts/
│   ├── convert_to_md.py          # 法条原文件转 Markdown 工具
│   ├── generate_report.py        # Word 分析报告生成器
│   └── merge_results.py          # 多 sub-agent 结果合并工具
├── references/
│   ├── exhaustive_check.md       # 逐条穷举核查法说明
│   └── json_schema.md            # JSON 数据格式规范（供 sub-agent 和脚本共用）
├── examples/
│   ├── sample_analysis.json      # 示例分析数据（可直接传入 generate_report.py 测试）
│   └── sample_law.md             # 示例法条 Markdown 文件
├── requirements.txt              # Python 依赖
├── .gitignore
├── LICENSE
└── README.md
```

## 安装

### 方式一：通过 WorkBuddy 安装

将本技能文件夹放到以下路径之一：

- **用户级**（所有项目可用）：`~/.workbuddy/skills/lawsort/`
- **项目级**（仅当前项目可用）：`<项目目录>/.workbuddy/skills/lawsort/`

### 方式二：从源码安装

```bash
git clone https://github.com/BryceZheng/lawsort.git
cp -r lawsort ~/.workbuddy/skills/
```

### 安装 Python 依赖

```bash
pip install -r requirements.txt
```

## 使用方法

在 WorkBuddy 对话中直接描述法律问题即可触发本技能，例如：

> "帮我调查一下，公司未签劳动合同满一年，员工能主张什么权利？"

AI 将按照五阶段流程引导完成调查：

1. **理解法律问题** — AI 补充提问，确认理解
2. **建议法律渊源** — AI 建议查找哪些法规，用户收集法条原文件（如已有文件可跳过此步）
3. **法条文件转换** — AI 将 txt/docx/pdf 转为 Markdown
4. **逐条穷举核查** — 逐条判断相关性，标注牵强程度（>10 文件时自动并行处理）
5. **生成 Word 报告** — 生成包含法条原文和分析的报告

### 单独使用脚本

法条原文件转换：

```bash
python scripts/convert_to_md.py /path/to/legal_docs
```

生成分析报告（精简版，默认，仅含关联条款）：

```bash
python scripts/generate_report.py analysis_data.json --output report.docx
```

生成分析报告（完整版，含不相关条款，用于存档）：

```bash
python scripts/generate_report.py analysis_data.json --output report.docx --all
```

合并多个 sub-agent 的结果：

```bash
python scripts/merge_results.py group1.json group2.json group3.json --output merged.json
```

## JSON 数据格式

`generate_report.py` 接受的 JSON 数据格式（完整规范见 `references/json_schema.md`，示例见 `examples/sample_analysis.json`）：

```json
{
    "legal_question": "法律问题概述文本",
    "sources": ["《劳动合同法》", "《劳动法》"],
    "analyses": [
        {
            "source": "《劳动合同法》",
            "article": "第82条",
            "original_text": "用人单位自用工之日起超过一个月不满一年未与劳动者订立书面劳动合同的，应当向劳动者每月支付二倍的工资。",
            "plausibility": "高度相关",
            "reason": "该条款直接规制未签劳动合同的情形..."
        }
    ],
    "conclusion": "综合结论文本"
}
```

## 技术要求

- Python 3.8+
- python-docx（Word 文档读写）
- pypdf（PDF 文本提取，不支持扫描件）
- 跨平台支持：Windows / macOS / Linux
- txt 文件自动识别 UTF-8 / GBK / GB2312 / Big5 编码
- Word 报告自动适配系统字体（Windows: Microsoft YaHei / macOS: PingFang SC / Linux: WenQuanYi）

## 许可证

MIT License

## 贡献

欢迎提交 Issue 和 Pull Request。
