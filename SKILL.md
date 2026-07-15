---
name: lawsort
description: 法律问题调查与法条逐条核查工具。用于用户需要调查特定法律问题时，系统化地收集法条原文、逐条穷举核查法条适用性、生成包含牵强程度评估的分析报告。触发词：法律调查、法条核查、逐条分析法律、法律问题调查、法条适用性分析、lawsort。当用户提出法律问题需要系统化收集法条并逐条分析适用性时使用本技能。
agent_created: true
---

# Lawsort - 法律问题调查与法条核查工具

## 概述

Lawsort 是一个系统化的法律问题调查工具，通过五阶段工作流帮助用户从法律问题出发，收集相关法条原文，逐条穷举核查每一条款的适用性，最终生成包含牵强程度评估的 Word 分析报告。内置逐条穷举核查法（Exhaustive Enumeration Check），确保不遗漏任何可能相关的法条。

## 工作流程

严格按以下五个阶段顺序执行，每个阶段完成后与用户确认再进入下一阶段。

### 阶段一：理解法律问题

**目标：** 准确理解用户需要调查的法律问题。

1. 用户说明要调查的法律问题
2. AI 补充提问以明确以下要素（按需提问，不一次性全部问完）：
   - 法律问题的核心争议点是什么？
   - 涉及的主体（自然人/法人/组织）是谁？
   - 涉及的行为或事件是什么？
   - 适用的地域/法域（中国大陆/香港/澳门/台湾/其他国家）？
   - 事件发生的时间范围？
   - 是否已有初步的法律判断方向？
3. AI 总结对法律问题的理解，请用户确认或修正
4. 用户确认后进入阶段二

### 阶段二：建议法律渊源并收集文件

**目标：** 确定需要查找的法律法规，并收集法条原文件。

> **跳过条件：** 如果用户已准备好法条原文件并提供了文件夹路径，可直接跳过阶段二，进入阶段三。

1. AI 基于对法律问题的理解，给出建议查找的法律法规清单，包括：
   - 相关法律
   - 相关行政法规
   - 相关部门规章
   - 相关司法解释
   - 相关地方性法规（如适用）
2. AI 告知用户：将找到的法条原文件保存到一个文件夹中，支持以下格式：
   - `.txt` — 纯文本
   - `.docx` — Word 文档
   - `.pdf` — PDF 文件（注：**扫描件** pypdf 无法提取文字，需先用 `/paddleocr-ocr` skill 进行 OCR 处理后再传入）
   - `.md` — Markdown（直接使用，无需转换）
3. AI 询问用户文件夹路径
4. 用户收集文件后告知文件夹路径，进入阶段三

### 阶段三：法条原文件转换

**目标：** 将所有法条原文件统一转换为 Markdown 格式。

1. 用户提供法条原文件所在文件夹路径
2. 确认 Python 环境已安装必要依赖（python-docx, pypdf）。如未安装，先安装：
   ```bash
   pip install python-docx pypdf
   ```
3. 执行转换脚本，将 txt/docx/pdf 文件批量转为 md（已是 .md 的文件自动直通）：
   ```bash
   python scripts/convert_to_md.py <文件夹路径>
   ```
   转换后的 md 文件保存在输入文件夹下的 `md_output/` 子目录中。
4. 读取所有转换后的 md 文件内容，了解法条全貌
5. 确认所有文件已成功转换，进入阶段四

### 阶段四：逐条穷举核查

**目标：** 对每条法律条文逐一判断与待调查法律问题的相关性。

**加载核查方法：** 详细方法见 `references/exhaustive_check.md`，核心要点如下：

1. **采用过滤法而非扫描法**：从法规原文出发逐条过滤，而非从问题出发找法条
2. 对每个法规文件，按条款编号顺序逐条判断
3. 对每条标注以下结论之一：

| 牵强程度 | 含义 |
|----------|------|
| 高度相关 | 条款直接规制该行为或情形，与待调查的法律问题高度吻合，无需额外论证即可适用 |
| 较强关联 | 条款虽非直接规制，但有明确的法律适用路径或类推适用空间 |
| 一般关联 | 条款有一定参考价值，但需要较强的法律论证才能适用 |
| 较弱关联 | 条款仅在极特殊或扩张解释下才可能与待调查的法律问题产生关联，实际适用可能性较低 |
| 不相关 | 条款与待调查的法律问题无任何关联 |

4. 对每条相关条款，记录：
   - 条款编号
   - 法条原文
   - 牵强程度
   - 分析理由（为什么相关或不相关）

5. 质量控制：
   - 较短的法规（≤30条）：每条都要有显式结论，不得合并跳过
   - 较长的法规（>30条）：可按章节分组，但每个章节需明确说明整章跳过的理由
   - "较弱关联"级别的条款也必须列出并说明理由，不能丢弃

6. 核查完毕后，向用户汇报核查结果摘要，确认后进入阶段五

#### 并行处理模式（文件数 > 10 时自动启用）

当阶段三转换后的 md 文件数量超过 10 个时，自动切换为并行处理模式，使用 sub-agent 分组核查：

**步骤一：分组**
1. 统计 `md_output/` 目录下的 md 文件数量
2. 若文件数 ≤ 10，按正常流程由主 agent 直接核查（跳过并行模式）
3. 若文件数 > 10，按每 10 个文件一组进行分组（最后一组可能不足 10 个）
4. 向用户告知分组方案，例如：「共 25 个法规文件，将分为 3 组并行核查」

**步骤二：派发 sub-agent**
1. 为每组文件派发一个 sub-agent（使用 Agent 工具，在同一消息中并行启动多个 agent）
2. 每个 sub-agent 的任务指令模板：

   ```
   你是一个法律条文核查 sub-agent。请对以下法规文件执行逐条穷举核查。

   【法律问题概述】
   {legal_question}

   【核查范围】
   以下法规文件（已转换为 Markdown）：
   {file_list}

   【核查要求】
   1. 读取上述所有 md 文件
   2. 对每条条款，判断与法律问题的关联性
   3. 标注牵强程度：高度相关 / 较强关联 / 一般关联 / 较弱关联 / 不相关
   4. 每条记录：source（法规名）、article（条款号）、original_text（原文）、plausibility（牵强程度）、reason（理由）
   5. 较短法规（≤30条）每条都要有显式结论
   6. 较长法规（>30条）可按章节分组，但需说明跳过理由
   7. "较弱关联"也必须列出，不能丢弃

   【输出要求】
   使用 Python json.dump() 生成 JSON 文件，保存到 {output_path}：
   {
       "legal_question": "{legal_question}",
       "sources": [...],
       "analyses": [
           {
               "source": "《XX法》",
               "article": "第X条",
               "original_text": "法条原文...",
               "plausibility": "高度相关",
               "reason": "分析理由..."
           }
       ],
       "conclusion": "本组法规的核查结论"
   }
   注意：JSON 文本中不要使用 ASCII 双引号，法条原文中的引号用中文引号「」替代。
   ```

3. 多个 sub-agent 在同一条消息中并行启动，提高效率

**步骤三：合并结果**
1. 等待所有 sub-agent 完成
2. 收集每个 sub-agent 生成的 JSON 结果文件
3. 使用合并脚本将所有结果合并为一个完整的 JSON 文件：
   ```bash
   python scripts/merge_results.py group1.json group2.json group3.json --output merged_analysis.json
   ```
4. 合并脚本会自动去重法律渊源、合并分析条目、汇总等级分布

**步骤四：汇总核查**
1. 主 agent 读取合并后的 JSON 文件
2. 审查所有 sub-agent 的核查结果，检查：
   - 是否有遗漏的法规或条款
   - 牵强程度标注是否合理一致
   - 各组之间的标准是否统一
3. 如发现问题，补充修正
4. 向用户汇报核查结果摘要，确认后进入阶段五

### 阶段五：生成 Word 报告

**目标：** 生成包含法条原文和分析的格式化 Word 报告。

1. 准备 JSON 格式数据文件：
   - **单 agent 模式（≤10 文件）**：主 agent 直接整理核查结果为 JSON
   - **并行模式（>10 文件）**：使用 `merge_results.py` 合并所有 sub-agent 的 JSON 结果

   JSON 数据格式详见 `references/json_schema.md`，字段摘要：

   | 字段 | 说明 |
   |------|------|
   | `legal_question` | 法律问题概述 |
   | `sources` | 法律渊源名称列表 |
   | `analyses[].source` | 法规名称 |
   | `analyses[].article` | 条款编号 |
   | `analyses[].original_text` | 法条原文（引号用「」） |
   | `analyses[].plausibility` | 牵强程度（五级之一） |
   | `analyses[].reason` | 分析理由 |
   | `conclusion` | 综合结论 |

2. 执行报告生成脚本：
   ```bash
   # 完整报告（含不相关条款）
   python scripts/generate_report.py <分析数据JSON文件> --output <输出路径.docx>

   # 完整报告（含不相关条款，用于存档）
   python scripts/generate_report.py <分析数据JSON文件> --output <输出路径.docx> --all
   ```

   默认输出**精简报告**（仅含高度相关至较弱关联），加 `--all` 输出完整版。

3. 报告包含以下部分：
   - 标题页（含生成日期）
   - 一、法律问题概述
   - 二、涉及法律渊源
   - 三、逐条分析（按法规分组的表格：条款 | 牵强程度 | 法条原文 | 分析理由）
   - 四、牵强程度说明
   - 五、综合结论

4. 将生成的 Word 报告交付给用户

**JSON 数据生成注意事项：**
- 生成 JSON 数据时，推荐使用 Python 的 `json.dump()` 函数写入文件，确保引号自动转义
- 如手写 JSON，法条原文中的引号应使用中文书名号《》或中文引号「」，避免使用 ASCII 双引号 `"`
- 示例（推荐做法）：
  ```python
  import json
  data = {"legal_question": "...", "analyses": [...], "conclusion": "..."}
  with open("analysis_data.json", "w", encoding="utf-8") as f:
      json.dump(data, f, ensure_ascii=False, indent=4)
  ```

## 脚本说明

### scripts/convert_to_md.py

法条原文件批量转 Markdown 工具。

- **输入：** 包含 txt/docx/pdf/md 文件的文件夹路径
- **输出：** 转换后的 md 文件保存在输入文件夹下的 `md_output/` 子目录
- **特性：** .md 文件直通复制；DOCX 支持段落和表格提取；TXT 支持 UTF-8/GBK/GB2312/Big5 多编码
- **用法：**
  ```bash
  python scripts/convert_to_md.py <文件夹路径> [--output <输出目录>]
  ```
- **依赖：** python-docx, pypdf

### scripts/generate_report.py

Word 分析报告生成器。

- **输入：** JSON 格式的分析数据文件
- **输出：** 格式化的 .docx 报告（含页码、列宽优化表格）
- **用法：**
  ```bash
  python scripts/generate_report.py <数据JSON文件> [--output <输出docx路径>] [--exclude-unrelated]
  ```
- **选项：** `--exclude-unrelated` 排除不相关条款，生成精简报告
- **依赖：** python-docx

### scripts/merge_results.py

多 sub-agent 分析结果合并工具（并行模式下使用）。

- **输入：** 多个 sub-agent 生成的 JSON 分析结果文件（支持通配符）
- **输出：** 合并后的单个 JSON 文件
- **合并规则：** 法律渊源去重、分析条目合并、结论分节标注
- **用法：**
  ```bash
  python scripts/merge_results.py group1.json group2.json ... --output merged.json
  python scripts/merge_results.py results/*.json --output merged.json
  ```
- **依赖：** 无（仅使用标准库）

## 参考文件

### references/exhaustive_check.md

逐条穷举核查法的完整说明文档，包含核查参数、执行步骤、输出 JSON 格式和质量控制要求。在阶段四执行核查时加载此文件获取详细指导。

## 典型使用示例

**用户：** "帮我调查一下，公司未签劳动合同满一年，员工能主张什么权利？"

**执行流程：**
1. AI 补充提问：员工入职时间？是否有过书面 offer？公司是否有不签合同的合理理由？
2. 用户回答后，AI 确认理解
3. AI 建议查找：《劳动合同法》《劳动法》《劳动合同法实施条例》等
4. 用户收集法规文件保存到文件夹，告知路径
5. AI 执行 convert_to_md.py 转换文件
6. AI 逐条穷举核查，标注每条的相关性和牵强程度
7. AI 整理 JSON 数据，执行 generate_report.py 生成 Word 报告
8. 交付报告给用户
