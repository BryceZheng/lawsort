# Lawsort JSON 数据格式规范

本文件定义 Lawsort 各脚本之间传递数据的 JSON 格式。
所有 sub-agent、主 agent 均应遵循此格式输出分析结果。

## 顶层结构

```json
{
    "legal_question": "法律问题概述文本",
    "sources": ["《XX法》", "《YY条例》"],
    "analyses": [ ... ],
    "conclusion": "综合结论文本"
}
```

| 字段 | 类型 | 说明 |
|------|------|------|
| `legal_question` | string | 本次调查的法律问题描述，取第一个文件或 sub-agent 的值 |
| `sources` | string[] | 涉及的法律渊源名称列表，合并时自动去重 |
| `analyses` | object[] | 逐条分析结果，见下节 |
| `conclusion` | string | 综合结论，多 sub-agent 合并时分节拼接 |

## analyses 条目格式

```json
{
    "source": "《XX法》",
    "article": "第X条",
    "original_text": "法条原文内容...",
    "plausibility": "高度相关",
    "reason": "分析理由..."
}
```

| 字段 | 类型 | 说明 |
|------|------|------|
| `source` | string | 法规名称，如《中华人民共和国劳动合同法》 |
| `article` | string | 条款编号，如"第82条"或"第14条第3款" |
| `original_text` | string | 法条完整原文，**引号使用中文引号「」，避免 ASCII 双引号 `"` 导致 JSON 解析错误** |
| `plausibility` | string | 牵强程度，固定取值见下表 |
| `reason` | string | 分析理由，说明为何相关或不相关 |

## plausibility 取值

| 取值 | 含义 |
|------|------|
| `高度相关` | 条款直接规制该行为或情形，与待调查的法律问题高度吻合，无需额外论证即可适用 |
| `较强关联` | 条款虽非直接规制，但有明确的法律适用路径或类推适用空间 |
| `一般关联` | 条款有一定参考价值，但需要较强的法律论证才能适用 |
| `较弱关联` | 条款仅在极特殊或扩张解释下才可能与待调查的法律问题产生关联，实际适用可能性较低 |
| `不相关` | 条款与待调查的法律问题无任何关联 |

## 生成方式（推荐）

用 Python `json.dump()` 写入文件，确保特殊字符自动转义：

```python
import json

data = {
    "legal_question": "...",
    "sources": ["《XX法》"],
    "analyses": [
        {
            "source": "《XX法》",
            "article": "第X条",
            "original_text": "法条原文「引号用中文」...",
            "plausibility": "高度相关",
            "reason": "理由..."
        }
    ],
    "conclusion": "综合结论..."
}

with open("analysis_data.json", "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=4)
```

## 完整示例

参见 `examples/sample_analysis.json`。
