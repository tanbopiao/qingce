# 青册 qingce

> 青册入档，格格可溯。XLSX 引用级解析 MCP：每个元素都能溯源到精确的表内坐标，附稳定的内容哈希。

复刻自 [knowledgestack/excel-parser](https://github.com/knowledgestack/excel-parser)（MIT）的核心支柱：把工作簿解析成结构化、可审计的表示，服务于 RAG 与审计场景——每个元素可回溯到精确单元格坐标（如 A1）＋稳定的工作簿内容哈希；相同输入字节产出逐字节一致的输出。

上游用 openpyxl＋pydantic＋lxml＋rust 核做全量工作流（分段、图表、公式树、LLM 产物）；本工程改走纯标准库路线：zipfile＋xml.etree 直拆 OOXML，零依赖、零外联、单文件。

## 三步上手

```bash
python qingce.py serve             # stdio MCP 服务
python qingce.py parse 表册.xlsx   # 全簿解析成引用级 JSON
python qingce.py demo              # 内置样例演示建册→拆册→溯源
```

## MCP 工具（4 件）

| 工具 | 作用 |
| --- | --- |
| `qingce_parse` | 全簿解析成引用级 JSON：每格含 A1 坐标、类型与值，公式与合并区另列，附 sha256 哈希 |
| `qingce_sheets` | 列出全部工作表的名称、维度、格数与合并区 |
| `qingce_range` | 切出指定工作表的单元格范围（A1:C10），返回 {引用: 值} |
| `qingce_formulas` | 列出全部公式单元格及其坐标，按工作表分组 |

## 输出形态（引用级 JSON）

```json
{
  "workbook_hash": "sha256:…",
  "sheets": [{
    "name": "账目", "dimension": "A1:C3", "merges": ["A1:B1"],
    "cells": {
      "C2": {"ref": "C2", "row": 2, "col": 3, "type": "n",
             "value": 320, "formula": "B2*0.1"}
    }
  }]
}
```

## 上游取舍

| 上游 | 本工程 |
| --- | --- |
| openpyxl + lxml + pydantic 全栈 | zipfile + xml.etree 直拆 OOXML |
| rust 核心（excel_core）加速 | 纯 Python，单文件 |
| 分段、图表、样式、LLM 产物全管线 | 聚焦引用级单元格溯源：值/公式/合并/维度/哈希 |
| xxhash 工作簿指纹 | sha256 内容哈希（标准库） |

## 边界

- 仅支持 `.xlsx`（OOXML）；不支持旧版二进制 `.xls`、密码保护与宏执行。
- 单元格样式与数字格式不解析：日期以底层序列数值呈现（Excel 日期序列），不做样式换算。
- 哈希是整文件字节哈希：任何字节变动（含无关元数据）都会改变哈希，适合内容寻址与变更检测。
- 零外联：全部解析在本地完成，不访问网络。

## License

MIT

---

mcp-name: io.github.tanbopiao/qingce
