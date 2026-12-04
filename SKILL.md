---
name: office-doc-health-auditor
description: 原生 Word(.docx) / Excel(.xlsx) / CSV 交付前排雷体检专家（零外部依赖）。直接解析真实二进制 .docx 与 .xlsx 文件，精准拦截外发社死事故：Word 未清除修订记录（Track Changes）与内部批注（Comments）、Excel 公式报错（#REF!/#DIV/0!/#VALUE!/#N/A）与隐藏底稿表、未填占位符（TBD/XXX）、金额口径混用与手机号/身份证泄露。触发词：文档体检、Word检查、Excel查错、交付前检查、表格核对、防外发社死。
version: 2.0.0
---
# 原生 Word / Excel / CSV 交付前排雷体检专家（v2.0.0）

## 为什么比纯文本/通用办公助手更强？
- 零第三方库依赖（纯 Python 标准库直接解析 `.docx` / `.xlsx` XML 底层），**无需安装 LibreOffice 或 openpyxl** 也能直接抓出肉眼和普通大模型根本看不见的隐藏雷区：
  - **Word (`.docx`)**：未接受的修订记录（`w:ins`/`w:del`）、忘删的内部批注（`comments.xml`）、未填 `[TBD]`/`XXX`、元与万元混用、隐私手机号/身份证号。
  - **Excel (`.xlsx`)**：全工作表公式报错（`#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`）、隐藏底稿工作表（`hidden`/`veryHidden`）、占位符与隐私泄露。

## 核心工作流
1. 运行本地零依赖体检：`python3 audit_office_doc.py --file <报价单.xlsx 或 合同方案.docx>`。
2. 输出《交付前红绿灯体检单》：高危项标记为 `BLOCK_BEFORE_SEND` 并精确到工作表单元格（如 `sheet1!B2`）或文档底稿节点。

## 企业级批量定制入口
- 如需**批量扫描整个投标/汇报文件夹、接入企业专属公文规范或定制保密脱敏规则**，欢迎通过项目主页反馈您的办公场景。
