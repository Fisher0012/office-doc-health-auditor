# office-doc-health-auditor (v2.0.0)

原生 Word (`.docx`) / Excel (`.xlsx`) / CSV 交付前排雷体检 Agent Skill（零第三方依赖）。

## 核心排雷能力
- **Word (`.docx`) 底层 XML 扫描**：拦截未清除修订记录（Track Changes `w:ins`/`w:del`）、忘删的内部批注（`comments.xml`）、未填占位符（`TBD`/`XXX`）、元/万元口径混用、手机号/身份证号隐私泄露。
- **Excel (`.xlsx`) 底层 XML 扫描**：全工作表拦截公式报错（`#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`）精确到单元格坐标、检测隐藏/深度隐藏底稿工作表（`hidden`/`veryHidden`）。
- **零安装开箱即用**：无需 LibreOffice、openpyxl 或 python-docx。

## 快速开始
```bash
python3 audit_office_doc.py --file proposal.docx
python3 audit_office_doc.py --file quotation.xlsx
```

## 开源协议
MIT License
