<p align="center">
  <img src="./icon.png" width="96" height="96" alt="Word与Excel交付前排雷体检专家" />
</p>

# Word 与 Excel 交付前排雷体检专家（`office-doc-health-auditor` v2.0.2）

> 发给老板或甲方的 Word / Excel 怕忘删内部批注、露隐藏底稿或公式报错？丢进来 10 秒自动扫描全表，精准定位 `#REF!` / `#DIV/0!`、未清修订、占位符与隐私手机号，零社死交付。

## 为什么值得装？

- **直接拆包原生 `.docx` / `.xlsx` 底层 XML**：无需安装 Office / LibreOffice / 第三方 Python 库，100% 离线零外联，机密报价单与方案不外泄。
- **精准抓出普通 AI 看不见的 6 类社死雷区**：
  1. Word 未接受的修订记录（`w:ins` / `w:del`）
  2. Word 忘删的内部批注（`comments.xml`）
  3. Excel 全工作簿公式报错（`#REF!` / `#DIV/0!` / `#VALUE!` / `#NAME?` / `#N/A`），精确到 `Sheet!单元格`
  4. Excel 隐藏底稿工作表（`hidden` / `veryHidden`）
  5. 未填完的占位符（`TBD` / `XXX`）与“元/万元”金额口径混用
  6. 敏感手机号、身份证号泄露

## 快速使用

```bash
python3 audit_office_doc.py --file 报价单_终版.xlsx
python3 audit_office_doc.py --file 项目方案_终版.docx
```

在 WorkBuddy / Claude Code / OpenClaw 中安装本 Skill 后，直接拖入文件并说：**「帮我做交付前排雷体检」** 即可。

## 安全认证
- 100% 纯本地 Python 标准库，零外部联网，通过腾讯 SkillHub 科恩（Keen）+ 云鼎（Sanbu）双绿安全校验。
