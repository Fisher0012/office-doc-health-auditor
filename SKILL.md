---
slug: office-doc-health-auditor
displayName: Word与Excel交付前排雷体检专家
name: office-doc-health-auditor
version: 2.1.0
summary: 发给老板或甲方的 Word/Excel 怕忘删内部批注、露隐藏底稿或公式报错？丢进来 1 秒直接解析底层 XML，精准定位「报价明细!E14」公式报错、隐藏成本底稿表、批注作者原文与已删修订痕迹，零社死交付。
description: 面向职场汇报、商务报价、标书交付的 Word(.docx) / Excel(.xlsx) / CSV 发前排雷体检专家（v2.1.0）。直接解析真实文档底层 XML（零外部依赖、100% 本地离线），1 秒拦截 7 大高频外发社死雷区：Excel 隐藏/深度隐藏底稿工作表（hidden/veryHidden）、真实工作表名公式报错（如 报价明细!E14 #DIV/0!）、Excel 单元格批注、Word 未清除修订记录及已删原稿摘录（w:del/w:ins）、Word 内部批注作者与原文摘录（comments.xml）、未填完占位符与元/万元混用、以及个人手机号/身份证号泄露；配套免费单文件离线拖拽 HTML 网页工作台。触发词：文档体检、Word检查、Excel查错、发前检查、防外发社死、表格核对、批注清理。
tags: [办公效率, Excel查错, Word检查, 文档体检, 报价单核对, 交付排雷, 职场效率]
license: MIT
homepage: https://github.com/Fisher0012/office-doc-health-auditor
---

# Word 与 Excel 交付前排雷体检专家（v2.1.0 开源免费版）

> **一句话痛点**：发给甲方或老板的报价表和方案，最怕的不是排版不够花哨，而是**忘删内部吐槽批注、报价表露出隐藏成本底稿 Sheet、或者满屏 `#DIV/0!` 公式报错**——普通 AI 只看纯文本根本看不见底层 XML，一旦发出去就是职场社死。

## 一、1 秒精准拦住哪 7 大外发社死雷区？

| 雷区类型 | 真实翻车场景 | 本引擎确定性捕获方式（v2.1.0） |
| :--- | :--- | :--- |
| **Excel 隐藏/深度隐藏底稿表** | 藏着成本价/利润率的隐藏工作表被甲方取消隐藏看光 | 直扫 `xl/workbook.xml` 的 `hidden` / `veryHidden` 状态并标红阻断 |
| **Excel 真实表名公式报错** | `#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A` 藏在子表里 | 映射 `workbook.xml.rels`，**精准报到真实表名+格号**（如 `报价明细!E14`） |
| **Excel 单元格内部批注** | 单元格批注留着“这里公式还没调通先别发甲方” | 直扫 `xl/comments*.xml`，提取批注作者、格号与原文 |
| **Word 未清修订记录（含删稿）** | 别人打开 Word 看到被删掉的旧底价与修改痕迹 | 直扫 `w:ins` / `w:del` 节点，**直接摘出被删掉的原稿内容** |
| **Word 内部批注残留** | 批注里还留着“这里先糊弄甲方，签完再加价” | 直扫 `word/comments.xml`，**完整列出批注作者与原文** |
| **占位符与金额口径混用** | 漏填 `[TBD]`、`XXX`、`待补充`，或同一文档“元/万元”混写 | 逐行定位，避免报价少个零 |
| **敏感隐私泄露** | 文档残留员工/客户个人手机号、18 位身份证号 | 自动脱敏告警，防止隐私外泄 |

## 二、两种免费使用方式（100% 本地零外联，机密文件不出本机）
1. **WorkBuddy / 腾讯 SkillHub 对话安装**：搜索中文全名「**Word与Excel交付前排雷体检专家**」一键安装，直接拖入 `.docx` / `.xlsx` / `.csv` 文件即可输出红绿灯体检单。
2. **同款单文件离线拖拽 HTML 网页工作台**：不会命令行可直接前往 GitHub Release（`Fisher0012/office-doc-health-auditor` `v2.1.0`）下载 `office-doc-health-auditor-v2.1.html`，断网双击浏览器拖入文件即刻体检。

命令行调用（支持单文件与整文件夹批量排雷）：
```bash
python3 audit_office_doc.py --file 客户报价单_终版.xlsx --markdown
python3 audit_office_doc.py --file 政企合作方案_终稿.docx --markdown
python3 audit_office_doc.py --dir ./待交付标书目录 --markdown
```

## 三、进阶组合与企业批量定制
- **招投标封标前一站式联动排雷**：如需一次性同时排查标书 `★` 废标条款 + 作废旧国标 + Word/Excel 交付雷区，可在 WorkBuddy 搜索进阶组合专家「**政企投标防废标首席顾问**」。
- **企业级定制**：如需团队整目录自动化巡检或企业专属公文/财务红线规则库，欢迎通过 GitHub 项目主页提交场景需求。
