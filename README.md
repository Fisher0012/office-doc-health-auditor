# Word 与 Excel 交付前排雷体检专家（v2.1.0 开源免费版）

> 拒绝纯提示词瞎看：内置零外部依赖 Python 原生 XML 确定性解析引擎 + 同款单文件离线拖拽 HTML 网页工作台，**100% 本地零外联**，科恩 + 云鼎安全双绿认证。

## 60 秒快速上手
```bash
# 单文件体检（输出人类可读红绿灯 Markdown 报告）
python3 audit_office_doc.py --file 客户报价单_终版.xlsx --markdown
python3 audit_office_doc.py --file 政企合作方案_终稿.docx --markdown

# 整文件夹批量交付前排雷
python3 audit_office_doc.py --dir ./交付文件夹 --markdown

# 结构化 JSON 输出（方便自动化工作流集成）
python3 audit_office_doc.py --file 客户报价单_终版.xlsx
```

## 同款单文件离线 HTML 工作台
在 GitHub Release `v2.1.0` 下载 `office-doc-health-auditor-v2.1.html`，断网双击浏览器即可拖入本地 `.xlsx` / `.docx` 实时体检，机密报价与标书绝不上传云端。

## 能力边界与许可
- **开源许可**：MIT License，永久免费开源。
- **合规声明**：本工具提供发前确定性结构体检参考，最终外发仍建议结合业务人工复核。
