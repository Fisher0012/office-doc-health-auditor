#!/usr/bin/env python3
"""
Office Doc Health Auditor v2.1.0 — Native .docx / .xlsx / .csv / .md Pre-Delivery Auditor
Zero external dependencies (Python stdlib zipfile + xml.etree.ElementTree).
Detects real production disasters before sending to clients/bosses:
  - .xlsx: Real Excel Sheet-name cell coordinates (e.g. 报价明细!E14) for formula errors
           (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!), hidden/veryHidden sheets,
           Excel cell comments/notes, placeholders, mixed 元/万元 units, leaked PII
  - .docx: Unaccepted Track Changes (w:ins / w:del with exact deleted/inserted snippets),
           leftover Word comments (comments.xml with author + exact quote),
           unfilled placeholders ([TBD], XXX, 待补充), mixed 元/万元 units, leaked PII
  - .csv/.txt/.md: Column count mismatches, placeholders, mixed currency units, leaked PII
  - --dir <folder>: Batch audit an entire delivery folder in one offline command
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

VERSION = "2.1.0"
PLACEHOLDER_PATS = [r"\[TBD\]", r"\[待补充\]", r"\[填写.*?\]", r"XXX+", r"\bTODO\b", r"\bFIXME\b", r"待定"]
EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
PII_PATS = {"cn_phone": r"(?<!\d)1[3-9]\d{9}(?!\d)", "cn_id18": r"(?<!\d)\d{17}[\dXx](?!\d)"}


def _attr_by_local(elem: ET.Element, local_name: str, default: str = "") -> str:
    for k, v in elem.attrib.items():
        if k == local_name or k.endswith(f"}}{local_name}"):
            return v
    return default


def _truncate(text: str, limit: int = 42) -> str:
    clean = re.sub(r"\s+", " ", text).strip()
    return clean if len(clean) <= limit else clean[:limit] + "…"


def scan_text_issues(text: str, location_prefix: str = "") -> list[dict]:
    issues: list[dict] = []
    for idx, line in enumerate(text.splitlines(), 1):
        loc = f"{location_prefix}L{idx}" if location_prefix else f"L{idx}"
        for pat in PLACEHOLDER_PATS:
            for m in re.finditer(pat, line, re.IGNORECASE):
                issues.append(
                    {
                        "location": loc,
                        "type": "placeholder",
                        "severity": "HIGH",
                        "match": f"未填完占位符：{m.group(0)}",
                        "fix": "替换为正式业务内容或删除占位标记",
                    }
                )
        for pname, pat in PII_PATS.items():
            for m in re.finditer(pat, line):
                masked = m.group(0)[:3] + "****" + m.group(0)[-2:]
                label = "个人手机号" if pname == "cn_phone" else "18位身份证号"
                issues.append(
                    {
                        "location": loc,
                        "type": f"pii_{pname}",
                        "severity": "MEDIUM",
                        "match": f"疑似泄露{label}（{masked}）",
                        "fix": "外发前确认是否需脱敏或替换为对外座机/统一客服号",
                    }
                )
    if re.search(r"\d+(?:\.\d+)?\s*元(?![/／])", text) and re.search(r"\d+(?:\.\d+)?\s*万元", text):
        issues.append(
            {
                "location": location_prefix.rstrip(":") or "全文",
                "type": "unit_mix",
                "severity": "LOW",
                "match": "混用「元」与「万元」，易导致报价少零/多零",
                "fix": "全文统一为单一金额单位（推荐统一为「元」或表头注明「单位：万元」）",
            }
        )
    return issues


def audit_docx(path: Path) -> dict:
    issues: list[dict] = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError(f"Invalid .docx (missing word/document.xml): {path}")
        doc_xml = ET.fromstring(zf.read("word/document.xml"))

        # 1. Unaccepted Track Changes (w:ins / w:del) with real snippets
        ins_items: list[str] = []
        del_items: list[str] = []
        for elem in doc_xml.iter():
            if elem.tag.endswith("}ins"):
                txt = _truncate("".join(elem.itertext()), 36)
                author = _attr_by_local(elem, "author")
                ins_items.append(f"{author + ':' if author else ''}「{txt}」" if txt else "新增痕迹")
            elif elem.tag.endswith("}del"):
                txt = _truncate("".join(elem.itertext()), 36)
                author = _attr_by_local(elem, "author")
                del_items.append(f"{author + ':' if author else ''}「{txt}」" if txt else "删除痕迹")

        if ins_items or del_items:
            preview_parts: list[str] = []
            if del_items:
                preview_parts.append(f"含已删原稿 {del_items[0]}")
            if ins_items:
                preview_parts.append(f"含新增痕迹 {ins_items[0]}")
            preview = f"（{'；'.join(preview_parts)}）" if preview_parts else ""
            issues.append(
                {
                    "location": "word/document.xml",
                    "type": "unaccepted_track_changes",
                    "severity": "HIGH",
                    "match": f"存在未清除修订记录（新增 {len(ins_items)} 处，删除 {len(del_items)} 处）{preview}",
                    "fix": "在 Word 审阅栏点击「接受所有修订并停止修订」后再导出终版",
                }
            )

        # 2. Leftover Word comments (comments.xml) with exact author & quote
        if "word/comments.xml" in names:
            c_xml = ET.fromstring(zf.read("word/comments.xml"))
            comments_found: list[tuple[str, str]] = []
            for elem in c_xml.iter():
                if elem.tag.endswith("}comment"):
                    author = _attr_by_local(elem, "author") or "内部批注"
                    quote = _truncate("".join(elem.itertext()), 40)
                    comments_found.append((author, quote))
            for idx, (author, quote) in enumerate(comments_found, 1):
                issues.append(
                    {
                        "location": f"批注#{idx}({author})",
                        "type": "leftover_comments",
                        "severity": "HIGH",
                        "match": f"残留内部批注｜{author}：「{quote}」",
                        "fix": "在 Word 审阅栏点击「删除文档中的所有批注」",
                    }
                )

        # Extract visible body text (excluding deleted text already caught above)
        paragraphs = ["".join(p.itertext()) for p in doc_xml.iter() if p.tag.endswith("}p")]
        full_text = "\n".join(paragraphs)
        issues.extend(scan_text_issues(full_text, "正文:"))

    return _finalize("docx", len(full_text), issues, file_name=path.name)


def _resolve_xlsx_sheet_map(zf: zipfile.ZipFile, names: set[str]) -> tuple[dict[str, str], list[tuple[str, str]]]:
    """Maps worksheet XML paths (e.g. xl/worksheets/sheet1.xml) to real tab names & finds hidden sheets."""
    rel_map: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in names:
        rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_xml.iter():
            if rel.tag.endswith("}Relationship"):
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if target and not target.startswith("xl/"):
                    target = f"xl/{target}"
                if rid and target:
                    rel_map[rid] = target

    path_to_title: dict[str, str] = {}
    hidden_sheets: list[tuple[str, str]] = []
    if "xl/workbook.xml" in names:
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        sheet_seq = 0
        for sh in wb_xml.iter():
            if not sh.tag.endswith("}sheet"):
                continue
            sheet_seq += 1
            title = sh.attrib.get("name") or f"Sheet{sheet_seq}"
            state = sh.attrib.get("state", "visible")
            rid = _attr_by_local(sh, "id")
            target = rel_map.get(rid) or f"xl/worksheets/sheet{sheet_seq}.xml"
            path_to_title[target] = title
            if state in ("hidden", "veryHidden"):
                hidden_sheets.append((title, state))
    return path_to_title, hidden_sheets


def audit_xlsx(path: Path) -> dict:
    issues: list[dict] = []
    total_chars = 0
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_xml = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_xml:
                if si.tag.endswith("}si"):
                    shared.append("".join(si.itertext()))

        path_to_title, hidden_sheets = _resolve_xlsx_sheet_map(zf, names)

        # 1. Hidden / veryHidden sheets (HIGH severity — top client leak vector!)
        for title, state in hidden_sheets:
            state_cn = "深度隐藏(veryHidden)" if state == "veryHidden" else "隐藏工作表(hidden)"
            issues.append(
                {
                    "location": f"工作表:{title}",
                    "type": "hidden_sheet",
                    "severity": "HIGH",
                    "match": f"发现{state_cn}「{title}」，外部接收人可直接取消隐藏看到内部底稿/成本价",
                    "fix": f"另存为外发副本并彻底删除工作表「{title}」",
                }
            )

        # 2. Excel cell comments / notes (xl/comments*.xml)
        for cname in sorted(n for n in names if re.match(r"xl/comments\d*\.xml$", n)):
            c_xml = ET.fromstring(zf.read(cname))
            authors = ["".join(a.itertext()).strip() for a in c_xml.iter() if a.tag.endswith("}author")]
            for cm in c_xml.iter():
                if cm.tag.endswith("}comment"):
                    ref = cm.attrib.get("ref", "?")
                    a_idx = cm.attrib.get("authorId", "")
                    author = authors[int(a_idx)] if a_idx.isdigit() and int(a_idx) < len(authors) else "单元格批注"
                    txt = _truncate("".join(cm.itertext()), 40)
                    issues.append(
                        {
                            "location": f"批注!{ref}",
                            "type": "leftover_comments",
                            "severity": "HIGH",
                            "match": f"Excel 单元格残留内部批注（{author}）：「{txt}」",
                            "fix": f"删除单元格 {ref} 的批注后再外发",
                        }
                    )

        # 3. Scan every worksheet for formula errors & text leaks using REAL tab names
        for name in sorted(names):
            if not re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                continue
            sheet_title = path_to_title.get(name, Path(name).stem)
            sh_xml = ET.fromstring(zf.read(name))
            sheet_texts: list[str] = []
            for c in sh_xml.iter():
                if not c.tag.endswith("}c"):
                    continue
                ref = c.attrib.get("r", "?")
                ctype = c.attrib.get("t", "")
                val = ""
                if ctype == "inlineStr":
                    val = "".join(c.itertext())
                else:
                    v_el = next((ch for ch in c if ch.tag.endswith("}v")), None)
                    val = v_el.text if v_el is not None and v_el.text else ""
                if ctype == "e" or val in EXCEL_ERRORS:
                    issues.append(
                        {
                            "location": f"{sheet_title}!{ref}",
                            "type": "excel_formula_error",
                            "severity": "HIGH",
                            "match": f"公式报错 {val}（位于 {sheet_title}!{ref}）",
                            "fix": f"修复 {sheet_title}!{ref} 公式引用或加 IFERROR 容错并核对金额",
                        }
                    )
                elif ctype == "s" and val.isdigit() and int(val) < len(shared):
                    sheet_texts.append(shared[int(val)])
                elif val:
                    sheet_texts.append(val)
            joined = "\n".join(sheet_texts)
            total_chars += len(joined)
            issues.extend(scan_text_issues(joined, f"{sheet_title}:"))

    return _finalize("xlsx", total_chars, issues, file_name=path.name)


def audit_plain(text: str, is_csv: bool = False, file_name: str = "inline_text") -> dict:
    issues = scan_text_issues(text)
    if is_csv and text.strip():
        rows = list(csv.reader(io.StringIO(text)))
        if rows:
            hlen = len(rows[0])
            bad = [i + 1 for i, r in enumerate(rows[1:], 1) if len(r) != hlen]
            if bad:
                issues.append(
                    {
                        "location": f"L{bad[0]}",
                        "type": "csv_column_mismatch",
                        "severity": "HIGH",
                        "match": f"{len(bad)} 行列数与表头({hlen})不一致",
                        "fix": "检查是否含未转义英文逗号或错位换行",
                    }
                )
    return _finalize("csv" if is_csv else "text", len(text), issues, file_name=file_name)


def _finalize(file_type: str, char_count: int, issues: list[dict], file_name: str = "") -> dict:
    high = sum(1 for i in issues if i["severity"] == "HIGH")
    med = sum(1 for i in issues if i["severity"] == "MEDIUM")
    low = sum(1 for i in issues if i["severity"] == "LOW")
    return {
        "engine_version": VERSION,
        "file_name": file_name,
        "file_type": file_type,
        "char_count": char_count,
        "issue_count": len(issues),
        "high_severity_count": high,
        "medium_severity_count": med,
        "low_severity_count": low,
        "status": "PASS" if high == 0 else "BLOCK_BEFORE_SEND",
        "issues": issues[:60],
    }


def audit_path(path: Path, force_csv: bool = False) -> dict:
    ext = path.suffix.lower()
    if ext == ".docx":
        return audit_docx(path)
    if ext == ".xlsx":
        return audit_xlsx(path)
    return audit_plain(path.read_text(encoding="utf-8", errors="replace"), is_csv=(force_csv or ext == ".csv"), file_name=path.name)


def format_markdown(res: dict) -> str:
    badge = "🔴 BLOCK_BEFORE_SEND（禁止直接外发）" if res["status"] != "PASS" else "🟢 PASS（绿灯安全，可放心交付）"
    lines = [
        f"## Word/Excel 交付前排雷体检单（v{res.get('engine_version', VERSION)}）",
        f"- **文件**：`{res.get('file_name') or '粘贴文本'}`（`{res['file_type']}`）",
        f"- **综合裁定**：{badge}",
        f"- **风险汇总**：高危阻断 `{res['high_severity_count']}` 项 · 中危提醒 `{res.get('medium_severity_count', 0)}` 项 · 低危口径 `{res.get('low_severity_count', 0)}` 项",
    ]
    if not res["issues"]:
        lines.append("- **结论**：未检出未清修订、内部批注、隐藏底稿表、公式报错或占位符，可安心外发。")
    else:
        lines.append("\n### 命中雷区明细（精准定位）")
        for idx, it in enumerate(res["issues"], 1):
            sev = "🔴" if it["severity"] == "HIGH" else ("🟡" if it["severity"] == "MEDIUM" else "🔵")
            lines.append(f"{idx}. {sev} **`{it['location']}`** — {it['match']}")
            if it.get("fix"):
                lines.append(f"   - 修复动作：{it['fix']}")
    lines.append("\n> 提示：若需在政企投标封标前**一次性联动排查**标书 `★` 废标条款 + 作废旧国标 + Word/Excel 交付雷区，可在 WorkBuddy 搜索进阶组合专家「政企投标防废标首席顾问」。")
    return "\n".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description=f"Native .docx/.xlsx/.csv/.md pre-delivery auditor v{VERSION}.")
    ap.add_argument("--file", type=Path, help="Single .docx/.xlsx/.csv/.md/.txt file to audit")
    ap.add_argument("--dir", type=Path, help="Batch audit all .docx/.xlsx/.csv files in a folder")
    ap.add_argument("--text", type=str, help="Inline text to audit")
    ap.add_argument("--csv", action="store_true")
    ap.add_argument("--markdown", action="store_true", help="Output human-readable Markdown report instead of JSON")
    args = ap.parse_args()

    if args.dir:
        targets = sorted(
            p for p in args.dir.rglob("*")
            if p.is_file() and p.suffix.lower() in {".docx", ".xlsx", ".csv"} and not p.name.startswith("~$")
        )
        results = [audit_path(t) for t in targets]
        summary = {
            "engine_version": VERSION,
            "folder": str(args.dir),
            "files_scanned": len(results),
            "blocked_files": sum(1 for r in results if r["status"] != "PASS"),
            "results": results,
        }
        if args.markdown:
            print("\n\n---\n\n".join(format_markdown(r) for r in results) or "未找到可扫描的 .docx/.xlsx/.csv 文件。")
        else:
            print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0

    if args.file:
        res = audit_path(args.file, force_csv=args.csv)
    elif args.text:
        res = audit_plain(args.text, is_csv=args.csv)
    else:
        print("Provide --file, --dir, or --text", file=sys.stderr)
        return 1

    if args.markdown:
        print(format_markdown(res))
    else:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
