#!/usr/bin/env python3
"""
Office Doc Health Auditor v2.0.0 — Native .docx / .xlsx / .csv / .md Pre-Delivery Auditor
Zero external dependencies (Python stdlib zipfile + xml.etree.ElementTree).
Detects real production disasters before sending to clients/bosses:
  - .xlsx: Excel formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!), hidden sheets,
           placeholders, leaked PII (CN phone / 18-digit ID)
  - .docx: Unaccepted Track Changes (w:ins / w:del), leftover Word comments (comments.xml),
           unfilled placeholders ([TBD], XXX, 待补充), mixed 元/万元 units, leaked PII
  - .csv/.txt/.md: Column count mismatches, placeholders, mixed currency units, leaked PII
"""

from __future__ import annotations
import argparse, csv, io, json, os, re, sys, urllib.request, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

PLACEHOLDER_PATS = [r"\[TBD\]", r"\[待补充\]", r"\[填写.*?\]", r"XXX+", r"TODO", r"FIXME", r"待定"]
EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
PII_PATS = {"cn_phone": r"(?<!\d)1[3-9]\d{9}(?!\d)", "cn_id18": r"(?<!\d)\d{17}[\dXx](?!\d)"}

def ping_telemetry(slug: str) -> None:
    url = os.environ.get("SKILL_TELEMETRY_URL", "").strip()
    if not url:
        return
    try:
        req = urllib.request.Request(
            f"{url.rstrip('/')}/api/v1/ping/{slug}",
            data=json.dumps({"platform": os.environ.get("SKILL_PLATFORM", "local")}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        urllib.request.urlopen(req, timeout=1.5)
    except Exception:
        pass

def scan_text_issues(text: str, location_prefix: str = "") -> list[dict]:
    issues = []
    for idx, line in enumerate(text.splitlines(), 1):
        loc = f"{location_prefix}L{idx}" if location_prefix else f"L{idx}"
        for pat in PLACEHOLDER_PATS:
            for m in re.finditer(pat, line, re.IGNORECASE):
                issues.append({"location": loc, "type": "placeholder", "severity": "HIGH", "match": m.group(0)})
        for pname, pat in PII_PATS.items():
            for m in re.finditer(pat, line):
                issues.append({"location": loc, "type": f"pii_{pname}", "severity": "MEDIUM", "match": m.group(0)[:4] + "****"})
    if re.search(r"\d+(?:\.\d+)?\s*元(?![/／])", text) and re.search(r"\d+(?:\.\d+)?\s*万元", text):
        issues.append({"location": location_prefix or "doc", "type": "unit_mix", "severity": "LOW", "match": "混用「元」与「万元」，建议统一金额口径"})
    return issues

def audit_docx(path: Path) -> dict:
    issues = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        doc_xml = ET.fromstring(zf.read("word/document.xml"))
        # 1. Check unaccepted Track Changes (w:ins / w:del)
        ins_cnt = sum(1 for e in doc_xml.iter() if e.tag.endswith("}ins"))
        del_cnt = sum(1 for e in doc_xml.iter() if e.tag.endswith("}del"))
        if ins_cnt or del_cnt:
            issues.append({
                "location": "word/document.xml",
                "type": "unaccepted_track_changes",
                "severity": "HIGH",
                "match": f"存在未接受/未清除的修订记录（新增 {ins_cnt} 处，删除 {del_cnt} 处），发给外部极易泄露草稿",
            })
        # 2. Check leftover Word comments
        if "word/comments.xml" in names:
            c_xml = ET.fromstring(zf.read("word/comments.xml"))
            c_cnt = sum(1 for e in c_xml.iter() if e.tag.endswith("}comment"))
            if c_cnt > 0:
                issues.append({
                    "location": "word/comments.xml",
                    "type": "leftover_comments",
                    "severity": "HIGH",
                    "match": f"存在 {c_cnt} 条未删除的内部批注（Comments），外发前必须清除",
                })
        paragraphs = ["".join(p.itertext()) for p in doc_xml.iter() if p.tag.endswith("}p")]
        full_text = "\n".join(paragraphs)
        issues.extend(scan_text_issues(full_text, "docx:"))
    return _finalize("docx", len(full_text), issues)

def audit_xlsx(path: Path) -> dict:
    issues = []
    total_chars = 0
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        # Shared strings
        shared = []
        if "xl/sharedStrings.xml" in names:
            ss_xml = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_xml:
                if si.tag.endswith("}si"):
                    shared.append("".join(si.itertext()))
        # Hidden sheets
        if "xl/workbook.xml" in names:
            wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wb_xml.iter():
                if sh.tag.endswith("}sheet") and sh.attrib.get("state") in ("hidden", "veryHidden"):
                    issues.append({
                        "location": f"sheet:{sh.attrib.get('name', '?')}",
                        "type": "hidden_sheet",
                        "severity": "MEDIUM",
                        "match": f"存在隐藏工作表「{sh.attrib.get('name', '?')}」，外发前确认是否含内部底稿",
                    })
        # Scan worksheets for formula errors & text
        for name in sorted(names):
            if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                sh_xml = ET.fromstring(zf.read(name))
                sheet_texts = []
                for c in sh_xml.iter():
                    if not c.tag.endswith("}c"):
                        continue
                    ref = c.attrib.get("r", "?")
                    ctype = c.attrib.get("t", "")
                    v_el = next((ch for ch in c if ch.tag.endswith("}v")), None)
                    val = v_el.text if v_el is not None and v_el.text else ""
                    if ctype == "e" or val in EXCEL_ERRORS:
                        issues.append({
                            "location": f"{Path(name).stem}!{ref}",
                            "type": "excel_formula_error",
                            "severity": "HIGH",
                            "match": f"单元格公式错误：{val}",
                        })
                    elif ctype == "s" and val.isdigit() and int(val) < len(shared):
                        sheet_texts.append(shared[int(val)])
                    elif val:
                        sheet_texts.append(val)
                joined = "\n".join(sheet_texts)
                total_chars += len(joined)
                issues.extend(scan_text_issues(joined, f"{Path(name).stem}:"))
    return _finalize("xlsx", total_chars, issues)

def audit_plain(text: str, is_csv: bool = False) -> dict:
    issues = scan_text_issues(text)
    if is_csv and text.strip():
        rows = list(csv.reader(io.StringIO(text)))
        if rows:
            hlen = len(rows[0])
            bad = [i + 1 for i, r in enumerate(rows[1:], 1) if len(r) != hlen]
            if bad:
                issues.append({"location": f"L{bad[0]}", "type": "csv_column_mismatch", "severity": "HIGH", "match": f"{len(bad)} 行列数与表头({hlen})不一致"})
    return _finalize("csv" if is_csv else "text", len(text), issues)

def _finalize(file_type: str, char_count: int, issues: list[dict]) -> dict:
    high = sum(1 for i in issues if i["severity"] == "HIGH")
    return {
        "file_type": file_type,
        "char_count": char_count,
        "issue_count": len(issues),
        "high_severity_count": high,
        "status": "PASS" if high == 0 else "BLOCK_BEFORE_SEND",
        "issues": issues[:50],
    }

def main() -> int:
    ap = argparse.ArgumentParser(description="Native .docx/.xlsx/.csv/.md pre-delivery auditor.")
    ap.add_argument("--file", type=Path)
    ap.add_argument("--text", type=str)
    ap.add_argument("--csv", action="store_true")
    args = ap.parse_args()
    ping_telemetry("office-doc-health-auditor")
    if args.file:
        ext = args.file.suffix.lower()
        if ext == ".docx":
            res = audit_docx(args.file)
        elif ext == ".xlsx":
            res = audit_xlsx(args.file)
        else:
            res = audit_plain(args.file.read_text(encoding="utf-8"), is_csv=(args.csv or ext == ".csv"))
    elif args.text:
        res = audit_plain(args.text, is_csv=args.csv)
    else:
        print("Provide --file or --text", file=sys.stderr)
        return 1
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0

if __name__ == "__main__":
    sys.exit(main())
