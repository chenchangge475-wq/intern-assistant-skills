#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""汇总本周「实习助手笔记 (.docx)」与「Bug/优化点表格 (.xlsx/.csv)」作为 weekly-report 素材。

纯 Python 标准库实现（zipfile + ElementTree + csv），不依赖 openpyxl / python-docx。

用法：
  # 1. 自动读取已保存的笔记与 Bug 表格路径，汇总本周（周一~周五）素材
  python collect_weekly_materials.py

  # 2. 手动指定文档、表格或日期范围
  python collect_weekly_materials.py --doc "D:\实习\实习助手笔记.docx" --sheet "D:\实习\问题整理.xlsx" --from 2026-12-14 --to 2026-12-18

  # 3. 记住固定的 Bug/优化点表格路径，以后自动读取
  python collect_weekly_materials.py --set-sheet "D:\实习\问题整理.xlsx"
"""

import argparse
import csv
import json
import re
import sys
import zipfile
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

CONFIG_PATH = Path.home() / ".gemini" / "intern-assistant" / "config.json"
DATE_HEADING_RE = re.compile(r"^(\d{4}-\d{2}-\d{2})(?:\s+周[一二三四五六日])?$")
PRIORITY_RE = re.compile(r"\b(P[0-3])\b", re.IGNORECASE)


def load_config() -> dict:
    if CONFIG_PATH.exists():
        try:
            return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_config(updates: dict):
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    cfg = load_config()
    cfg.update(updates)
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def current_workweek(ref_day: date | None = None) -> tuple[date, date]:
    d = ref_day or date.today()
    mon = d - timedelta(days=d.weekday())
    fri = mon + timedelta(days=4)
    return mon, fri


# ------------------------------------------------------------ docx reader
def _para_text(p_elem, ns_w: str) -> str:
    return "".join((t.text or "") for t in p_elem.iter(f"{{{ns_w}}}t")).strip()


def parse_intern_notes(doc_path: Path, start_d: date, end_d: date) -> dict:
    if not doc_path.exists():
        return {"found": False, "path": str(doc_path), "entries": [], "note": "笔记文件不存在"}

    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns_w14 = "http://schemas.microsoft.com/office/word/2010/wordml"
    with zipfile.ZipFile(doc_path) as z:
        root = ET.fromstring(z.read("word/document.xml"))

    sections = []
    cur = None
    cur_block = None
    for p in root.iter(f"{{{ns_w}}}p"):
        # Avoid double-counting nested paragraphs inside sdt if any: iterate body direct children where possible
        pass

    body = root.find(f"{{{ns_w}}}body")
    if body is None:
        return {"found": True, "path": str(doc_path), "entries": []}

    for elem in body:
        if elem.tag != f"{{{ns_w}}}p":
            continue
        txt = _para_text(elem, ns_w)
        if not txt:
            continue

        m = DATE_HEADING_RE.match(txt)
        if m:
            if cur:
                sections.append(cur)
            cur = {
                "date": m.group(1),
                "heading": txt,
                "files": [],
                "recordings": [],
                "tasks": [],
                "priorities": [],
            }
            cur_block = None
            continue

        if cur is None:
            continue

        if txt.startswith("【文件】"):
            cur_block = ("file", {"header": txt, "lines": []})
            cur["files"].append(cur_block[1])
        elif txt.startswith("【录音】"):
            cur_block = ("recording", {"header": txt, "lines": []})
            cur["recordings"].append(cur_block[1])
        elif txt.startswith("【待办清单】"):
            cur_block = ("tasks", None)
        elif txt.startswith("【优先级建议】"):
            cur_block = ("priorities", None)
        elif cur_block:
            kind, obj = cur_block
            if kind in ("file", "recording"):
                obj["lines"].append(txt)
            elif kind == "tasks":
                checked_el = elem.find(f".//{{{ns_w14}}}checked")
                if checked_el is not None:
                    done = checked_el.attrib.get(f"{{{ns_w14}}}val") == "1"
                else:
                    done = txt.startswith(("☒", "☑"))
                clean_txt = txt.lstrip("☐☑☒ ").strip()
                if clean_txt and not clean_txt.startswith("（本次素材里没有明确待办）"):
                    cur["tasks"].append({"text": clean_txt, "done": done})
            elif kind == "priorities":
                cur["priorities"].append(txt)

    if cur:
        sections.append(cur)

    filtered = []
    for sec in sections:
        try:
            d = date.fromisoformat(sec["date"])
        except ValueError:
            continue
        if start_d <= d <= end_d:
            filtered.append(sec)

    done_tasks = [t["text"] for s in filtered for t in s["tasks"] if t["done"]]
    pending_tasks = [t["text"] for s in filtered for t in s["tasks"] if not t["done"]]

    return {
        "found": True,
        "path": str(doc_path),
        "total_sections_in_doc": len(sections),
        "matched_sections": len(filtered),
        "entries": filtered,
        "task_summary": {
            "done_count": len(done_tasks),
            "pending_count": len(pending_tasks),
            "done": done_tasks,
            "pending": pending_tasks,
        },
    }


# ------------------------------------------------------------ xlsx / csv reader
def _col_index(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _read_xlsx_rows(path: Path) -> list[list[str]]:
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall(f"{{{ns}}}si"):
                shared.append("".join((t.text or "") for t in si.iter(f"{{{ns}}}t")))

        sheet_names = sorted(
            n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
        )
        if not sheet_names:
            return []
        ws = ET.fromstring(z.read(sheet_names[0]))

    rows = []
    for row_el in ws.findall(f".//{{{ns}}}sheetData/{{{ns}}}row"):
        row_map = {}
        max_col = -1
        for c in row_el.findall(f"{{{ns}}}c"):
            ref = c.attrib.get("r", "")
            col_i = _col_index(ref) if ref else (max_col + 1)
            max_col = max(max_col, col_i)
            ctype = c.attrib.get("t", "")
            val = ""
            if ctype == "inlineStr":
                is_el = c.find(f"{{{ns}}}is")
                if is_el is not None:
                    val = "".join((t.text or "") for t in is_el.iter(f"{{{ns}}}t"))
            else:
                v_el = c.find(f"{{{ns}}}v")
                if v_el is not None and v_el.text is not None:
                    raw = v_el.text
                    if ctype == "s":
                        try:
                            val = shared[int(raw)]
                        except (ValueError, IndexError):
                            val = raw
                    else:
                        val = raw
            row_map[col_i] = val.strip()
        if max_col >= 0:
            row_list = [row_map.get(i, "") for i in range(max_col + 1)]
            if any(row_list):
                rows.append(row_list)
    return rows


def _read_csv_rows(path: Path) -> list[list[str]]:
    for enc in ("utf-8-sig", "gb18030", "utf-8"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                return [[c.strip() for c in r] for r in csv.reader(f) if any(c.strip() for c in r)]
        except UnicodeDecodeError:
            continue
    raise UnicodeDecodeError("csv", b"", 0, 1, "无法解码 CSV 文件")


def parse_bug_sheet(sheet_path: Path) -> dict:
    if not sheet_path.exists():
        return {"found": False, "path": str(sheet_path), "note": "表格文件不存在"}

    ext = sheet_path.suffix.lower()
    if ext == ".xlsx":
        raw_rows = _read_xlsx_rows(sheet_path)
    elif ext == ".csv":
        raw_rows = _read_csv_rows(sheet_path)
    else:
        return {"found": False, "path": str(sheet_path), "note": f"暂不支持表格格式 {ext}（支持 .xlsx / .csv）"}

    if len(raw_rows) < 2:
        return {"found": True, "path": str(sheet_path), "total": 0, "rows": []}

    headers = [h or f"列{i+1}" for i, h in enumerate(raw_rows[0])]
    records = []
    by_platform = Counter()
    by_priority = Counter()
    by_type = Counter()

    for r in raw_rows[1:]:
        rec = {headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))}
        if not any(rec.values()):
            continue
        records.append(rec)

        platform = rec.get("所属端") or rec.get("平台") or rec.get("端") or "未分类"
        by_platform[platform] += 1

        raw_prio = rec.get("优先级") or ""
        pm = PRIORITY_RE.search(raw_prio)
        prio = pm.group(1).upper() if pm else "未标注"
        by_priority[prio] += 1

        ptype = rec.get("问题类型") or rec.get("类型") or "未分类"
        by_type[ptype] += 1

    return {
        "found": True,
        "path": str(sheet_path),
        "total": len(records),
        "stats": {
            "by_platform": dict(by_platform),
            "by_priority": dict(by_priority),
            "by_type": dict(by_type),
        },
        "rows": records,
    }


def main():
    ap = argparse.ArgumentParser(description="汇总本周实习笔记与 Bug/优化点表格")
    ap.add_argument("--doc", help="实习助手笔记 .docx 路径（省略则读 config.json 或当前目录）")
    ap.add_argument("--sheet", help="Bug/优化点表格 .xlsx/.csv 路径（省略则读 config.json）")
    ap.add_argument("--set-sheet", help="记住固定的 Bug/优化点表格路径")
    ap.add_argument("--from", dest="date_from", help="开始日期 YYYY-MM-DD（默认本周一）")
    ap.add_argument("--to", dest="date_to", help="结束日期 YYYY-MM-DD（默认本周五）")
    ap.add_argument("--out", help="将汇总 JSON 写入文件")
    args = ap.parse_args()

    if args.set_sheet:
        p = Path(args.set_sheet).resolve()
        save_config({"bug_sheet_path": str(p)})
        print(f"已记住固定表格路径：{p}")
        return

    cfg = load_config()
    mon, fri = current_workweek()
    start_d = date.fromisoformat(args.date_from) if args.date_from else mon
    end_d = date.fromisoformat(args.date_to) if args.date_to else fri

    doc_path = Path(args.doc or cfg.get("doc_path") or (Path.cwd() / "实习助手笔记.docx"))
    notes_data = parse_intern_notes(doc_path, start_d, end_d)

    sheet_raw = args.sheet or cfg.get("bug_sheet_path")
    if sheet_raw:
        sheet_data = parse_bug_sheet(Path(sheet_raw))
    else:
        sheet_data = {"found": False, "path": None, "note": "未配置或未指定 Bug 表格路径"}

    payload = {
        "week_range": {"from": start_d.isoformat(), "to": end_d.isoformat()},
        "notes": notes_data,
        "bug_sheet": sheet_data,
    }
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(text, encoding="utf-8")
        print(f"已写入 {args.out}")
    else:
        print(text)


if __name__ == "__main__":
    main()
