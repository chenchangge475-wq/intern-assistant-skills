#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""管理「实习助手笔记」Word (.docx) 文档：追加日期记录、同日合并/替换、勾选并划掉已完成任务、读取摘要。

只用 Python 标准库（zipfile + OOXML），不依赖 python-docx，兼容 Word 和 WPS。

用法：
  # 1. 追加一条新日期记录（若同日期已存在，默认替换该日期节，避免重复；可用 --allow-duplicate 追加新节）
  python append_entry.py --doc "实习助手笔记.docx" --input entry.json

  # 2. 把某个任务标为已完成（同时勾选 ☑ 并加删除线）
  python append_entry.py --doc "实习助手笔记.docx" --check "清洗脚本" [--date 2026-12-17]

  # 3. 取消完成标记（取消 ☑ 和删除线）
  python append_entry.py --doc "实习助手笔记.docx" --uncheck "清洗脚本" [--date 2026-12-17]

  # 4. 读取文档里已有的日期与待办状态
  python append_entry.py --doc "实习助手笔记.docx" --list
"""

import argparse
import json
import re
import sys
import zipfile
from datetime import date as _date
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

COLOR_DATE = "1F4E79"
COLOR_SEC = "2E75B6"
COLOR_MUTED = "7F7F7F"
COLOR_TEXT = "262626"

LEVEL_LABEL = {"P0": "立刻做", "P1": "本周做", "P2": "之后做 / 建议学习"}
LEVEL_COLOR = {"P0": "C00000", "P1": "BF8F00", "P2": "548235"}

WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]

DATE_HEADING_RE = re.compile(r"^\d{4}-\d{2}-\d{2}(?:\s+周[一二三四五六日])?$")


# ---------------------------------------------------------------- XML helpers
def esc(s):
    return escape(str(s))


def run(text, *, bold=False, italic=False, strike=False, size=None, color=None):
    bits = ['<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>']
    if bold:
        bits.append("<w:b/><w:bCs/>")
    if italic:
        bits.append("<w:i/>")
    if strike:
        bits.append("<w:strike/>")
    if color:
        bits.append(f'<w:color w:val="{color}"/>')
    if size:
        bits.append(f'<w:sz w:val="{int(size)}"/><w:szCs w:val="{int(size)}"/>')
    return (
        f"<w:r><w:rPr>{''.join(bits)}</w:rPr>"
        f'<w:t xml:space="preserve">{esc(text)}</w:t></w:r>'
    )


def para(runs, *, before=60, after=60, left=None, border_bottom=None, keep_next=False):
    ppr = []
    if keep_next:
        ppr.append("<w:keepNext/>")
    if border_bottom:
        ppr.append(
            f'<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{border_bottom}"/></w:pBdr>'
        )
    ppr.append(f'<w:spacing w:before="{before}" w:after="{after}"/>')
    if left is not None:
        ppr.append(f'<w:ind w:left="{left}"/>')
    return f"<w:p><w:pPr>{''.join(ppr)}</w:pPr>{runs}</w:p>"


def checkbox(checked, sid):
    state = "1" if checked else "0"
    glyph = "\u2612" if checked else "\u2610"  # ☒ / ☐
    return (
        "<w:sdt><w:sdtPr>"
        f'<w:id w:val="{sid}"/>'
        "<w14:checkbox>"
        f'<w14:checked w14:val="{state}"/>'
        '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
        '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>'
        "</w14:checkbox></w:sdtPr>"
        '<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:hAnsi="MS Gothic"/></w:rPr>'
        f"<w:t>{glyph}</w:t></w:r></w:sdtContent></w:sdt>"
    )


def section_heading(text):
    return para(run(text, bold=True, size=24, color=COLOR_SEC), before=220, after=80, keep_next=True)


def weekday_of(date_str):
    try:
        d = _date.fromisoformat(date_str)
        return WEEKDAY_CN[d.weekday()]
    except Exception:
        return ""


# ------------------------------------------------------------- entry building
def build_entry(entry, next_id):
    parts = []
    date_str = str(entry.get("date") or _date.today().isoformat()).strip()
    weekday = str(entry.get("weekday") or weekday_of(date_str)).strip()
    title = f"{date_str} {weekday}".strip()
    parts.append(
        para(
            run(title, bold=True, size=32, color=COLOR_DATE),
            before=380,
            after=140,
            border_bottom=COLOR_DATE,
            keep_next=True,
        )
    )

    # ---- 文件：白话摘要
    for f in entry.get("files") or []:
        name = str(f.get("name") or "未命名文件")
        parts.append(section_heading(f"【文件】{name} — 白话摘要"))
        if f.get("summary"):
            parts.append(para(run("一句话：", bold=True) + run(str(f["summary"])), left=0))
        for pt in f.get("points") or []:
            parts.append(para(run("• " + str(pt), color=COLOR_TEXT), left=370, before=30, after=30))
        for term in f.get("terms") or []:
            parts.append(
                para(
                    run("术语 · ", bold=True, size=18, color=COLOR_MUTED)
                    + run(str(term), size=18, color="595959"),
                    left=370,
                    before=20,
                    after=20,
                )
            )

    # ---- 录音：总结
    for r in entry.get("recordings") or []:
        name = str(r.get("name") or "未命名录音")
        parts.append(section_heading(f"【录音】{name} — 录音总结"))
        if r.get("summary"):
            parts.append(para(run("一句话：", bold=True) + run(str(r["summary"])), left=0))
        for pt in r.get("points") or []:
            parts.append(para(run("• " + str(pt), color=COLOR_TEXT), left=370, before=30, after=30))

    # ---- 待办清单（可勾选 + 完成自动带删除线）
    parts.append(section_heading("【待办清单】"))
    tasks = entry.get("tasks") or []
    if not tasks:
        parts.append(
            para(run("（本次素材里没有明确待办）", italic=True, color=COLOR_MUTED), left=370)
        )
    else:
        for t in tasks:
            if isinstance(t, dict):
                text = str(t.get("text") or "")
                checked = bool(t.get("done") or t.get("checked"))
            else:
                text = str(t)
                checked = False
            sid = next_id
            next_id += 1
            text_run = run(
                " " + text,
                strike=checked,
                color=COLOR_MUTED if checked else COLOR_TEXT,
            )
            body = checkbox(checked, sid) + text_run
            parts.append(para(body, left=370, before=40, after=40, keep_next=False))

    # ---- 优先级建议
    priorities = entry.get("priorities") or []
    if priorities:
        parts.append(section_heading("【优先级建议】"))
        for item in priorities:
            if not isinstance(item, dict):
                item = {"text": str(item)}
            lvl = str(item.get("level") or item.get("priority") or "P1").upper()
            label = str(item.get("label") or LEVEL_LABEL.get(lvl, ""))
            color = LEVEL_COLOR.get(lvl, COLOR_SEC)
            inner = run(f"{lvl} · {label}：", bold=True, color=color)
            inner += run(str(item.get("text") or ""), color=COLOR_TEXT)
            if item.get("reason"):
                inner += run(f"（{item['reason']}）", size=20, color="595959")
            parts.append(para(inner, left=370, before=50, after=50))

    return "".join(parts), next_id


# ------------------------------------------------------------ package plumbing
CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    "</Types>"
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="word/document.xml"/>'
    "</Relationships>"
)

DOC_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
    'Target="styles.xml"/>'
    "</Relationships>"
)

STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:docDefaults>"
    "<w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei" w:cs="Arial"/>'
    '<w:sz w:val="21"/><w:szCs w:val="21"/>'
    "</w:rPr></w:rPrDefault>"
    '<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
    "</w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    "</w:styles>"
)

DOC_OPEN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
    "<w:body>"
)

SECT_PR = (
    "<w:sectPr>"
    '<w:pgSz w:w="11906" w:h="16838"/>'
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
    'w:header="851" w:footer="992" w:gutter="0"/>'
    "</w:sectPr>"
)


def new_document_xml():
    title = para(
        run("实习助手笔记", bold=True, size=44, color=COLOR_DATE), before=0, after=120
    )
    sub = para(
        run(
            "每次记录按日期追加在下方。在 Word 里点击 ☐ 即可打勾；标为已完成时也会自动加上删除线。",
            size=18,
            color=COLOR_MUTED,
        ),
        after=200,
    )
    return DOC_OPEN + title + sub + SECT_PR + "</w:body></w:document>"


def ensure_w14(xml: str) -> str:
    m = re.search(r"<w:document\b[^>]*>", xml)
    if m and "xmlns:w14=" not in m.group(0):
        tag = m.group(0)
        new_tag = tag[:-1] + ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
        xml = xml[: m.start()] + new_tag + xml[m.end() :]
    return xml


def insert_fragment(xml: str, fragment: str) -> str:
    idx = xml.rfind("<w:sectPr")
    if idx == -1:
        idx = xml.rfind("</w:body>")
    if idx == -1:
        raise ValueError("word/document.xml 里找不到 </w:body>，文档结构无法识别")
    return xml[:idx] + fragment + xml[idx:]


def next_sdt_id(xml: str) -> int:
    ids = [int(x) for x in re.findall(r'<w:id w:val="(\d+)"', xml)]
    return (max(ids) if ids else 1000) + 1


def load_docx(doc_path: Path):
    if doc_path.exists():
        with zipfile.ZipFile(doc_path) as z:
            names = z.namelist()
            blobs = {n: z.read(n) for n in names}
        if "word/document.xml" not in blobs:
            raise ValueError(f"{doc_path} 不是有效的 docx（缺 word/document.xml）")
        xml = blobs["word/document.xml"].decode("utf-8")
        return blobs, names, xml, False
    blobs = {
        "[Content_Types].xml": CONTENT_TYPES.encode("utf-8"),
        "_rels/.rels": ROOT_RELS.encode("utf-8"),
        "word/_rels/document.xml.rels": DOC_RELS.encode("utf-8"),
        "word/styles.xml": STYLES_XML.encode("utf-8"),
        "word/document.xml": new_document_xml().encode("utf-8"),
    }
    names = list(blobs.keys())
    return blobs, names, new_document_xml(), True


def save_docx(doc_path: Path, blobs: dict, names: list, xml: str):
    blobs["word/document.xml"] = xml.encode("utf-8")
    doc_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(doc_path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, blobs[n])


# ------------------------------------------------------------ section scanning & editing
def _para_plain_text(p_xml: str) -> str:
    try:
        root = ET.fromstring(f'<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">{p_xml}</root>')
        return "".join(t.text or "" for t in root.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"))
    except ET.ParseError:
        return "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", p_xml))


def find_date_spans(xml: str):
    """Return list of (date_str, start_offset, end_offset) for each date section in xml."""
    paras = list(re.finditer(r"<w:p\b.*?</w:p>", xml, re.DOTALL))
    hits = []
    for m in paras:
        txt = _para_plain_text(m.group(0)).strip()
        if DATE_HEADING_RE.match(txt):
            hits.append((txt[:10], m.start()))

    body_end = xml.rfind("<w:sectPr")
    if body_end == -1:
        body_end = xml.rfind("</w:body>")

    spans = []
    for i, (dstr, s) in enumerate(hits):
        e = hits[i + 1][1] if i + 1 < len(hits) else body_end
        spans.append((dstr, s, e))
    return spans


def append_or_replace_entry(doc_path: Path, entry: dict, allow_duplicate: bool = False):
    blobs, names, xml, created = load_docx(doc_path)
    xml = ensure_w14(xml)
    nid = next_sdt_id(xml)
    fragment, _ = build_entry(entry, nid)
    date_str = str(entry.get("date") or _date.today().isoformat()).strip()

    action = "已新建并写入" if created else "已追加"
    if not created and not allow_duplicate:
        spans = [sp for sp in find_date_spans(xml) if sp[0] == date_str]
        if spans:
            # Replace the last matching section for that date in-place so order is preserved without duplicating
            _, s, e = spans[-1]
            xml = xml[:s] + fragment + xml[e:]
            action = "已更新同日记录"
        else:
            xml = insert_fragment(xml, fragment)
    else:
        xml = insert_fragment(xml, fragment)

    save_docx(doc_path, blobs, names, xml)
    return action, date_str


def _set_task_paragraph_state(p_xml: str, done: bool) -> str:
    state = "1" if done else "0"
    glyph = "\u2612" if done else "\u2610"

    # Update w14:checked
    p_xml = re.sub(
        r'(<w14:checked\b[^>]*w14:val=")[01](")',
        rf"\g<1>{state}\g<2>",
        p_xml,
    )
    # Update checkbox glyph inside <w:sdtContent>
    p_xml = re.sub(
        r"(<w:sdtContent>.*?<w:t[^>]*>)[\u2610\u2611\u2612](</w:t>.*?</w:sdtContent>)",
        rf"\g<1>{glyph}\g<2>",
        p_xml,
        flags=re.DOTALL,
    )

    # Update strikethrough and color on runs AFTER </w:sdt>
    sdt_end = p_xml.find("</w:sdt>")
    if sdt_end == -1:
        return p_xml
    prefix = p_xml[: sdt_end + len("</w:sdt>")]
    rest = p_xml[sdt_end + len("</w:sdt>") :]

    def patch_rpr(m):
        rpr = m.group(0)
        rpr = re.sub(r"<w:strike\s*/>", "", rpr)
        rpr = re.sub(r'<w:color\b[^>]*/>', "", rpr)
        insert = ""
        if done:
            insert += "<w:strike/>"
            insert += f'<w:color w:val="{COLOR_MUTED}"/>'
        else:
            insert += f'<w:color w:val="{COLOR_TEXT}"/>'
        return rpr.replace("</w:rPr>", insert + "</w:rPr>")

    rest = re.sub(r"<w:rPr>.*?</w:rPr>", patch_rpr, rest, flags=re.DOTALL)
    return prefix + rest


def toggle_task(doc_path: Path, keyword: str, done: bool, target_date: str = None):
    if not doc_path.exists():
        raise FileNotFoundError(f"找不到文档：{doc_path}")
    blobs, names, xml, _ = load_docx(doc_path)
    xml = ensure_w14(xml)

    search_start, search_end = 0, len(xml)
    if target_date:
        spans = [sp for sp in find_date_spans(xml) if sp[0] == target_date]
        if not spans:
            raise ValueError(f"文档里没有找到日期 {target_date} 的记录")
        _, search_start, search_end = spans[-1]

    region = xml[search_start:search_end]
    updated = []
    out = []
    last = 0
    for m in re.finditer(r"<w:p\b.*?</w:p>", region, re.DOTALL):
        p_xml = m.group(0)
        if "<w14:checkbox>" in p_xml:
            plain = _para_plain_text(p_xml)
            if keyword in plain:
                out.append(region[last : m.start()])
                out.append(_set_task_paragraph_state(p_xml, done))
                last = m.end()
                updated.append(plain.lstrip("☐☑☒ ").strip())
    if not updated:
        raise ValueError(f"没有找到包含「{keyword}」的可勾选任务")
    out.append(region[last:])
    xml = xml[:search_start] + "".join(out) + xml[search_end:]
    save_docx(doc_path, blobs, names, xml)
    return updated


def list_entries(doc_path: Path):
    if not doc_path.exists():
        return []
    _, _, xml, _ = load_docx(doc_path)
    spans = find_date_spans(xml)
    report = []
    for dstr, s, e in spans:
        region = xml[s:e]
        tasks = []
        for m in re.finditer(r"<w:p\b.*?</w:p>", region, re.DOTALL):
            p_xml = m.group(0)
            if "<w14:checkbox>" in p_xml:
                checked = bool(re.search(r'<w14:checked\b[^>]*w14:val="1"', p_xml))
                txt = _para_plain_text(p_xml).lstrip("☐☑☒ ").strip()
                tasks.append({"text": txt, "done": checked})
        report.append({"date": dstr, "tasks": tasks})
    return report


CONFIG_PATH = Path.home() / ".gemini" / "intern-assistant" / "config.json"


def load_saved_doc_path() -> Path | None:
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            p = data.get("doc_path")
            if p:
                return Path(p)
        except Exception:
            pass
    return None


def save_doc_path(doc_path: Path):
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    data = {}
    if CONFIG_PATH.exists():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            data = {}
    data["doc_path"] = str(doc_path.resolve())
    CONFIG_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def resolve_doc_path(raw_doc: str | None) -> Path:
    if raw_doc and raw_doc.lower() != "auto":
        return Path(raw_doc)
    saved = load_saved_doc_path()
    if saved:
        return saved
    return Path.cwd() / "实习助手笔记.docx"


def main():
    ap = argparse.ArgumentParser(description="管理实习助手笔记 Word (.docx) 文档")
    ap.add_argument("--doc", default="auto", help="Word 文档路径（传 auto 或省略则读取已保存的默认路径）")
    ap.add_argument("--set-doc", help="记住固定的 Word 文档路径，后续传 auto 即自动使用")
    ap.add_argument("--get-doc", action="store_true", help="查看当前解析到的 Word 文档路径")
    ap.add_argument("--input", help="entry JSON 文件路径")
    ap.add_argument("--json", dest="inline_json", help="entry JSON 字符串")
    ap.add_argument("--allow-duplicate", action="store_true", help="同日已存在时仍追加新节而不替换")
    ap.add_argument("--check", help="将包含该关键词的待办标为已完成（勾选+删除线）")
    ap.add_argument("--uncheck", help="将包含该关键词的待办取消完成")
    ap.add_argument("--date", help="配合 --check/--uncheck 指定日期 YYYY-MM-DD")
    ap.add_argument("--list", action="store_true", help="列出文档内所有日期和待办状态")
    args = ap.parse_args()

    if args.set_doc:
        target = Path(args.set_doc)
        save_doc_path(target)
        print(f"已记住固定笔记路径：{target.resolve()}")
        return

    doc = resolve_doc_path(args.doc)

    if args.get_doc:
        saved = load_saved_doc_path()
        print(json.dumps({"doc_path": str(doc), "is_saved": saved is not None}, ensure_ascii=False))
        return

    if args.list:
        data = list_entries(doc)
        print(json.dumps(data, ensure_ascii=False, indent=2))
        return

    if args.check:
        matched = toggle_task(doc, args.check, True, args.date)
        print(f"已在 {doc} 勾选并划掉：{matched}")
        return

    if args.uncheck:
        matched = toggle_task(doc, args.uncheck, False, args.date)
        print(f"已在 {doc} 取消勾选：{matched}")
        return

    if args.input:
        entry = json.loads(Path(args.input).read_text(encoding="utf-8"))
    elif args.inline_json:
        entry = json.loads(args.inline_json)
    else:
        ap.error("需要 --input / --json / --check / --uncheck / --list / --set-doc / --get-doc 之一")

    action, date_str = append_or_replace_entry(doc, entry, allow_duplicate=args.allow_duplicate)
    print(f"{action}：{doc} ({date_str})")


if __name__ == "__main__":
    main()
