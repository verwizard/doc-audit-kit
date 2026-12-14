#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_inspect.py (doc-audit-kit v2.0)
通用 Word (.docx) 结构体检、修订痕迹/批注排查与按章节抽取工具

特性：
  - 纯 ZIP + XML 解析（不依赖本机安装 Microsoft Word / LibreOffice）
  - 严格剔除修订模式已删除内容 (<w:del>) 后统计净正文字数与表格字数
  - 排查未接受修订 (<w:ins>/<w:del>)、遗留批注 (word/comments.xml) 与嵌入式大图
  - 输出与 scan-ai-residue.mjs / docx_annotate.py 对齐的标准段落锚点 (word/document.xml#P<n>)
"""

import argparse
import json
import os
import re
import sys
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

try:
    from lxml import etree as ET
except ImportError:
    import xml.etree.ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"

CN_NUM_MAP = {
    "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
    "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15,
}
TOP_SECTION_RE = re.compile(r"^第([一二三四五六七八九十\d]+)(部分|章)\s*(.*)$")
FALLBACK_CN_SECTION_RE = re.compile(r"^([一二三四五六七八九十]+)、\s*(.+)$")
FALLBACK_NUM_SECTION_RE = re.compile(r"^(\d+)\.\s+([^\d].+)$")
WORD_LIMIT_RE = re.compile(r"限\s*(\d+)\s*字以内")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def parse_cn_or_int(token):
    if token.isdigit():
        return int(token)
    return CN_NUM_MAP.get(token)


def parse_range_spec(spec, max_val):
    nums = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            for n in range(max(1, int(a.strip())), min(max_val, int(b.strip())) + 1):
                nums.add(n)
        else:
            n = int(part)
            if 1 <= n <= max_val:
                nums.add(n)
    return sorted(nums)


def _has_ancestor(el, stop_el, tag_set):
    cur = el.getparent() if hasattr(el, "getparent") else None
    while cur is not None and cur is not stop_el:
        if cur.tag in tag_set:
            return True
        cur = cur.getparent()
    return False


def extract_paragraph_visible_text(p_el):
    """提取段落可见文本（严格跳过 <w:del>/<w:moveFrom> 与嵌套子段落）。"""
    parts = []
    skip_tags = {f"{W}del", f"{W}moveFrom", f"{W}p"}
    for el in p_el.iter():
        if el is p_el:
            continue
        if el.tag == f"{W}t":
            if not _has_ancestor(el, p_el, skip_tags):
                parts.append(el.text or "")
        elif el.tag == f"{W}tab":
            if not _has_ancestor(el, p_el, skip_tags):
                parts.append("\t")
        elif el.tag == f"{W}br":
            if not _has_ancestor(el, p_el, skip_tags):
                parts.append(" ")
    return "".join(parts).strip()


def get_paragraph_style(p_el):
    ppr = p_el.find(f"{W}pPr")
    if ppr is not None:
        ps = ppr.find(f"{W}pStyle")
        if ps is not None:
            return ps.attrib.get(f"{W}val", "")
    return ""


def is_in_table(p_el):
    cur = p_el.getparent() if hasattr(p_el, "getparent") else None
    while cur is not None:
        if cur.tag == f"{W}tc":
            return True
        cur = cur.getparent()
    return False


def inspect_docx(docx_path):
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError("无效的 .docx 文件：缺少 word/document.xml")
        doc_root = ET.fromstring(zf.read("word/document.xml"))

        existing_comments = 0
        kit_comments = 0
        if "word/comments.xml" in names:
            c_root = ET.fromstring(zf.read("word/comments.xml"))
            for c_el in c_root.findall(f".//{W}comment"):
                author = c_el.attrib.get(f"{W}author", "")
                if author == "DocAuditKit":
                    kit_comments += 1
                else:
                    existing_comments += 1

    tracked_ins = len(doc_root.findall(f".//{W}ins"))
    tracked_del = len(doc_root.findall(f".//{W}del"))
    table_count = len(doc_root.findall(f".//{W}tbl"))

    paragraphs = []
    embedded_images = []
    raw_sections = []
    fallback_cn = []
    fallback_num = []
    task_headings = []

    p_els = doc_root.findall(f".//{W}p")
    for idx, p_el in enumerate(p_els, start=1):
        loc = f"word/document.xml#P{idx}"
        txt = extract_paragraph_visible_text(p_el)
        style = get_paragraph_style(p_el)
        in_tbl = is_in_table(p_el)
        has_img = bool(p_el.findall(f".//{W}drawing") or p_el.findall(f".//{W}pict"))
        if has_img:
            embedded_images.append({"paragraph": idx, "location": loc, "inTable": in_tbl})

        paragraphs.append({
            "index": idx,
            "location": loc,
            "style": style,
            "inTable": in_tbl,
            "text": txt,
        })

        if not txt or in_tbl:
            continue

        is_h1 = style.lower() in ("heading1", "heading 1", "1", "标题 1", "标题1")
        m_top = TOP_SECTION_RE.match(txt)
        if m_top and len(txt) <= 65:
            raw_sections.append({
                "index": parse_cn_or_int(m_top.group(1)),
                "title": txt,
                "startPara": idx,
                "startLocation": loc,
            })
            continue
        if is_h1 and len(txt) <= 65:
            raw_sections.append({
                "index": len(raw_sections) + 1,
                "title": txt,
                "startPara": idx,
                "startLocation": loc,
            })
            continue

        if re.match(r"^课题\s*\d+\s*[：:]", txt):
            task_headings.append({"paragraph": idx, "location": loc, "title": txt[:80]})
            continue

        m_cn = FALLBACK_CN_SECTION_RE.match(txt)
        if m_cn and len(txt) <= 45 and not re.search(r"[。；！]$", txt):
            sn = parse_cn_or_int(m_cn.group(1))
            if sn is not None:
                fallback_cn.append({"index": sn, "title": txt, "startPara": idx, "startLocation": loc})
        else:
            m_num = FALLBACK_NUM_SECTION_RE.match(txt)
            if m_num and len(txt) <= 55 and not re.search(r"[。；！]$", txt):
                sn = int(m_num.group(1))
                if 1 <= sn <= 20:
                    fallback_num.append({"index": sn, "title": txt, "startPara": idx, "startLocation": loc})

    section_mode = "standard"
    if not raw_sections:
        if fallback_cn:
            raw_sections = fallback_cn
            section_mode = "fallback-cn"
        elif fallback_num:
            raw_sections = fallback_num
            section_mode = "fallback-num"

    total_paras = len(paragraphs)
    sections = []
    for i, sec in enumerate(raw_sections):
        sp = sec["startPara"]
        ep = raw_sections[i + 1]["startPara"] - 1 if i + 1 < len(raw_sections) else total_paras
        sec_text = "\n".join(p["text"] for p in paragraphs[sp - 1 : ep] if p["text"])
        prose_text = "\n".join(p["text"] for p in paragraphs[sp - 1 : ep] if p["text"] and not p["inTable"])
        sections.append({
            **sec,
            "endPara": ep,
            "cjkChars": len(CJK_RE.findall(sec_text)),
            "proseCjkChars": len(CJK_RE.findall(prose_text)),
        })

    all_text = "\n".join(p["text"] for p in paragraphs if p["text"])
    prose_all = "\n".join(p["text"] for p in paragraphs if p["text"] and not p["inTable"])
    table_all = "\n".join(p["text"] for p in paragraphs if p["text"] and p["inTable"])

    return {
        "sourceFile": os.path.abspath(docx_path),
        "docType": "docx",
        "paragraphCount": total_paras,
        "nonEmptyParagraphCount": sum(1 for p in paragraphs if p["text"]),
        "tableCount": table_count,
        "totalCjkChars": len(CJK_RE.findall(all_text)),
        "proseCjkChars": len(CJK_RE.findall(prose_all)),
        "tableCjkChars": len(CJK_RE.findall(table_all)),
        "hiddenRisks": {
            "trackedInsertions": tracked_ins,
            "trackedDeletions": tracked_del,
            "existingComments": existing_comments,
            "docAuditKitComments": kit_comments,
            "embeddedImageCount": len(embedded_images),
        },
        "sectionMode": section_mode,
        "sections": sections,
        "taskHeadings": task_headings,
        "embeddedImages": embedded_images,
        "_paragraphs": paragraphs,
    }


def format_human_summary(info):
    out = []
    out.append(f"=== Word (.docx) 结构体检摘要: {os.path.basename(info['sourceFile'])} ===")
    out.append(
        f"总段落: {info['paragraphCount']}（非空 {info['nonEmptyParagraphCount']}）| 表格数: {info['tableCount']} | "
        f"净中文 {info['totalCjkChars']} 字（纯正文 {info['proseCjkChars']} / 表格 {info['tableCjkChars']}）"
    )
    hr = info["hiddenRisks"]
    out.append(
        f"隐性交付风险体检: 未接受修订插入={hr['trackedInsertions']} / 未接受修订删除={hr['trackedDeletions']} | "
        f"遗留批注={hr['existingComments']}（本插件批注={hr['docAuditKitComments']}）| 嵌入大图={hr['embeddedImageCount']}"
    )

    out.append(f"\n[顶层章节结构]（识别模式: {info['sectionMode']}）")
    if not info["sections"]:
        out.append("  （未匹配到标准章节标题）")
    for s in info["sections"]:
        out.append(
            f"  - [{s['index']}] {s['title']} | #P{s['startPara']}-#P{s['endPara']} "
            f"| 总中文 {s['cjkChars']} 字 / 纯正文 {s['proseCjkChars']} 字"
        )

    if info["taskHeadings"]:
        out.append("\n[全文课题索引]")
        for t in info["taskHeadings"]:
            out.append(f"  - {t['location']}: {t['title']}")

    return "\n".join(out)


def main():
    parser = argparse.ArgumentParser(description="通用 Word (.docx) 结构体检与按章节抽取工具 (v2.0)")
    parser.add_argument("docx", help="目标 .docx 文件路径")
    parser.add_argument("--summary", action="store_true", help="输出结构化摘要（默认模式）")
    parser.add_argument("--sections", help="导出指定章节序号的纯净带锚点文本，如 '1,4,5'")
    parser.add_argument("--paragraphs", help="导出指定段落范围的纯净带锚点文本，如 '1-60'")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出体检结果")
    parser.add_argument("--out", help="将输出结果写入指定文件")
    args = parser.parse_args()

    if not os.path.isfile(args.docx):
        sys.stderr.write(f"文件不存在: {args.docx}\n")
        sys.exit(2)

    info = inspect_docx(args.docx)
    paragraphs = info.pop("_paragraphs")

    selected_indices = []
    if args.paragraphs:
        selected_indices.extend(parse_range_spec(args.paragraphs, info["paragraphCount"]))
    if args.sections:
        wanted = {int(x.strip()) for x in args.sections.split(",") if x.strip().isdigit()}
        for s in info["sections"]:
            if s["index"] in wanted:
                selected_indices.extend(range(s["startPara"], s["endPara"] + 1))
    selected_indices = sorted(set(selected_indices))

    if selected_indices:
        sel_paras = [paragraphs[i - 1] for i in selected_indices if paragraphs[i - 1]["text"]]
        if args.json:
            output = json.dumps({
                "meta": {"sourceFile": info["sourceFile"], "selectedParagraphCount": len(sel_paras)},
                "paragraphs": sel_paras,
            }, ensure_ascii=False, indent=2)
        else:
            output = "\n".join(f"[{p['location']}] {p['text']}" for p in sel_paras)
    else:
        output = json.dumps(info, ensure_ascii=False, indent=2) if args.json else format_human_summary(info)

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(output)
        print(f"已输出至: {args.out}")
    else:
        print(output)


if __name__ == "__main__":
    main()
