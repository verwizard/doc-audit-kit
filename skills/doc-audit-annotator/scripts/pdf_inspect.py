#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_inspect.py
通用 PDF 结构体检与按章节抽取工具（doc-audit-kit 核心引擎）

功能：
  1. 自动识别顶层章节（如“第一部分…”“第1章…”）起止页码、物理/页脚页码映射与中文字数统计
  2. 提取全文二级标题与课题/任务索引（供跨章节一致性交叉核对）
  3. 探测非二维码嵌入式图片（识别“Word 截图粘贴文字”）与无文本层的纯扫描页区间
  4. 支持按页码区间（--pages）或章节序号（--sections）导出纯净带页码文本供审校精读
"""

import argparse
import json
import os
import re
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

try:
    import fitz
except ImportError:
    sys.stderr.write("缺少 PyMuPDF 依赖，请先安装：pip install pymupdf\n")
    sys.exit(2)


CN_NUM_MAP = {
    "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
    "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
    "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15,
}
FOOTER_PAGE_RE = re.compile(r"第\s*(\d+)\s*页\s*/\s*共\s*\d+\s*页")
TOP_SECTION_RE = re.compile(r"^第([一二三四五六七八九十\d]+)(部分|章)\s*(.+)$")
SUB_HEADING_RE = re.compile(r"^([一二三四五六七八九十]+、|课题\s*\d+\s*[：:])")
WORD_LIMIT_RE = re.compile(r"限\s*(\d+)\s*字以内")
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def parse_cn_or_int(token):
    if token.isdigit():
        return int(token)
    return CN_NUM_MAP.get(token, None)


def parse_page_spec(spec, max_page):
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            start, end = int(a.strip()), int(b.strip())
            for p in range(max(1, start), min(max_page, end) + 1):
                pages.add(p)
        else:
            p = int(part)
            if 1 <= p <= max_page:
                pages.add(p)
    return sorted(pages)


def compact_ranges(nums):
    if not nums:
        return []
    nums = sorted(set(nums))
    ranges = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"{start}" if start == prev else f"{start}-{prev}")
            start = prev = n
    ranges.append(f"{start}" if start == prev else f"{start}-{prev}")
    return ranges


def extract_clean_lines(page):
    """提取单页正文行，自动跳过超大斜向水印与页脚页码。"""
    h_page = page.rect.height
    d = page.get_text("dict")
    lines = []
    footer_page = None

    for b in d.get("blocks", []):
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
            if not txt:
                continue
            x0, y0, x1, y1 = l["bbox"]
            h = max(1.0, y1 - y0)
            # 跳过斜向跨页大水印
            if h > 80 and len(txt) <= 20:
                continue
            m_ft = FOOTER_PAGE_RE.search(txt)
            if m_ft and y0 > h_page - 70:
                footer_page = int(m_ft.group(1))
                continue
            lines.append((y0, txt))

    lines.sort(key=lambda item: item[0])
    return [t for _, t in lines], footer_page


def inspect_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    page_count = len(doc)

    page_lines_list = []
    footer_map = {}
    offsets = []
    scanned_pages = []
    embedded_images = []
    raw_sections = []
    sub_headings = []
    task_headings = []

    for idx in range(page_count):
        p_no = idx + 1
        page = doc[idx]
        lines, ft_page = extract_clean_lines(page)
        page_lines_list.append(lines)

        if ft_page is not None:
            footer_map[p_no] = ft_page
            offsets.append(ft_page - p_no)

        joined_nonws = re.sub(r"\s+", "", "".join(lines))
        img_infos = page.get_image_info(xrefs=True)

        # 判断是否为纯扫描页（无有效文本层但含大图）
        is_scanned = len(joined_nonws) < 30 and len(img_infos) > 0
        if is_scanned:
            scanned_pages.append(p_no)
        else:
            # 非纯扫描页中检测非二维码大图（如粘贴的 Word 截图）
            non_qr_imgs = []
            for info in img_infos:
                r = fitz.Rect(info["bbox"])
                if r.width > 120 and r.height > 40:
                    non_qr_imgs.append({
                        "bbox": [round(r.x0, 1), round(r.y0, 1), round(r.x1, 1), round(r.y1, 1)],
                        "width": round(r.width, 1),
                        "height": round(r.height, 1),
                    })
            non_qr_imgs.sort(key=lambda it: it["bbox"][1])
            for img_i, it in enumerate(non_qr_imgs):
                embedded_images.append({
                    "page": p_no,
                    "footerPage": ft_page,
                    "imageIndex": img_i,
                    **it,
                })

        # 提取顶层章节、二级标题与课题标题
        for l_idx, ln in enumerate(lines):
            m_top = TOP_SECTION_RE.match(ln)
            if m_top:
                sec_num = parse_cn_or_int(m_top.group(1))
                # 避免误把正文句首（如“第1年”）或页眉识别为大章节，只收“第X部分/章”
                raw_sections.append({
                    "index": sec_num,
                    "title": ln,
                    "startPage": p_no,
                    "footerStart": ft_page,
                    "limitHint": None,
                })
                # 检查随后 3 行内是否有字数限制提示
                lookahead = "".join(lines[l_idx + 1 : l_idx + 4])
                m_lim = WORD_LIMIT_RE.search(lookahead)
                if m_lim:
                    raw_sections[-1]["limitHint"] = int(m_lim.group(1))
                continue

            if re.match(r"^课题\s*\d+\s*[：:]", ln):
                # 若标题折行，拼接下一短行
                full_t = ln
                if l_idx + 1 < len(lines) and len(lines[l_idx + 1]) <= 18 and not SUB_HEADING_RE.match(lines[l_idx + 1]):
                    if not re.match(r"^（[一二三四五六七八九十\d]+）", lines[l_idx + 1]):
                        full_t = ln + lines[l_idx + 1]
                task_headings.append({"page": p_no, "footerPage": ft_page, "title": full_t})
            elif SUB_HEADING_RE.match(ln) and len(ln) <= 45:
                lookahead = "".join(lines[l_idx + 1 : l_idx + 3])
                m_lim = WORD_LIMIT_RE.search(lookahead)
                sub_headings.append({
                    "page": p_no,
                    "footerPage": ft_page,
                    "title": ln,
                    "limitHint": int(m_lim.group(1)) if m_lim else None,
                })

    # 计算每个顶层章节的结束页与字数统计
    sections = []
    for i, sec in enumerate(raw_sections):
        start_p = sec["startPage"]
        end_p = raw_sections[i + 1]["startPage"] - 1 if i + 1 < len(raw_sections) else page_count
        # 末章节如遇大量扫描附件页，记录真实正文跨度
        sec_text = "\n".join(
            "\n".join(page_lines_list[p - 1])
            for p in range(start_p, end_p + 1)
            if p not in scanned_pages
        )
        cjk_count = len(CJK_RE.findall(sec_text))
        nonws_count = len(re.sub(r"\s+", "", sec_text))
        sections.append({
            **sec,
            "endPage": end_p,
            "footerEnd": footer_map.get(end_p),
            "cjkChars": cjk_count,
            "nonWsChars": nonws_count,
        })

    # 众数计算页脚偏移量
    footer_offset = None
    if offsets:
        footer_offset = max(set(offsets), key=offsets.count)

    doc.close()
    return {
        "sourceFile": os.path.abspath(pdf_path),
        "pageCount": page_count,
        "textPages": page_count - len(scanned_pages),
        "scannedPageCount": len(scanned_pages),
        "scannedPageRanges": compact_ranges(scanned_pages),
        "footerPageOffset": footer_offset,
        "sections": sections,
        "taskHeadings": task_headings,
        "subHeadings": sub_headings,
        "embeddedImages": embedded_images,
        "_pageLines": page_lines_list,
        "_footerMap": footer_map,
    }


def format_human_summary(info):
    out = []
    out.append(f"=== PDF 结构体检摘要: {os.path.basename(info['sourceFile'])} ===")
    out.append(
        f"总页数: {info['pageCount']} | 文本页: {info['textPages']} | 纯扫描页: {info['scannedPageCount']}"
        + (f" ({', '.join(info['scannedPageRanges'])})" if info["scannedPageRanges"] else "")
    )
    if info["footerPageOffset"] is not None:
        out.append(f"页脚页码偏移: 物理页码 {info['footerPageOffset']:+d} = 页脚页码")

    out.append("\n[顶层章节结构]")
    if not info["sections"]:
        out.append("  （未匹配到标准“第X部分/章”标题）")
    for s in info["sections"]:
        lim = f" | 模板字数限制: ≤{s['limitHint']}" if s["limitHint"] else ""
        ft = f" (页脚 P{s['footerStart']}-P{s['footerEnd']})" if s["footerStart"] else ""
        out.append(
            f"  - [{s['index']}] {s['title']} | PDF P{s['startPage']}-P{s['endPage']}{ft} | 中文 {s['cjkChars']} 字 / 非空白 {s['nonWsChars']} 字符{lim}"
        )

    if info["taskHeadings"]:
        out.append("\n[全文课题索引（供跨章节交叉核对）]")
        for t in info["taskHeadings"]:
            out.append(f"  - P{t['page']}: {t['title']}")

    if info["embeddedImages"]:
        out.append("\n[正文页嵌入式非二维码大图（排查截图粘贴文字）]")
        for im in info["embeddedImages"]:
            out.append(
                f"  - P{im['page']} (img#{im['imageIndex']}): {im['width']}x{im['height']}pt bbox={im['bbox']}"
            )
    else:
        out.append("\n[正文页嵌入式非二维码大图]: 无")

    return "\n".join(out)


def main():
    parser = argparse.ArgumentParser(description="通用 PDF 结构体检与按章节文本抽取工具")
    parser.add_argument("pdf", help="目标 PDF 文件路径")
    parser.add_argument("--summary", action="store_true", help="输出结构化摘要（默认模式）")
    parser.add_argument("--pages", help="导出指定物理页码范围的纯净文本，如 '6-8,46-55'")
    parser.add_argument("--sections", help="导出指定章节序号的纯净文本，如 '1,4,5'")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出体检结果")
    parser.add_argument("--out", help="将输出结果写入指定文件")
    args = parser.parse_args()

    if not os.path.isfile(args.pdf):
        sys.stderr.write(f"文件不存在: {args.pdf}\n")
        sys.exit(2)

    info = inspect_pdf(args.pdf)
    page_lines = info.pop("_pageLines")
    footer_map = info.pop("_footerMap")

    # 判断是否导出正文切片
    target_pages = []
    if args.pages:
        target_pages.extend(parse_page_spec(args.pages, info["pageCount"]))
    if args.sections:
        wanted = {int(x.strip()) for x in args.sections.split(",") if x.strip().isdigit()}
        for s in info["sections"]:
            if s["index"] in wanted:
                target_pages.extend(range(s["startPage"], s["endPage"] + 1))
    target_pages = sorted(set(target_pages))

    if target_pages:
        if args.json:
            payload = {
                "meta": {
                    "sourceFile": info["sourceFile"],
                    "pageCount": info["pageCount"],
                    "footerPageOffset": info["footerPageOffset"],
                    "selectedPages": target_pages,
                },
                "pages": [
                    {
                        "page": p,
                        "footerPage": footer_map.get(p),
                        "text": "\n".join(page_lines[p - 1]),
                    }
                    for p in target_pages
                ],
            }
            output = json.dumps(payload, ensure_ascii=False, indent=2)
        else:
            chunks = []
            for p in target_pages:
                ft = f"（页脚第{footer_map[p]}页）" if p in footer_map else ""
                chunks.append(f"========== PDF PAGE {p} {ft} ==========")
                chunks.append("\n".join(page_lines[p - 1]))
            output = "\n\n".join(chunks)
    else:
        if args.json:
            output = json.dumps(info, ensure_ascii=False, indent=2)
        else:
            output = format_human_summary(info)

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(output)
        print(f"已输出至: {args.out}")
    else:
        print(output)


if __name__ == "__main__":
    main()
