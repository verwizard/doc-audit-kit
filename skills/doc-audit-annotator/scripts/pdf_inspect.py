#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_inspect.py (doc-audit-kit v2.0)
通用 PDF 结构体检、按章节抽取与零依赖扫描件拼图工具

功能：
  1. 自动跳过目录页（TOC），识别顶层章节（支持“第X部分/章”及无此时自动降级“一、/1.”）起止页码、物理/页脚页码映射
  2. 精准绑定模板字数限制（遇到子标题即停止，杜绝父子错绑），同时输出总中文字数与估算纯正文字数
  3. 提取全文二级标题与课题/任务索引（供跨章节一致性交叉核对）
  4. 探测非二维码嵌入式图片（排查“Word 截图粘贴文字”）与纯扫描页区间
  5. 内置零新增依赖扫描件视觉加速：--render-scanned-sheets（3x3 带红底页码接触表）与 --render-pages（180DPI 高清切片）
"""

import argparse
import json
import math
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
    "十六": 16, "十七": 17, "十八": 18, "十九": 19, "二十": 20,
}

FOOTER_PATTERNS = [
    re.compile(r"第\s*(\d+)\s*页\s*/\s*共\s*\d+\s*页"),
    re.compile(r"^[-—–]\s*(\d+)\s*[-—–]$"),
    re.compile(r"^Page\s*(\d+)(?:\s*(?:/|of)\s*\d+)?$", re.IGNORECASE),
    re.compile(r"^(\d+)\s*/\s*\d+$"),
]
BARE_PAGE_NUM_RE = re.compile(r"^(\d{1,4})$")

TOP_SECTION_RE = re.compile(r"^第([一二三四五六七八九十\d]+)(部分|章)\s*(.*)$")
FALLBACK_CN_SECTION_RE = re.compile(r"^([一二三四五六七八九十]+)、\s*(.+)$")
FALLBACK_NUM_SECTION_RE = re.compile(r"^(\d+)\.\s+([^\d].+)$")
SUB_HEADING_RE = re.compile(
    r"^(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十\d]+）|\([一二三四五六七八九十\d]+\)|课题\s*\d+\s*[：:]|\d+\.\d+\s+\S)"
)
WORD_LIMIT_RE = re.compile(r"限\s*(\d+)\s*字以内")
TOC_TITLE_RE = re.compile(r"^目\s*录$")
TOC_LEADER_RE = re.compile(r"(?:…{2,}|\.{4,}|·{4,}|_{4,})\s*\d+\s*$")
TEMPLATE_PROMPT_RE = re.compile(
    r"^[（(](?:限\s*\d+\s*字|主要说明|包括但不限于|请按|请简要|须说明|说明[:：])"
)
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


def match_footer_page(txt, x0, x1, y0, w_page, h_page):
    if y0 <= h_page - 75:
        return None
    for pat in FOOTER_PATTERNS:
        m = pat.search(txt)
        if m:
            return int(m.group(1))
    m_bare = BARE_PAGE_NUM_RE.match(txt)
    if m_bare and y0 > h_page - 65:
        cx = (x0 + x1) / 2.0
        if abs(cx - w_page / 2.0) < w_page * 0.28:
            return int(m_bare.group(1))
    return None


def extract_clean_lines(page):
    """提取单页正文行，自动跳过超大斜向水印与多种格式页脚页码。"""
    rect = page.rect
    w_page = rect.width
    h_page = rect.height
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
            w = max(1.0, x1 - x0)
            h = max(1.0, y1 - y0)
            if w > 80 and h > 80 and len(txt) <= 20:
                continue
            ft = match_footer_page(txt, x0, x1, y0, w_page, h_page)
            if ft is not None:
                footer_page = ft
                continue
            lines.append((y0, x0, txt))

    lines.sort(key=lambda item: (round(item[0] / 3.0), item[1]))
    return [t for _, _, t in lines], footer_page


def is_toc_page(lines):
    """判断是否为目录页（避免把目录行误识别为 0 页章节）。"""
    if not lines:
        return False
    head_has_toc = any(TOC_TITLE_RE.match(ln) for ln in lines[:5])
    leader_hits = sum(1 for ln in lines if TOC_LEADER_RE.search(ln))
    if leader_hits >= 3:
        return True
    if head_has_toc and leader_hits >= 1:
        return True
    if head_has_toc and sum(1 for ln in lines if re.search(r"\s+\d{1,4}$", ln)) >= 3:
        return True
    return False


def find_heading_limit_hint(lines, l_idx, max_lookahead=3):
    """仅在当前标题自身或紧随其后、遇到下一子标题前查找“限X字以内”，杜绝父子错绑。"""
    m_self = WORD_LIMIT_RE.search(lines[l_idx])
    if m_self:
        return int(m_self.group(1))
    buf = []
    for k in range(1, max_lookahead + 1):
        if l_idx + k >= len(lines):
            break
        nxt = lines[l_idx + k]
        if TOP_SECTION_RE.match(nxt) or SUB_HEADING_RE.match(nxt):
            break
        buf.append(nxt)
    m_next = WORD_LIMIT_RE.search("".join(buf))
    return int(m_next.group(1)) if m_next else None


def estimate_prose_cjk(lines):
    """估算扣除模板提示语与短表头单元格后的纯正文字数。"""
    total = 0
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        if TEMPLATE_PROMPT_RE.match(s):
            continue
        cjk_n = len(CJK_RE.findall(s))
        # 短表头标签行（<=5 字且不含句末标点）不计入纯正文
        if cjk_n <= 5 and not re.search(r"[。！？；，]", s):
            continue
        total += cjk_n
    return total


def inspect_pdf(pdf_path):
    doc = fitz.open(pdf_path)
    page_count = len(doc)

    page_lines_list = []
    footer_map = {}
    offsets = []
    scanned_pages = []
    toc_pages = []
    embedded_images = []
    raw_sections = []
    fallback_cn_sections = []
    fallback_num_sections = []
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

        is_scanned = len(joined_nonws) < 30 and len(img_infos) > 0
        if is_scanned:
            scanned_pages.append(p_no)
            continue

        # 非纯扫描页检测非二维码大图（如粘贴的 Word 截图）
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

        # 跳过目录页
        if is_toc_page(lines):
            toc_pages.append(p_no)
            continue

        # 提取顶层章节、备用一级标题、二级标题与课题标题
        for l_idx, ln in enumerate(lines):
            m_top = TOP_SECTION_RE.match(ln)
            if m_top and len(ln) <= 60:
                sec_num = parse_cn_or_int(m_top.group(1))
                raw_sections.append({
                    "index": sec_num,
                    "title": ln,
                    "startPage": p_no,
                    "footerStart": ft_page,
                    "limitHint": find_heading_limit_hint(lines, l_idx, max_lookahead=3),
                })
                continue

            if re.match(r"^课题\s*\d+\s*[：:]", ln):
                full_t = ln
                if l_idx + 1 < len(lines) and len(lines[l_idx + 1]) <= 18 and not SUB_HEADING_RE.match(lines[l_idx + 1]):
                    if not re.match(r"^[（(][一二三四五六七八九十\d]+[）)]", lines[l_idx + 1]):
                        full_t = ln + lines[l_idx + 1]
                task_headings.append({"page": p_no, "footerPage": ft_page, "title": full_t})
                continue

            if SUB_HEADING_RE.match(ln) and len(ln) <= 48:
                sub_headings.append({
                    "page": p_no,
                    "footerPage": ft_page,
                    "title": ln,
                    "limitHint": find_heading_limit_hint(lines, l_idx, max_lookahead=2),
                })

            # 收集降级候选章节（仅当主正则未命中任何“第X部分/章”时启用）
            m_cn = FALLBACK_CN_SECTION_RE.match(ln)
            if m_cn and len(ln) <= 42 and not re.search(r"[。；！]$", ln):
                sec_num = parse_cn_or_int(m_cn.group(1))
                if sec_num is not None:
                    fallback_cn_sections.append({
                        "index": sec_num,
                        "title": ln,
                        "startPage": p_no,
                        "footerStart": ft_page,
                        "limitHint": find_heading_limit_hint(lines, l_idx, max_lookahead=2),
                    })
            else:
                m_num = FALLBACK_NUM_SECTION_RE.match(ln)
                if m_num and len(ln) <= 55 and not re.search(r"[。；！]$", ln):
                    sec_num = int(m_num.group(1))
                    if 1 <= sec_num <= 20:
                        fallback_num_sections.append({
                            "index": sec_num,
                            "title": ln,
                            "startPage": p_no,
                            "footerStart": ft_page,
                            "limitHint": find_heading_limit_hint(lines, l_idx, max_lookahead=2),
                        })

    section_mode = "standard"
    if not raw_sections:
        if fallback_cn_sections:
            raw_sections = fallback_cn_sections
            section_mode = "fallback-cn"
        elif fallback_num_sections:
            raw_sections = fallback_num_sections
            section_mode = "fallback-num"

    # 计算每个顶层章节的结束页与双口径字数统计
    scanned_set = set(scanned_pages)
    sections = []
    for i, sec in enumerate(raw_sections):
        start_p = sec["startPage"]
        end_p = raw_sections[i + 1]["startPage"] - 1 if i + 1 < len(raw_sections) else page_count
        if end_p < start_p:
            end_p = start_p
        sec_lines = []
        for p in range(start_p, end_p + 1):
            if p not in scanned_set:
                sec_lines.extend(page_lines_list[p - 1])
        sec_text = "\n".join(sec_lines)
        cjk_count = len(CJK_RE.findall(sec_text))
        prose_cjk_count = estimate_prose_cjk(sec_lines)
        nonws_count = len(re.sub(r"\s+", "", sec_text))
        sections.append({
            **sec,
            "endPage": end_p,
            "footerEnd": footer_map.get(end_p),
            "cjkChars": cjk_count,
            "proseCjkChars": prose_cjk_count,
            "nonWsChars": nonws_count,
        })

    footer_offset = None
    if offsets:
        footer_offset = max(set(offsets), key=offsets.count)

    doc.close()
    return {
        "sourceFile": os.path.abspath(pdf_path),
        "pageCount": page_count,
        "textPages": page_count - len(scanned_pages),
        "scannedPageCount": len(scanned_pages),
        "scannedPages": scanned_pages,
        "scannedPageRanges": compact_ranges(scanned_pages),
        "tocPages": toc_pages,
        "footerPageOffset": footer_offset,
        "sectionMode": section_mode,
        "sections": sections,
        "taskHeadings": task_headings,
        "subHeadings": sub_headings,
        "embeddedImages": embedded_images,
        "_pageLines": page_lines_list,
        "_footerMap": footer_map,
    }


def render_scanned_contact_sheets(pdf_path, scanned_pages, out_dir, cols=3, rows=3, dpi=90):
    """使用 PyMuPDF + Pillow 将纯扫描页拼成带高对比度红底页码标签的 3x3 接触表 PNG。"""
    if not scanned_pages:
        return []
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        sys.stderr.write("缺少 Pillow 依赖，无法生成扫描件接触表：pip install pillow\n")
        return []

    os.makedirs(out_dir, exist_ok=True)
    doc = fitz.open(pdf_path)
    per_sheet = max(1, cols * rows)
    total_sheets = int(math.ceil(len(scanned_pages) / float(per_sheet)))

    tile_w, tile_h = 460, 650
    margin, gap = 24, 18
    sheet_w = margin * 2 + cols * tile_w + (cols - 1) * gap
    sheet_h = margin * 2 + rows * tile_h + (rows - 1) * gap

    font = None
    for fp in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\arialbd.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ):
        if os.path.isfile(fp):
            try:
                font = ImageFont.truetype(fp, 24)
                break
            except Exception:
                pass
    if font is None:
        font = ImageFont.load_default()

    sheet_paths = []
    for s_idx in range(total_sheets):
        chunk = scanned_pages[s_idx * per_sheet : (s_idx + 1) * per_sheet]
        canvas = Image.new("RGB", (sheet_w, sheet_h), (242, 244, 248))
        draw = ImageDraw.Draw(canvas)

        for t_idx, p_no in enumerate(chunk):
            r_i = t_idx // cols
            c_i = t_idx % cols
            tx = margin + c_i * (tile_w + gap)
            ty = margin + r_i * (tile_h + gap)

            page = doc[p_no - 1]
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            img.thumbnail((tile_w - 4, tile_h - 4), Image.LANCZOS)

            draw.rectangle([tx, ty, tx + tile_w, ty + tile_h], fill=(255, 255, 255), outline=(180, 188, 198), width=2)
            ox = tx + (tile_w - img.width) // 2
            oy = ty + (tile_h - img.height) // 2
            canvas.paste(img, (ox, oy))

            label = f"P{p_no}"
            badge_w = max(84, len(label) * 18 + 20)
            draw.rectangle([tx + 6, ty + 6, tx + 6 + badge_w, ty + 42], fill=(210, 38, 30))
            draw.text((tx + 16, ty + 10), label, fill=(255, 255, 255), font=font)

        out_png = os.path.join(out_dir, f"sheet_{s_idx + 1:02d}_P{chunk[0]}-P{chunk[-1]}.png")
        canvas.save(out_png)
        sheet_paths.append(os.path.abspath(out_png))

    doc.close()
    return sheet_paths


def render_high_dpi_pages(pdf_path, pages, out_dir, dpi=180):
    os.makedirs(out_dir, exist_ok=True)
    doc = fitz.open(pdf_path)
    out_paths = []
    for p_no in pages:
        pix = doc[p_no - 1].get_pixmap(dpi=dpi, annots=True)
        out_png = os.path.join(out_dir, f"p{p_no}_{dpi}dpi.png")
        pix.save(out_png)
        out_paths.append(os.path.abspath(out_png))
    doc.close()
    return out_paths


def format_human_summary(info):
    out = []
    out.append(f"=== PDF 结构体检摘要: {os.path.basename(info['sourceFile'])} ===")
    out.append(
        f"总页数: {info['pageCount']} | 文本页: {info['textPages']} | 纯扫描页: {info['scannedPageCount']}"
        + (f" ({', '.join(info['scannedPageRanges'])})" if info["scannedPageRanges"] else "")
    )
    if info["tocPages"]:
        out.append(f"已跳过目录页 (TOC): {', '.join(f'P{p}' for p in info['tocPages'])}")
    if info["footerPageOffset"] is not None:
        out.append(f"页脚页码偏移: 物理页码 {info['footerPageOffset']:+d} = 页脚页码")

    out.append(f"\n[顶层章节结构]（识别模式: {info['sectionMode']}）")
    if not info["sections"]:
        out.append("  （未匹配到标准章节标题）")
    for s in info["sections"]:
        lim = f" | 模板字数限制: ≤{s['limitHint']}" if s["limitHint"] else ""
        ft = f" (页脚 P{s['footerStart']}-P{s['footerEnd']})" if s["footerStart"] else ""
        out.append(
            f"  - [{s['index']}] {s['title']} | PDF P{s['startPage']}-P{s['endPage']}{ft} "
            f"| 总中文 {s['cjkChars']} 字 / 估算纯正文 {s['proseCjkChars']} 字{lim}"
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

    if info.get("renderedScannedSheets"):
        out.append(f"\n[已生成扫描件接触表拼图]: {len(info['renderedScannedSheets'])} 张")
        for sp in info["renderedScannedSheets"]:
            out.append(f"  - {sp}")

    if info.get("renderedHighDpiPages"):
        out.append(f"\n[已生成高清切片图]: {len(info['renderedHighDpiPages'])} 张")
        for rp in info["renderedHighDpiPages"]:
            out.append(f"  - {rp}")

    return "\n".join(out)


def main():
    parser = argparse.ArgumentParser(description="通用 PDF 结构体检、按章节抽取与扫描件拼图工具")
    parser.add_argument("pdf", help="目标 PDF 文件路径")
    parser.add_argument("--summary", action="store_true", help="输出结构化摘要（默认模式）")
    parser.add_argument("--pages", help="导出指定物理页码范围的纯净文本，如 '6-8,46-55'")
    parser.add_argument("--sections", help="导出指定章节序号的纯净文本，如 '1,4,5'")
    parser.add_argument("--render-scanned-sheets", help="将纯扫描页自动拼为 3x3 接触表 PNG 输出到此目录")
    parser.add_argument("--sheet-cols", type=int, default=3, help="接触表列数（默认 3）")
    parser.add_argument("--sheet-rows", type=int, default=3, help="接触表行数（默认 3）")
    parser.add_argument("--sheet-dpi", type=int, default=90, help="接触表单页缩略图 DPI（默认 90）")
    parser.add_argument("--render-pages", help="将指定物理页码区间渲染为高清 PNG（如 '126-128'）")
    parser.add_argument("--render-dir", help="高清单页 PNG 输出目录（配合 --render-pages 使用）")
    parser.add_argument("--dpi", type=int, default=180, help="--render-pages 的渲染 DPI（默认 180）")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出体检结果")
    parser.add_argument("--out", help="将输出结果写入指定文件")
    args = parser.parse_args()

    if not os.path.isfile(args.pdf):
        sys.stderr.write(f"文件不存在: {args.pdf}\n")
        sys.exit(2)

    info = inspect_pdf(args.pdf)
    page_lines = info.pop("_pageLines")
    footer_map = info.pop("_footerMap")

    if args.render_scanned_sheets:
        info["renderedScannedSheets"] = render_scanned_contact_sheets(
            args.pdf,
            info["scannedPages"],
            args.render_scanned_sheets,
            cols=args.sheet_cols,
            rows=args.sheet_rows,
            dpi=args.sheet_dpi,
        )

    if args.render_pages:
        rp_list = parse_page_spec(args.render_pages, info["pageCount"])
        out_dir = args.render_dir or args.render_scanned_sheets or os.path.join(os.getcwd(), "rendered_pages")
        info["renderedHighDpiPages"] = render_high_dpi_pages(args.pdf, rp_list, out_dir, dpi=args.dpi)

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
