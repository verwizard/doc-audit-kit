#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_annotate.py
通用、数据驱动的 PDF 标黄与分级右侧旁注渲染引擎（doc-audit-kit 核心引擎）

特性：
  - 完全数据驱动：读取符合 findings.schema.json 的 JSON，零硬编码
  - 连续字符流精准定位：自动兼容中文跨行断词与同页重字上下文消歧（contextBefore/contextAfter）
  - 缺失字形安全净化：渲染前校验字体字形覆盖，彻底杜绝 □ 豆腐块
  - 三档视觉样式：default（正文统一标黄 + 分级右侧旁注卡片）、highlight-only（纯标黄）、severity-color（三色高亮）
  - 防覆盖保护：代码层强制禁止输出路径与输入路径相同
  - 视觉自检支持：--render-previews 自动渲染所有被标注页 PNG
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


YELLOW = (1.0, 0.92, 0.20)
RAIL_BG = (0.985, 0.985, 0.975)
RAIL_LINE = (0.85, 0.85, 0.85)
TEXT_DARK = (0.15, 0.15, 0.15)
FOOTER_PAGE_RE = re.compile(r"第\s*\d+\s*页\s*/\s*共\s*\d+\s*页")

SEVERITY_THEMES = {
    "CRITICAL": {
        "badge": "致命",
        "accent": (0.84, 0.19, 0.15),      # 警示红
        "title": (0.68, 0.11, 0.09),
        "card_bg": (1.0, 0.96, 0.955),
        "card_border": (0.90, 0.56, 0.54),
        "hl_color": (1.0, 0.44, 0.40),     # severity-color 模式下的正文高亮色
        "line_color": (0.84, 0.25, 0.20),
    },
    "HIGH": {
        "badge": "高危",
        "accent": (0.88, 0.52, 0.0),       # 琥珀橙
        "title": (0.58, 0.32, 0.0),
        "card_bg": (1.0, 0.985, 0.88),
        "card_border": (0.90, 0.74, 0.26),
        "hl_color": (1.0, 0.92, 0.20),
        "line_color": (0.88, 0.58, 0.0),
    },
    "INFO": {
        "badge": "提示",
        "accent": (0.45, 0.52, 0.60),      # 灰蓝
        "title": (0.28, 0.34, 0.42),
        "card_bg": (0.965, 0.975, 0.985),
        "card_border": (0.74, 0.78, 0.84),
        "hl_color": (0.54, 0.82, 1.0),
        "line_color": (0.48, 0.56, 0.64),
    },
}

DEFAULT_FONT_CANDIDATES = [
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
]

SPECIAL_GLYPH_MAP = {
    "↵": "[回车符]",
    "⏎": "[回车符]",
    "→": "->",
    "←": "<-",
    "↔": "<->",
    "\u00a0": " ",
    "\u200b": "",
    "\ufeff": "",
}

SOFT_PUNCT_MAP = str.maketrans({
    "（": "(", "）": ")",
    "，": ",", "。": ".",
    "：": ":", "；": ";",
    "“": '"', "”": '"',
    "‘": "'", "’": "'",
    "—": "-", "–": "-", "－": "-",
    "～": "~",
})


def find_cjk_font(explicit_path=None):
    if explicit_path:
        if os.path.isfile(explicit_path):
            return explicit_path
        raise FileNotFoundError(f"指定字体不存在: {explicit_path}")
    for p in DEFAULT_FONT_CANDIDATES:
        if os.path.isfile(p):
            return p
    raise FileNotFoundError("未找到可用的系统 CJK 字体，请通过 --font 指定 .ttf/.ttc 字体文件路径")


def sanitize_for_font(text, font_obj):
    if not text:
        return ""
    for k, v in SPECIAL_GLYPH_MAP.items():
        text = text.replace(k, v)
    out = []
    for ch in text:
        if ch in ("\n", "\r", "\t"):
            out.append(" ")
            continue
        if font_obj is not None and not font_obj.has_glyph(ord(ch)):
            # 常见数学/标点安全回退
            if ch == "≥":
                out.append(">=")
            elif ch == "≤":
                out.append("<=")
            elif ch == "—":
                out.append("-")
            else:
                out.append(" ")
        else:
            out.append(ch)
    return "".join(out)


def wrap_cn_text(text, max_units):
    lines = []
    buf = ""
    units = 0.0
    for ch in text:
        w = 0.56 if ord(ch) < 128 else 1.0
        if units + w > max_units and buf:
            lines.append(buf)
            buf = ch
            units = w
        else:
            buf += ch
            units += w
    if buf:
        lines.append(buf)
    return lines


def extract_page_char_stream(page):
    """提取单页连续字符流，返回 [(char, bbox_rect, line_uid), ...]（跳过斜向大水印与页脚页码）。"""
    h_page = page.rect.height
    raw = page.get_text("rawdict")
    stream = []
    line_uid = 0

    for b in raw.get("blocks", []):
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            lx0, ly0, lx1, ly1 = l["bbox"]
            lh = max(1.0, ly1 - ly0)
            line_chars = []
            for s in l.get("spans", []):
                for c in s.get("chars", []):
                    line_chars.append((c.get("c", ""), c["bbox"]))
            line_text = "".join(ch for ch, _ in line_chars).strip()
            if not line_text:
                continue
            # 跳过超大斜向水印
            if lh > 80 and len(line_text) <= 20:
                continue
            # 跳过底部页脚页码
            if ly0 > h_page - 70 and FOOTER_PAGE_RE.search(line_text):
                continue

            line_uid += 1
            for ch, bbox in line_chars:
                if not ch or ch.isspace():
                    continue
                stream.append((ch, fitz.Rect(bbox), line_uid))

    norm_str = "".join(item[0] for item in stream)
    return stream, norm_str


def locate_text_quads(stream, norm_str, quote, context_before="", context_after=""):
    """在连续字符流中定位 quote（支持跨行与上下文消歧），返回逐行 Quad 列表。"""
    q_norm = re.sub(r"\s+", "", quote or "")
    if not q_norm:
        return []

    def find_all(haystack, needle):
        positions = []
        start = 0
        while True:
            idx = haystack.find(needle, start)
            if idx == -1:
                break
            positions.append(idx)
            start = idx + 1
        return positions

    positions = find_all(norm_str, q_norm)
    use_soft = False
    if not positions:
        soft_hay = norm_str.translate(SOFT_PUNCT_MAP)
        soft_needle = q_norm.translate(SOFT_PUNCT_MAP)
        positions = find_all(soft_hay, soft_needle)
        use_soft = True

    if not positions:
        return []

    chosen = positions[0]
    if len(positions) > 1:
        cb = re.sub(r"\s+", "", context_before or "")
        ca = re.sub(r"\s+", "", context_after or "")
        hay = norm_str.translate(SOFT_PUNCT_MAP) if use_soft else norm_str
        if use_soft:
            cb = cb.translate(SOFT_PUNCT_MAP)
            ca = ca.translate(SOFT_PUNCT_MAP)

        best_score = -1
        for pos in positions:
            score = 0
            if cb:
                left_win = hay[max(0, pos - len(cb) - 6) : pos]
                # 越靠近 quote 的后缀匹配权重越高
                for k in range(1, min(len(cb), len(left_win)) + 1):
                    if left_win[-k] == cb[-k]:
                        score += 2
                    else:
                        break
                if cb in left_win:
                    score += len(cb) * 3
            if ca:
                right_win = hay[pos + len(q_norm) : pos + len(q_norm) + len(ca) + 6]
                for k in range(min(len(ca), len(right_win))):
                    if right_win[k] == ca[k]:
                        score += 2
                    else:
                        break
                if ca in right_win:
                    score += len(ca) * 3
            if score > best_score:
                best_score = score
                chosen = pos

    # 按行号归并字符矩形为紧致 Quad
    matched_slice = stream[chosen : chosen + len(q_norm)]
    line_groups = []
    cur_uid = None
    cur_rect = None
    for _, rect, l_uid in matched_slice:
        if l_uid != cur_uid:
            if cur_rect is not None:
                line_groups.append(cur_rect)
            cur_uid = l_uid
            cur_rect = fitz.Rect(rect)
        else:
            cur_rect.include_rect(rect)
    if cur_rect is not None:
        line_groups.append(cur_rect)

    return [r.quad for r in line_groups]


def locate_image_rect(page, explicit_bbox=None, image_index=0):
    if explicit_bbox and len(explicit_bbox) == 4:
        return fitz.Rect(explicit_bbox)
    candidates = []
    for info in page.get_image_info(xrefs=True):
        r = fitz.Rect(info["bbox"])
        if r.width > 120 and r.height > 40:
            candidates.append(r)
    candidates.sort(key=lambda r: r.y0)
    if 0 <= image_index < len(candidates):
        return candidates[image_index]
    return None


def draw_margin_rail(doc, page_notes_map, font_path, font_obj, extra_width):
    font_name = "cjk_ui"
    for page_no, notes in sorted(page_notes_map.items()):
        page = doc[page_no - 1]
        orig_rect = page.rect
        orig_w = orig_rect.width
        orig_h = orig_rect.height

        new_rect = fitz.Rect(0, 0, orig_w + extra_width, orig_h)
        page.set_mediabox(new_rect)
        try:
            page.set_cropbox(new_rect)
        except Exception:
            pass

        rail_x = orig_w - 28.0
        card_x0 = rail_x + 10.0
        card_x1 = new_rect.width - 12.0

        # 绘制右侧批注栏底色、分隔线与栏头
        s_bg = page.new_shape()
        s_bg.draw_rect(fitz.Rect(rail_x, 0, new_rect.width, orig_h))
        s_bg.finish(color=None, fill=RAIL_BG)
        s_bg.draw_line(fitz.Point(rail_x, 34), fitz.Point(rail_x, orig_h - 34))
        s_bg.finish(color=RAIL_LINE, width=0.8)
        s_bg.commit()

        page.insert_text(
            fitz.Point(card_x0 + 2, 48),
            "审校标黄原因简注（红=致命 橙=高危 灰=提示）",
            fontsize=7.6,
            fontname=font_name,
            fontfile=font_path,
            color=(0.42, 0.42, 0.42),
        )

        notes.sort(key=lambda n: n["y_mid"])
        min_y = 60.0
        max_y = orig_h - 30.0
        gap = 7.5
        max_chars = max(16.0, (card_x1 - card_x0 - 16.0) / 8.0)

        for n in notes:
            theme = SEVERITY_THEMES.get(n["severity"], SEVERITY_THEMES["HIGH"])
            raw_title = f"[{n['id']}][{theme['badge']}] {n['short_title']}"
            safe_title = sanitize_for_font(raw_title, font_obj)
            safe_reason = sanitize_for_font(n["brief_reason"], font_obj)
            title_lines = wrap_cn_text(safe_title, max_chars - 0.5)
            body_lines = wrap_cn_text(safe_reason, max_chars + 0.5)
            n["theme"] = theme
            n["title_lines"] = title_lines
            n["body_lines"] = body_lines
            n["height"] = len(title_lines) * 11.2 + len(body_lines) * 10.8 + 11.0
            n["y0"] = max(min_y, n["y_mid"] - n["height"] / 2.0)

        # 向下推开重叠
        for i in range(len(notes)):
            if i == 0:
                notes[i]["y0"] = max(min_y, notes[i]["y0"])
            else:
                prev_end = notes[i - 1]["y0"] + notes[i - 1]["height"] + gap
                if notes[i]["y0"] < prev_end:
                    notes[i]["y0"] = prev_end

        # 若超出底边则整体向上回推
        if notes:
            overflow = (notes[-1]["y0"] + notes[-1]["height"]) - max_y
            if overflow > 0:
                notes[-1]["y0"] -= overflow
                for i in range(len(notes) - 2, -1, -1):
                    limit = notes[i + 1]["y0"] - gap - notes[i]["height"]
                    if notes[i]["y0"] > limit:
                        notes[i]["y0"] = limit
                if notes[0]["y0"] < min_y:
                    shift = min_y - notes[0]["y0"]
                    for n in notes:
                        n["y0"] += shift

        for n in notes:
            theme = n["theme"]
            y0 = n["y0"]
            y1 = y0 + n["height"]
            card_rect = fitz.Rect(card_x0, y0, card_x1, y1)
            card_mid_y = (y0 + y1) / 2.0

            s = page.new_shape()
            s.draw_rect(card_rect)
            s.finish(color=theme["card_border"], fill=theme["card_bg"], width=0.75)
            # 左侧严重度色条
            s.draw_rect(fitz.Rect(card_x0, y0, card_x0 + 3.5, y1))
            s.finish(color=None, fill=theme["accent"])

            # 虚线引导线
            hx = min(n["x_right"] + 2.0, rail_x - 6.0)
            hy = n["y_mid"]
            s.draw_circle(fitz.Point(hx, hy), 1.7)
            s.finish(color=theme["line_color"], fill=theme["line_color"])
            s.draw_polyline([
                fitz.Point(hx, hy),
                fitz.Point(rail_x - 2.0, hy),
                fitz.Point(rail_x + 4.0, card_mid_y),
                fitz.Point(card_x0, card_mid_y),
            ])
            s.finish(color=theme["line_color"], width=0.75, dashes="[2 2] 0")
            s.commit()

            cur_y = y0 + 11.2
            for tl in n["title_lines"]:
                page.insert_text(
                    fitz.Point(card_x0 + 7.5, cur_y),
                    tl,
                    fontsize=8.0,
                    fontname=font_name,
                    fontfile=font_path,
                    color=theme["title"],
                )
                cur_y += 11.2
            cur_y += 0.6
            for bl in n["body_lines"]:
                page.insert_text(
                    fitz.Point(card_x0 + 7.5, cur_y),
                    bl,
                    fontsize=7.6,
                    fontname=font_name,
                    fontfile=font_path,
                    color=TEXT_DARK,
                )
                cur_y += 10.8


def main():
    parser = argparse.ArgumentParser(description="通用 PDF 标黄与分级右侧旁注渲染引擎")
    parser.add_argument("input", help="原始 PDF 文件路径（只读，绝不修改）")
    parser.add_argument("output", help="标注版 PDF 输出路径（必须与输入路径不同）")
    parser.add_argument("--findings", required=True, help="符合 findings.schema.json 的 JSON 文件路径")
    parser.add_argument(
        "--style",
        choices=["default", "highlight-only", "severity-color"],
        default="default",
        help="视觉样式：default=统一标黄+分级旁注卡片；highlight-only=纯标黄无旁注；severity-color=按严重度三色高亮+卡片",
    )
    parser.add_argument("--no-popups", action="store_true", help="不写入 PDF 弹窗批注（常与 highlight-only 联用）")
    parser.add_argument("--extra-width", type=float, default=185.0, help="右侧批注栏扩展宽度（默认 185pt）")
    parser.add_argument("--font", help="显式指定 CJK 字体路径（默认自动检测系统字体）")
    parser.add_argument("--render-previews", help="将所有被标注页渲染为 PNG 预览图输出到此目录")
    parser.add_argument("--preview-dpi", type=int, default=140, help="预览图 DPI（默认 140）")
    parser.add_argument("--allow-partial", action="store_true", help="存在未匹配条目时仍返回退出码 0")
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        sys.stderr.write(f"错误：源 PDF 不存在：{args.input}\n")
        sys.exit(2)

    if os.path.abspath(args.input).lower() == os.path.abspath(args.output).lower():
        sys.stderr.write("安全拦截：禁止覆盖原始 PDF 文件，请指定不同的输出路径！\n")
        sys.exit(2)

    with open(args.findings, "r", encoding="utf-8-sig") as f:
        data = json.load(f)
    findings = data.get("findings", [])

    need_rail = args.style in ("default", "severity-color")
    font_path = None
    font_obj = None
    if need_rail:
        font_path = find_cjk_font(args.font)
        font_obj = fitz.Font(fontfile=font_path)

    doc = fitz.open(args.input)
    page_stream_cache = {}
    page_notes_map = {}
    touched_pages = set()
    matched_ids = []
    unmatched = []

    for item in findings:
        fid = str(item.get("id", "?"))
        page_no = int(item.get("page", 0))
        severity = str(item.get("severity", "HIGH")).upper()
        if severity not in SEVERITY_THEMES:
            severity = "HIGH"
        theme = SEVERITY_THEMES[severity]
        target_type = item.get("targetType", "text")
        short_title = item.get("shortTitle", "审校问题")
        brief_reason = item.get("briefReason", "")
        detail_comment = item.get("detailComment") or brief_reason

        if page_no < 1 or page_no > len(doc):
            unmatched.append({"id": fid, "page": page_no, "reason": "页码超出范围"})
            continue

        page = doc[page_no - 1]
        hl_color = theme["hl_color"] if args.style == "severity-color" else YELLOW
        popup_title = f"[{fid}][{theme['badge']}] {short_title}"

        if target_type == "text":
            if page_no not in page_stream_cache:
                page_stream_cache[page_no] = extract_page_char_stream(page)
            stream, norm_str = page_stream_cache[page_no]
            quads = locate_text_quads(
                stream,
                norm_str,
                item.get("quote", ""),
                item.get("contextBefore", ""),
                item.get("contextAfter", ""),
            )
            if not quads:
                unmatched.append({"id": fid, "page": page_no, "reason": f"未在 P{page_no} 匹配到原文"})
                continue

            annot = page.add_highlight_annot(quads)
            annot.set_colors(stroke=hl_color)
            annot.set_opacity(0.45)
            if not args.no_popups:
                annot.set_info(title=popup_title, content=detail_comment)
            annot.update()

            rects = [q.rect for q in quads]
            y_mid = (min(r.y0 for r in rects) + max(r.y1 for r in rects)) / 2.0
            x_right = max(r.x1 for r in rects)

        elif target_type == "image_region":
            rect = locate_image_rect(page, item.get("bbox"), int(item.get("imageIndex", 0)))
            if rect is None:
                unmatched.append({"id": fid, "page": page_no, "reason": f"未在 P{page_no} 找到目标非二维码图片"})
                continue

            r_annot = page.add_rect_annot(rect)
            r_annot.set_colors(stroke=theme["accent"], fill=hl_color)
            r_annot.set_border(width=1.5)
            r_annot.set_opacity(0.28)
            if not args.no_popups:
                r_annot.set_info(title=popup_title, content=detail_comment)
            r_annot.update()

            y_mid = (rect.y0 + rect.y1) / 2.0
            x_right = rect.x1

        elif target_type == "page_banner":
            rect = fitz.Rect(page.rect.width - 140, 42, page.rect.width - 42, 56)
            r_annot = page.add_rect_annot(rect)
            r_annot.set_colors(stroke=theme["accent"], fill=hl_color)
            r_annot.set_border(width=1.0)
            r_annot.set_opacity(0.35)
            if not args.no_popups:
                r_annot.set_info(title=popup_title, content=detail_comment)
            r_annot.update()
            y_mid = 49.0
            x_right = rect.x1

        else:
            unmatched.append({"id": fid, "page": page_no, "reason": f"未知 targetType: {target_type}"})
            continue

        matched_ids.append(fid)
        touched_pages.add(page_no)
        if need_rail:
            page_notes_map.setdefault(page_no, []).append({
                "id": fid,
                "severity": severity,
                "short_title": short_title,
                "brief_reason": brief_reason,
                "y_mid": y_mid,
                "x_right": x_right,
            })

    if need_rail and page_notes_map:
        draw_margin_rail(doc, page_notes_map, font_path, font_obj, args.extra_width)
        try:
            doc.subset_fonts()
        except Exception:
            pass

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    doc.save(args.output, garbage=4, deflate=True)
    doc.close()

    preview_images = []
    if args.render_previews and touched_pages:
        os.makedirs(args.render_previews, exist_ok=True)
        doc2 = fitz.open(args.output)
        for p in sorted(touched_pages):
            pix = doc2[p - 1].get_pixmap(dpi=args.preview_dpi, annots=True)
            out_png = os.path.join(args.render_previews, f"p{p}.png")
            pix.save(out_png)
            preview_images.append(os.path.abspath(out_png))
        doc2.close()

    result = {
        "inputPdf": os.path.abspath(args.input),
        "outputPdf": os.path.abspath(args.output),
        "style": args.style,
        "totalFindings": len(findings),
        "matchedCount": len(matched_ids),
        "unmatchedCount": len(unmatched),
        "unmatched": unmatched,
        "annotatedPages": sorted(touched_pages),
        "previewImages": preview_images,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))

    if unmatched and not args.allow_partial:
        sys.exit(1)


if __name__ == "__main__":
    main()
