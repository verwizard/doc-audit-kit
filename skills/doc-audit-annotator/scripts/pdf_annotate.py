#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_annotate.py (doc-audit-kit v2.0)
通用、数据驱动的 PDF 标黄与分级右侧旁注渲染引擎

特性：
  - Schema v1.1 前置校验：渲染前通过 _schema_check 校验 findings.json
  - 连续字符流精准定位：兼容中文跨行断词、上下文消歧与跨页断句自动双向标黄
  - 旋转页与非零原点兼容：自动归一化 page.rotation != 0 并保留原始 MediaBox 原点，杜绝内容裁切
  - 三级自适应防溢出排版：基于真实字体宽度测量折行，超高密度页自动压缩间距/字号/双列，保证零底边裁切
  - 宽表格柔化引导线 & 智能避让二维码的 page_banner 文字徽章
  - 防覆盖保护：代码层强制禁止输出路径与输入路径相同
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

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

try:
    import fitz
except ImportError:
    sys.stderr.write("缺少 PyMuPDF 依赖，请先安装：pip install pymupdf\n")
    sys.exit(2)

from _schema_check import FindingsValidationError, load_and_validate_findings


YELLOW = (1.0, 0.92, 0.20)
RAIL_BG = (0.985, 0.985, 0.975)
RAIL_LINE = (0.85, 0.85, 0.85)
TEXT_DARK = (0.15, 0.15, 0.15)
FOOTER_PAGE_RE = re.compile(
    r"^(?:第\s*\d+\s*页\s*/\s*共\s*\d+\s*页|[-—–]\s*\d+\s*[-—–]|Page\s*\d+(?:\s*/\s*\d+)?|\d+\s*/\s*\d+)$",
    re.IGNORECASE,
)

SEVERITY_THEMES = {
    "CRITICAL": {
        "badge": "致命",
        "accent": (0.84, 0.19, 0.15),
        "title": (0.68, 0.11, 0.09),
        "card_bg": (1.0, 0.96, 0.955),
        "card_border": (0.90, 0.56, 0.54),
        "hl_color": (1.0, 0.44, 0.40),
        "line_color": (0.84, 0.25, 0.20),
    },
    "HIGH": {
        "badge": "高危",
        "accent": (0.88, 0.52, 0.0),
        "title": (0.58, 0.32, 0.0),
        "card_bg": (1.0, 0.985, 0.88),
        "card_border": (0.90, 0.74, 0.26),
        "hl_color": (1.0, 0.92, 0.20),
        "line_color": (0.88, 0.58, 0.0),
    },
    "INFO": {
        "badge": "提示",
        "accent": (0.45, 0.52, 0.60),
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
    "\u200b": "[ZWSP]",
    "\u200c": "[ZWNJ]",
    "\u200d": "[ZWJ]",
    "\u202f": " ",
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


def wrap_text_exact(text, font_obj, fontsize, max_width_pt):
    """基于真实字形宽度精确折行，杜绝中英混排卡片溢出。"""
    if not text:
        return []
    lines = []
    buf = ""
    for ch in text:
        cand = buf + ch
        if font_obj is not None:
            w = font_obj.text_length(cand, fontsize=fontsize)
        else:
            w = sum(fontsize * (0.56 if ord(c) < 128 else 1.0) for c in cand)
        if w > max_width_pt and buf:
            lines.append(buf)
            buf = ch
        else:
            buf = cand
    if buf:
        lines.append(buf)
    return lines


def normalize_page_rotation(page):
    """若页面含旋转角度，先归一化到 0° 正立坐标系，避免扩展 MediaBox 后坐标错位。"""
    if page.rotation != 0:
        if hasattr(page, "remove_rotation"):
            page.remove_rotation()
        else:
            page.set_rotation(0)
    if hasattr(page, "wrap_contents"):
        try:
            page.wrap_contents()
        except Exception:
            pass


def extract_page_char_stream(page):
    """提取单页连续字符流，返回 (stream, norm_str, max_text_x1)。"""
    rect = page.rect
    raw = page.get_text("rawdict")
    stream = []
    line_uid = 0
    max_text_x1 = rect.x0

    for b in raw.get("blocks", []):
        if b.get("type") != 0:
            continue
        for l in b.get("lines", []):
            lx0, ly0, lx1, ly1 = l["bbox"]
            lw = max(1.0, lx1 - lx0)
            lh = max(1.0, ly1 - ly0)
            line_chars = []
            for s in l.get("spans", []):
                for c in s.get("chars", []):
                    line_chars.append((c.get("c", ""), c["bbox"]))
            line_text = "".join(ch for ch, _ in line_chars).strip()
            if not line_text:
                continue
            # 仅跳过超大斜向跨页水印（X/Y 双向跨度均 >80pt），避免误伤 90°/270° 旋转页竖排正文
            if lw > 80 and lh > 80 and len(line_text) <= 20:
                continue
            if ly0 > rect.y1 - 70 and FOOTER_PAGE_RE.match(line_text):
                continue

            if lx1 > max_text_x1 and lx1 <= rect.x1:
                max_text_x1 = lx1
            line_uid += 1
            for ch, bbox in line_chars:
                if not ch or ch.isspace():
                    continue
                stream.append((ch, fitz.Rect(bbox), line_uid))

    norm_str = "".join(item[0] for item in stream)
    return stream, norm_str, max_text_x1


def _rects_to_quads(matched_slice):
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


def locate_text_quads(stream, norm_str, quote, context_before="", context_after=""):
    """在单页连续字符流中定位 quote（支持跨行与上下文消歧），返回逐行 Quad 列表。"""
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

    return _rects_to_quads(stream[chosen : chosen + len(q_norm)])


def locate_cross_page_quads(stream1, norm1, stream2, norm2, quote):
    """在相邻两页接缝处匹配跨页断句，返回 (quads_page1, quads_page2)。"""
    q_norm = re.sub(r"\s+", "", quote or "")
    if len(q_norm) < 2 or not stream1 or not stream2:
        return [], []
    tail_len = min(len(stream1), max(len(q_norm) * 2, 160))
    head_len = min(len(stream2), max(len(q_norm) * 2, 160))
    s1_tail = stream1[-tail_len:]
    s2_head = stream2[:head_len]
    comb_norm = norm1[-tail_len:] + norm2[:head_len]

    idx = comb_norm.find(q_norm)
    if idx == -1:
        idx = comb_norm.translate(SOFT_PUNCT_MAP).find(q_norm.translate(SOFT_PUNCT_MAP))
    if idx == -1:
        return [], []
    end = idx + len(q_norm)
    if not (idx < tail_len < end):
        return [], []
    q1 = _rects_to_quads(s1_tail[idx:tail_len])
    q2 = _rects_to_quads(s2_head[0 : end - tail_len])
    return q1, q2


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


def place_page_banner_rect(page, badge_w=138.0, badge_h=17.0):
    """在页面右上角放置警示徽章，自动避让二维码或页眉大图。"""
    rect = page.rect
    x1 = rect.x1 - 36.0
    x0 = max(rect.x0 + 36.0, x1 - badge_w)
    y0 = rect.y0 + 26.0

    obstacles = []
    for info in page.get_image_info(xrefs=True):
        r = fitz.Rect(info["bbox"])
        if r.y0 < rect.y0 + 140.0 and r.x1 > rect.x1 - 220.0:
            obstacles.append(r)

    cand = fitz.Rect(x0, y0, x1, y0 + badge_h)
    for _ in range(4):
        hit = [ob for ob in obstacles if cand.intersects(ob)]
        if not hit:
            break
        # 优先向左避开右上角二维码；若太窄则向下挪动
        min_ob_x0 = min(ob.x0 for ob in hit)
        if min_ob_x0 - 8.0 - badge_w >= rect.x0 + 36.0:
            cand = fitz.Rect(min_ob_x0 - 8.0 - badge_w, cand.y0, min_ob_x0 - 8.0, cand.y1)
        else:
            max_ob_y1 = max(ob.y1 for ob in hit)
            cand = fitz.Rect(x0, max_ob_y1 + 6.0, x1, max_ob_y1 + 6.0 + badge_h)
    return cand


def _measure_cards(notes, font_obj, card_width, title_fs, body_fs, pad):
    title_lh = title_fs * 1.38
    body_lh = body_fs * 1.40
    inner_w = max(60.0, card_width - 13.0)
    total_h = 0.0
    measured = []
    for n in notes:
        theme = SEVERITY_THEMES.get(n["severity"], SEVERITY_THEMES["HIGH"])
        raw_title = f"[{n['id']}][{theme['badge']}] {n['short_title']}"
        safe_title = sanitize_for_font(raw_title, font_obj)
        safe_reason = sanitize_for_font(n["brief_reason"], font_obj)
        t_lines = wrap_text_exact(safe_title, font_obj, title_fs, inner_w)
        b_lines = wrap_text_exact(safe_reason, font_obj, body_fs, inner_w)
        h = len(t_lines) * title_lh + len(b_lines) * body_lh + pad
        measured.append({
            **n,
            "theme": theme,
            "title_lines": t_lines,
            "body_lines": b_lines,
            "height": h,
            "title_fs": title_fs,
            "body_fs": body_fs,
            "title_lh": title_lh,
            "body_lh": body_lh,
        })
        total_h += h
    return measured, total_h


def _stack_column(col_notes, min_y, max_y, gap):
    for n in col_notes:
        n["y0"] = max(min_y, n["y_mid"] - n["height"] / 2.0)
    for i in range(len(col_notes)):
        if i == 0:
            col_notes[i]["y0"] = max(min_y, col_notes[i]["y0"])
        else:
            prev_end = col_notes[i - 1]["y0"] + col_notes[i - 1]["height"] + gap
            if col_notes[i]["y0"] < prev_end:
                col_notes[i]["y0"] = prev_end
    if col_notes:
        overflow = (col_notes[-1]["y0"] + col_notes[-1]["height"]) - max_y
        if overflow > 0:
            col_notes[-1]["y0"] -= overflow
            for i in range(len(col_notes) - 2, -1, -1):
                limit = col_notes[i + 1]["y0"] - gap - col_notes[i]["height"]
                if col_notes[i]["y0"] > limit:
                    col_notes[i]["y0"] = limit
            if col_notes[0]["y0"] < min_y:
                shift = min_y - col_notes[0]["y0"]
                for n in col_notes:
                    n["y0"] += shift


def draw_margin_rail(doc, page_notes_map, page_max_x1_map, font_path, font_obj, base_extra_width):
    font_name = "cjk_ui"
    overflow_clipped = 0

    for page_no, raw_notes in sorted(page_notes_map.items()):
        page = doc[page_no - 1]
        orig_rect = page.rect
        orig_x0, orig_y0, orig_x1, orig_y1 = orig_rect.x0, orig_rect.y0, orig_rect.x1, orig_rect.y1
        min_y = orig_y0 + 58.0
        max_y = orig_y1 - 16.0
        avail_h = max(120.0, max_y - min_y)

        # 智能确定批注栏左边界：标准留白保持 orig_x1 - 28，窄边距页面不覆盖正文
        max_tx1 = page_max_x1_map.get(page_no, orig_x0)
        rail_x = max(orig_x1 - 28.0, min(orig_x1 + 2.0, max_tx1 + 8.0))

        notes_sorted = sorted(raw_notes, key=lambda n: n["y_mid"])

        # 三级自适应防溢出排版选择
        layout_tiers = [
            # (cols, extra_w, title_fs, body_fs, gap, pad)
            (1, base_extra_width, 8.0, 7.6, 7.5, 10.5),
            (1, base_extra_width, 8.0, 7.6, 4.0, 8.0),
            (1, base_extra_width + 42.0, 6.9, 6.5, 3.5, 7.0),
            (2, max(base_extra_width * 1.85, 330.0), 6.8, 6.4, 3.5, 7.0),
        ]

        chosen = None
        for cols, eff_extra_w, t_fs, b_fs, gap, pad in layout_tiers:
            new_x1 = orig_x1 + eff_extra_w
            rail_inner_x0 = rail_x + 10.0
            rail_inner_x1 = new_x1 - 10.0
            col_gap = 8.0
            col_w = (rail_inner_x1 - rail_inner_x0 - (cols - 1) * col_gap) / cols
            measured, total_h = _measure_cards(notes_sorted, font_obj, col_w, t_fs, b_fs, pad)
            if cols == 1:
                needed = total_h + max(0, len(measured) - 1) * gap
                if needed <= avail_h or (cols == layout_tiers[-1][0]):
                    chosen = (cols, eff_extra_w, gap, col_w, col_gap, [measured])
                    if needed <= avail_h:
                        break
            else:
                # 均分到左右两列（保持纵坐标自然顺序）
                half = (len(measured) + 1) // 2
                c1, c2 = measured[:half], measured[half:]
                chosen = (cols, eff_extra_w, gap, col_w, col_gap, [c1, c2])
                break

        cols, eff_extra_w, gap, col_w, col_gap, columns = chosen
        new_rect = fitz.Rect(orig_x0, orig_y0, orig_x1 + eff_extra_w, orig_y1)
        page.set_mediabox(new_rect)
        try:
            page.set_cropbox(new_rect)
        except Exception:
            pass

        rail_inner_x0 = rail_x + 10.0

        s_bg = page.new_shape()
        s_bg.draw_rect(fitz.Rect(rail_x, orig_y0, new_rect.x1, orig_y1))
        s_bg.finish(color=None, fill=RAIL_BG)
        s_bg.draw_line(fitz.Point(rail_x, orig_y0 + 32), fitz.Point(rail_x, orig_y1 - 24))
        s_bg.finish(color=RAIL_LINE, width=0.8)
        s_bg.commit()

        page.insert_text(
            fitz.Point(rail_inner_x0 + 2, orig_y0 + 46),
            "审校标黄原因简注（红=致命 橙=高危 灰=提示）",
            fontsize=7.5,
            fontname=font_name,
            fontfile=font_path,
            color=(0.42, 0.42, 0.42),
        )

        for col_idx, col_notes in enumerate(columns):
            _stack_column(col_notes, min_y, max_y, gap)
            card_x0 = rail_inner_x0 + col_idx * (col_w + col_gap)
            card_x1 = card_x0 + col_w

            for n in col_notes:
                theme = n["theme"]
                y0 = n["y0"]
                y1 = y0 + n["height"]
                if y1 > orig_y1 - 4.0:
                    overflow_clipped += 1
                card_rect = fitz.Rect(card_x0, y0, card_x1, y1)
                card_mid_y = (y0 + y1) / 2.0

                s = page.new_shape()
                s.draw_rect(card_rect)
                s.finish(color=theme["card_border"], fill=theme["card_bg"], width=0.75)
                s.draw_rect(fitz.Rect(card_x0, y0, card_x0 + 3.5, y1))
                s.finish(color=None, fill=theme["accent"])

                # 引导线：宽表格远距标黄时沿下边缘柔化引出，减少视觉遮挡
                hx = min(n["x_right"] + 2.0, rail_x - 6.0)
                wide_cross = (rail_x - hx) > 160.0
                hy = (n["y_bottom"] + 1.2) if wide_cross else n["y_mid"]
                line_op = 0.42 if wide_cross else 0.90
                line_w = 0.65 if wide_cross else 0.75

                s.draw_circle(fitz.Point(hx, hy), 1.6)
                s.finish(color=theme["line_color"], fill=theme["line_color"], fill_opacity=line_op, stroke_opacity=line_op)

                if col_idx == 0:
                    pts = [
                        fitz.Point(hx, hy),
                        fitz.Point(rail_x - 2.0, hy),
                        fitz.Point(rail_x + 4.0, card_mid_y),
                        fitz.Point(card_x0, card_mid_y),
                    ]
                else:
                    pts = [
                        fitz.Point(hx, hy),
                        fitz.Point(rail_x - 2.0, hy),
                        fitz.Point(card_x0 - 4.0, card_mid_y),
                        fitz.Point(card_x0, card_mid_y),
                    ]
                s.draw_polyline(pts)
                s.finish(color=theme["line_color"], width=line_w, dashes="[2 2] 0", stroke_opacity=line_op, closePath=False)
                s.commit()

                cur_y = y0 + n["title_lh"]
                for tl in n["title_lines"]:
                    page.insert_text(
                        fitz.Point(card_x0 + 7.2, cur_y),
                        tl,
                        fontsize=n["title_fs"],
                        fontname=font_name,
                        fontfile=font_path,
                        color=theme["title"],
                    )
                    cur_y += n["title_lh"]
                cur_y += 0.4
                for bl in n["body_lines"]:
                    page.insert_text(
                        fitz.Point(card_x0 + 7.2, cur_y),
                        bl,
                        fontsize=n["body_fs"],
                        fontname=font_name,
                        fontfile=font_path,
                        color=TEXT_DARK,
                    )
                    cur_y += n["body_lh"]

    return overflow_clipped


def main():
    parser = argparse.ArgumentParser(description="通用 PDF 标黄与分级右侧旁注渲染引擎 (v2.0)")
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
    parser.add_argument("--extra-width", type=float, default=185.0, help="右侧批注栏基础扩展宽度（默认 185pt）")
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

    try:
        data = load_and_validate_findings(args.findings, mode="pdf")
    except (FindingsValidationError, json.JSONDecodeError, OSError) as exc:
        sys.stderr.write(f"输入 findings.json 异常：\n{exc}\n")
        sys.exit(2)

    findings = data.get("findings", [])

    need_rail = args.style in ("default", "severity-color")
    font_path = None
    font_obj = None
    # page_banner 也可能需要字体来写徽章文字
    need_font = need_rail or any(it.get("targetType") == "page_banner" for it in findings)
    if need_font:
        font_path = find_cjk_font(args.font)
        font_obj = fitz.Font(fontfile=font_path)

    doc = fitz.open(args.input)
    normalized_pages = set()
    page_stream_cache = {}
    page_max_x1_map = {}
    page_notes_map = {}
    touched_pages = set()
    matched_ids = []
    cross_page_ids = []
    unmatched = []

    def get_page_stream(p_no):
        if p_no not in normalized_pages:
            normalize_page_rotation(doc[p_no - 1])
            normalized_pages.add(p_no)
        if p_no not in page_stream_cache:
            stream, norm_str, max_tx1 = extract_page_char_stream(doc[p_no - 1])
            page_stream_cache[p_no] = (stream, norm_str)
            page_max_x1_map[p_no] = max_tx1
        return page_stream_cache[p_no]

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

        if page_no not in normalized_pages:
            normalize_page_rotation(doc[page_no - 1])
            normalized_pages.add(page_no)

        page = doc[page_no - 1]
        hl_color = theme["hl_color"] if args.style == "severity-color" else YELLOW
        popup_title = f"[{fid}][{theme['badge']}] {short_title}"

        if target_type in ("text", "table_cell"):
            stream, norm_str = get_page_stream(page_no)
            quads = locate_text_quads(
                stream,
                norm_str,
                item.get("quote", ""),
                item.get("contextBefore", ""),
                item.get("contextAfter", ""),
            )
            cross_quads_next = []
            if not quads and page_no < len(doc):
                stream_next, norm_next = get_page_stream(page_no + 1)
                quads, cross_quads_next = locate_cross_page_quads(
                    stream, norm_str, stream_next, norm_next, item.get("quote", "")
                )

            if not quads:
                unmatched.append({"id": fid, "page": page_no, "reason": f"未在 P{page_no}（含跨页接缝）匹配到原文"})
                continue

            annot = page.add_highlight_annot(quads)
            annot.set_colors(stroke=hl_color)
            annot.set_opacity(0.45)
            if not args.no_popups:
                annot.set_info(title=popup_title, content=detail_comment)
            annot.update()

            if cross_quads_next:
                next_page = doc[page_no]
                annot2 = next_page.add_highlight_annot(cross_quads_next)
                annot2.set_colors(stroke=hl_color)
                annot2.set_opacity(0.45)
                if not args.no_popups:
                    annot2.set_info(title=f"{popup_title}（续）", content=detail_comment)
                annot2.update()
                touched_pages.add(page_no + 1)
                cross_page_ids.append(fid)
                short_title = f"{short_title}（跨页）"

            rects = [q.rect for q in quads]
            y_mid = (min(r.y0 for r in rects) + max(r.y1 for r in rects)) / 2.0
            y_bottom = max(r.y1 for r in rects)
            x_right = max(r.x1 for r in rects)

        elif target_type == "image_region":
            get_page_stream(page_no)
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
            y_bottom = rect.y1
            x_right = rect.x1

        elif target_type in ("page_banner", "document_banner"):
            get_page_stream(page_no)
            badge_label = sanitize_for_font(f"[{fid}][{theme['badge']}] {short_title}", font_obj)
            if len(badge_label) > 22:
                badge_label = badge_label[:21] + "…"
            est_w = (font_obj.text_length(badge_label, fontsize=7.6) + 14.0) if font_obj else 138.0
            rect = place_page_banner_rect(page, badge_w=max(96.0, min(210.0, est_w)), badge_h=17.5)

            s_b = page.new_shape()
            s_b.draw_rect(rect)
            s_b.finish(color=theme["accent"], fill=theme["card_bg"], width=0.9)
            s_b.draw_rect(fitz.Rect(rect.x0, rect.y0, rect.x0 + 3.0, rect.y1))
            s_b.finish(color=None, fill=theme["accent"])
            s_b.commit()

            if font_path:
                page.insert_text(
                    fitz.Point(rect.x0 + 6.5, rect.y0 + 12.2),
                    badge_label,
                    fontsize=7.6,
                    fontname="cjk_ui",
                    fontfile=font_path,
                    color=theme["title"],
                )

            if not args.no_popups:
                r_annot = page.add_rect_annot(rect)
                r_annot.set_colors(stroke=theme["accent"])
                r_annot.set_opacity(0.01)
                r_annot.set_info(title=popup_title, content=detail_comment)
                r_annot.update()

            y_mid = (rect.y0 + rect.y1) / 2.0
            y_bottom = rect.y1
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
                "y_bottom": y_bottom,
                "x_right": x_right,
            })

    overflow_clipped = 0
    if need_rail and page_notes_map:
        overflow_clipped = draw_margin_rail(
            doc, page_notes_map, page_max_x1_map, font_path, font_obj, args.extra_width
        )

    if need_font:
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
        "crossPageCount": len(cross_page_ids),
        "unmatchedCount": len(unmatched),
        "overflowClippedCount": overflow_clipped,
        "unmatched": unmatched,
        "annotatedPages": sorted(touched_pages),
        "previewImages": preview_images,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))

    if unmatched and not args.allow_partial:
        sys.exit(1)


if __name__ == "__main__":
    main()
