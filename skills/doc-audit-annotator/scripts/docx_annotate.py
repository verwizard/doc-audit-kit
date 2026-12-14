#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_annotate.py (doc-audit-kit v2.0)
纯 ZIP + XML 无损 Word (.docx) 原生黄色高亮与批注气泡渲染引擎

特性：
  - 零 Office/LibreOffice 依赖：直接无损操作 OOXML，100% 保留原样式、表格、公式、页眉页脚与图片
  - 跨 <w:r> 连续字符流精准切分：自动兼容被 Word 拆碎在多个 Run 内的中英文短语，克隆原 <w:rPr> 格式
  - 严格跳过 Word 修订删除文本 (<w:del>)，绝不误标已删草稿
  - MS Word & WPS 双兼容标准原生批注 (word/comments.xml)，安全兼容文档既有批注不冲突
  - 防覆盖保护：代码层强制禁止输出路径与输入路径相同 (exit 2)
  - 内置往返完整性自检：写出后立即用 lxml + python-docx 回读校验结构与引用完整性
"""

import argparse
import copy
import datetime
import json
import os
import re
import sys
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

try:
    from lxml import etree as ET
except ImportError:
    sys.stderr.write("缺少 lxml 依赖，请先安装：pip install lxml 或 python-docx\n")
    sys.exit(2)

from _schema_check import FindingsValidationError, load_and_validate_findings


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
W = f"{{{W_NS}}}"
XML_SPACE = f"{{{XML_NS}}}space"

SEVERITY_META = {
    "CRITICAL": {"badge": "致命", "hl_color": "red"},
    "HIGH": {"badge": "高危", "hl_color": "yellow"},
    "INFO": {"badge": "提示", "hl_color": "cyan"},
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


def _has_blocked_ancestor(el, stop_el):
    blocked = {f"{W}del", f"{W}moveFrom", f"{W}p"}
    cur = el.getparent()
    while cur is not None and cur is not stop_el:
        if cur.tag in blocked:
            return True
        cur = cur.getparent()
    return False


def build_paragraph_char_stream(p_el):
    """提取单个 <w:p> 内所有可见非空白字符流，返回 (stream, norm_str)。
    stream 元素为 (char, run_el, t_el, char_idx_in_t)。
    """
    stream = []
    for t_el in p_el.iter(f"{W}t"):
        if _has_blocked_ancestor(t_el, p_el):
            continue
        run_el = t_el.getparent()
        if run_el is None or run_el.tag != f"{W}r":
            continue
        txt = t_el.text or ""
        for idx, ch in enumerate(txt):
            if ch.isspace():
                continue
            stream.append((ch, run_el, t_el, idx))
    norm_str = "".join(it[0] for it in stream)
    return stream, norm_str


def find_match_in_stream(norm_str, quote, context_before="", context_after=""):
    q_norm = re.sub(r"\s+", "", quote or "")
    if not q_norm or not norm_str:
        return None

    def find_all(hay, needle):
        res = []
        s = 0
        while True:
            i = hay.find(needle, s)
            if i == -1:
                break
            res.append(i)
            s = i + 1
        return res

    positions = find_all(norm_str, q_norm)
    use_soft = False
    if not positions:
        positions = find_all(norm_str.translate(SOFT_PUNCT_MAP), q_norm.translate(SOFT_PUNCT_MAP))
        use_soft = True
    if not positions:
        return None

    cb = re.sub(r"\s+", "", context_before or "")
    ca = re.sub(r"\s+", "", context_after or "")
    hay = norm_str.translate(SOFT_PUNCT_MAP) if use_soft else norm_str
    if use_soft:
        cb = cb.translate(SOFT_PUNCT_MAP)
        ca = ca.translate(SOFT_PUNCT_MAP)

    best_pos = positions[0]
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
            best_pos = pos
    return best_pos, best_pos + len(q_norm), best_score


def _clone_run_with_text(orig_run, text_str):
    new_r = ET.Element(f"{W}r")
    rpr = orig_run.find(f"{W}rPr")
    if rpr is not None:
        new_r.append(copy.deepcopy(rpr))
    new_t = ET.SubElement(new_r, f"{W}t")
    if text_str and (text_str[0].isspace() or text_str[-1].isspace()):
        new_t.set(XML_SPACE, "preserve")
    new_t.text = text_str
    return new_r


def _apply_highlight_to_run(run_el, hl_color):
    rpr = run_el.find(f"{W}rPr")
    if rpr is None:
        rpr = ET.Element(f"{W}rPr")
        run_el.insert(0, rpr)
    for old_hl in list(rpr.findall(f"{W}highlight")):
        rpr.remove(old_hl)
    hl_el = ET.SubElement(rpr, f"{W}highlight")
    hl_el.set(f"{W}val", hl_color)


def apply_highlight_and_comment_to_span(p_el, stream, start_idx, end_idx, hl_color, comment_id=None):
    """按字符偏移精确切分边界 <w:r>、写入 <w:highlight> 并插入批注锚点。"""
    matched_items = stream[start_idx:end_idx]
    if not matched_items:
        return False

    # 将每个涉及的 (run_el, t_el) 收集其需标黄的字符区间 [min_off, max_off]
    run_spans = []
    seen = {}
    for _, run_el, t_el, char_off in matched_items:
        key = id(run_el)
        if key not in seen:
            seen[key] = [run_el, t_el, char_off, char_off + 1]
            run_spans.append(seen[key])
        else:
            seen[key][2] = min(seen[key][2], char_off)
            seen[key][3] = max(seen[key][3], char_off + 1)

    highlighted_runs = []
    for run_el, t_el, s_off, e_off in run_spans:
        parent = run_el.getparent()
        if parent is None:
            continue
        # 仅当 run 内只有一个 <w:t> 时进行原地拆 Run（绝大多数 Word 文档场景）
        t_nodes = run_el.findall(f"{W}t")
        full_txt = t_el.text or ""
        if len(t_nodes) == 1 and (s_off > 0 or e_off < len(full_txt)):
            r_idx = list(parent).index(run_el)
            prefix = full_txt[:s_off]
            mid = full_txt[s_off:e_off]
            suffix = full_txt[e_off:]
            inserted = []
            if prefix:
                inserted.append(_clone_run_with_text(run_el, prefix))
            mid_run = _clone_run_with_text(run_el, mid)
            _apply_highlight_to_run(mid_run, hl_color)
            inserted.append(mid_run)
            if suffix:
                inserted.append(_clone_run_with_text(run_el, suffix))

            parent.remove(run_el)
            for offset_i, node in enumerate(inserted):
                parent.insert(r_idx + offset_i, node)
            highlighted_runs.append(mid_run)
        else:
            _apply_highlight_to_run(run_el, hl_color)
            highlighted_runs.append(run_el)

    if not highlighted_runs:
        return False

    if comment_id is not None:
        first_r = highlighted_runs[0]
        last_r = highlighted_runs[-1]
        p_first = first_r.getparent()
        p_last = last_r.getparent()
        if p_first is not None and p_last is not None:
            crs = ET.Element(f"{W}commentRangeStart")
            crs.set(f"{W}id", str(comment_id))
            p_first.insert(list(p_first).index(first_r), crs)

            cre = ET.Element(f"{W}commentRangeEnd")
            cre.set(f"{W}id", str(comment_id))
            ref_r = ET.Element(f"{W}r")
            ref_rpr = ET.SubElement(ref_r, f"{W}rPr")
            ref_style = ET.SubElement(ref_rpr, f"{W}rStyle")
            ref_style.set(f"{W}val", "CommentReference")
            cref = ET.SubElement(ref_r, f"{W}commentReference")
            cref.set(f"{W}id", str(comment_id))

            idx_last = list(p_last).index(last_r)
            p_last.insert(idx_last + 1, cre)
            p_last.insert(idx_last + 2, ref_r)

    return True


def attach_banner_comment(p_el, comment_id):
    """对 document_banner / page_banner 条目，在目标段落附加批注气泡而不整段涂黄。"""
    crs = ET.Element(f"{W}commentRangeStart")
    crs.set(f"{W}id", str(comment_id))
    cre = ET.Element(f"{W}commentRangeEnd")
    cre.set(f"{W}id", str(comment_id))
    ref_r = ET.Element(f"{W}r")
    ref_rpr = ET.SubElement(ref_r, f"{W}rPr")
    ref_style = ET.SubElement(ref_rpr, f"{W}rStyle")
    ref_style.set(f"{W}val", "CommentReference")
    cref = ET.SubElement(ref_r, f"{W}commentReference")
    cref.set(f"{W}id", str(comment_id))

    # 跳过 <w:pPr>
    insert_pos = 1 if (len(p_el) > 0 and p_el[0].tag == f"{W}pPr") else 0
    p_el.insert(insert_pos, crs)
    p_el.append(cre)
    p_el.append(ref_r)
    return True


def append_comment_xml(comments_root, comment_id, title_line, body_lines, iso_now):
    c_el = ET.SubElement(comments_root, f"{W}comment")
    c_el.set(f"{W}id", str(comment_id))
    c_el.set(f"{W}author", "DocAuditKit")
    c_el.set(f"{W}initials", "DA")
    c_el.set(f"{W}date", iso_now)

    # 第一段：加粗标题
    p1 = ET.SubElement(c_el, f"{W}p")
    r1 = ET.SubElement(p1, f"{W}r")
    rpr1 = ET.SubElement(r1, f"{W}rPr")
    ET.SubElement(rpr1, f"{W}b")
    t1 = ET.SubElement(r1, f"{W}t")
    t1.set(XML_SPACE, "preserve")
    t1.text = title_line

    for bl in body_lines:
        if not bl:
            continue
        p_b = ET.SubElement(c_el, f"{W}p")
        r_b = ET.SubElement(p_b, f"{W}r")
        t_b = ET.SubElement(r_b, f"{W}t")
        t_b.set(XML_SPACE, "preserve")
        t_b.text = bl


def ensure_content_types_has_comments(ct_bytes):
    root = ET.fromstring(ct_bytes)
    for ov in root.findall(f"{{{CT_NS}}}Override"):
        if ov.attrib.get("PartName", "").lower() == "/word/comments.xml":
            return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    ov = ET.SubElement(root, f"{{{CT_NS}}}Override")
    ov.set("PartName", "/word/comments.xml")
    ov.set("ContentType", COMMENTS_CONTENT_TYPE)
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def ensure_rels_has_comments(rels_bytes):
    if rels_bytes:
        root = ET.fromstring(rels_bytes)
    else:
        root = ET.Element(f"{{{REL_NS}}}Relationships")

    used_ids = set()
    for rel in root.findall(f"{{{REL_NS}}}Relationship"):
        used_ids.add(rel.attrib.get("Id", ""))
        if rel.attrib.get("Type") == COMMENTS_REL_TYPE:
            return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    n = 1
    while f"rId{n}" in used_ids:
        n += 1
    rel = ET.SubElement(root, f"{{{REL_NS}}}Relationship")
    rel.set("Id", f"rId{n}")
    rel.set("Type", COMMENTS_REL_TYPE)
    rel.set("Target", "comments.xml")
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def verify_output_docx(output_path, added_comment_ids, expected_hl_count):
    """内置往返完整性校验：验证 ZIP/XML/批注引用一致性及 python-docx 无异常加载。"""
    errors = []
    with zipfile.ZipFile(output_path, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            errors.append(f"ZIP 损坏条目: {bad}")
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        hl_count = len(doc_root.findall(f".//{W}highlight"))
        if expected_hl_count > 0 and hl_count == 0:
            errors.append("未检测到任何 <w:highlight> 高亮节点")

        if added_comment_ids:
            if "word/comments.xml" not in zf.namelist():
                errors.append("缺少 word/comments.xml")
            else:
                c_root = ET.fromstring(zf.read("word/comments.xml"))
                defined_ids = {c.attrib.get(f"{W}id") for c in c_root.findall(f".//{W}comment")}
                start_ids = {e.attrib.get(f"{W}id") for e in doc_root.findall(f".//{W}commentRangeStart")}
                end_ids = {e.attrib.get(f"{W}id") for e in doc_root.findall(f".//{W}commentRangeEnd")}
                ref_ids = {e.attrib.get(f"{W}id") for e in doc_root.findall(f".//{W}commentReference")}
                for cid in added_comment_ids:
                    scid = str(cid)
                    if scid not in defined_ids:
                        errors.append(f"批注 ID={scid} 未定义于 word/comments.xml")
                    if scid not in start_ids or scid not in end_ids or scid not in ref_ids:
                        errors.append(f"批注 ID={scid} 锚点不完整 (start/end/ref)")

    python_docx_ok = False
    try:
        import docx
        d = docx.Document(output_path)
        _ = len(d.paragraphs)
        python_docx_ok = True
    except ImportError:
        python_docx_ok = None
    except Exception as exc:
        errors.append(f"python-docx 往返加载失败: {exc}")

    return {
        "passed": len(errors) == 0,
        "pythonDocxRoundtrip": python_docx_ok,
        "highlightRuns": hl_count if "hl_count" in locals() else 0,
        "addedComments": len(added_comment_ids),
        "errors": errors,
    }


def main():
    parser = argparse.ArgumentParser(description="纯 XML 无损 Word (.docx) 标黄与原生批注气泡渲染引擎 (v2.0)")
    parser.add_argument("input", help="原始 .docx 文件路径（只读，绝不修改）")
    parser.add_argument("output", help="标注版 .docx 输出路径（必须与输入路径不同）")
    parser.add_argument("--findings", required=True, help="符合 findings.schema.json v1.1 的 JSON 文件路径")
    parser.add_argument(
        "--style",
        choices=["default", "highlight-only", "severity-color"],
        default="default",
        help="视觉样式：default=统一黄色高亮+原生批注气泡；highlight-only=纯标黄无批注；severity-color=按严重度三色高亮+批注",
    )
    parser.add_argument("--no-comments", action="store_true", help="不写入 Word 批注气泡（仅标黄）")
    parser.add_argument("--allow-partial", action="store_true", help="存在未匹配条目时仍返回退出码 0")
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        sys.stderr.write(f"错误：源 .docx 不存在：{args.input}\n")
        sys.exit(2)

    if os.path.abspath(args.input).lower() == os.path.abspath(args.output).lower():
        sys.stderr.write("安全拦截：禁止覆盖原始 .docx 文件，请指定不同的输出路径！\n")
        sys.exit(2)

    try:
        data = load_and_validate_findings(args.findings, mode="docx")
    except (FindingsValidationError, json.JSONDecodeError, OSError) as exc:
        sys.stderr.write(f"输入 findings.json 异常：\n{exc}\n")
        sys.exit(2)

    findings = data.get("findings", [])
    need_comments = (args.style in ("default", "severity-color")) and (not args.no_comments)
    iso_now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    with zipfile.ZipFile(args.input, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}

    if "word/document.xml" not in entries:
        sys.stderr.write("错误：无效的 .docx 文件，缺少 word/document.xml\n")
        sys.exit(2)

    doc_root = ET.fromstring(entries["word/document.xml"])
    p_els = doc_root.findall(f".//{W}p")

    # 读取或初始化 word/comments.xml，并确保 commentId 严格高于已有最大 ID
    if "word/comments.xml" in entries:
        comments_root = ET.fromstring(entries["word/comments.xml"])
        existing_ids = []
        for c in comments_root.findall(f".//{W}comment"):
            try:
                existing_ids.append(int(c.attrib.get(f"{W}id", "0")))
            except ValueError:
                pass
        next_cid = (max(existing_ids) + 1) if existing_ids else 1
    else:
        comments_root = ET.Element(f"{W}comments", nsmap={"w": W_NS})
        next_cid = 1

    matched_ids = []
    unmatched = []
    added_comment_ids = []
    hl_applied_count = 0

    for item in findings:
        fid = str(item.get("id", "?"))
        severity = str(item.get("severity", "HIGH")).upper()
        if severity not in SEVERITY_META:
            severity = "HIGH"
        sev_info = SEVERITY_META[severity]
        target_type = item.get("targetType", "text")
        short_title = item.get("shortTitle", "审校问题")
        brief_reason = item.get("briefReason", "")
        detail_comment = item.get("detailComment") or ""
        location = str(item.get("location") or "")
        hl_color = sev_info["hl_color"] if args.style == "severity-color" else "yellow"

        title_line = f"[{fid}][{sev_info['badge']}] {short_title}"
        body_lines = [brief_reason]
        if detail_comment and detail_comment.strip() != brief_reason.strip():
            body_lines.extend(detail_comment.splitlines())

        if target_type in ("document_banner", "page_banner"):
            # 锚定到第一个非空段落
            target_p = None
            for p_el in p_els:
                _, nstr = build_paragraph_char_stream(p_el)
                if nstr:
                    target_p = p_el
                    break
            if target_p is None:
                unmatched.append({"id": fid, "location": location, "reason": "文档无非空段落可供锚定"})
                continue
            if need_comments:
                cid = next_cid
                next_cid += 1
                attach_banner_comment(target_p, cid)
                append_comment_xml(comments_root, cid, title_line, body_lines, iso_now)
                added_comment_ids.append(cid)
            matched_ids.append(fid)
            continue

        # text / table_cell 定位：若 location 指定了 #P<n>，优先检查该段落及 ±3 邻域，否则全篇上下文消歧
        quote = item.get("quote", "")
        ctx_before = item.get("contextBefore", "")
        ctx_after = item.get("contextAfter", "")

        hint_idx = None
        m_p = re.search(r"#P(\d+)", location)
        if m_p:
            p_num = int(m_p.group(1))
            if 1 <= p_num <= len(p_els):
                hint_idx = p_num - 1

        candidate_indices = []
        if hint_idx is not None:
            candidate_indices.append(hint_idx)
            for delta in (1, -1, 2, -2, 3, -3):
                ni = hint_idx + delta
                if 0 <= ni < len(p_els):
                    candidate_indices.append(ni)

        chosen = None
        # 先查锚点邻域
        for pi in candidate_indices:
            stream, norm_str = build_paragraph_char_stream(p_els[pi])
            hit = find_match_in_stream(norm_str, quote, ctx_before, ctx_after)
            if hit is not None:
                chosen = (pi, stream, hit[0], hit[1], hit[2])
                break

        # 邻域未中则全篇检索并按上下文得分择优
        if chosen is None:
            best = None
            for pi, p_el in enumerate(p_els):
                stream, norm_str = build_paragraph_char_stream(p_el)
                hit = find_match_in_stream(norm_str, quote, ctx_before, ctx_after)
                if hit is not None:
                    cand = (pi, stream, hit[0], hit[1], hit[2])
                    if best is None or cand[4] > best[4]:
                        best = cand
                        if not ctx_before and not ctx_after:
                            break
            chosen = best

        if chosen is None:
            unmatched.append({"id": fid, "location": location, "reason": f"未在文档中匹配到原文：{quote[:24]}"})
            continue

        pi, stream, s_i, e_i, _ = chosen
        cid = None
        if need_comments:
            cid = next_cid
            next_cid += 1
        ok = apply_highlight_and_comment_to_span(p_els[pi], stream, s_i, e_i, hl_color, comment_id=cid)
        if not ok:
            unmatched.append({"id": fid, "location": location, "reason": "XML Run 切分写入失败"})
            continue

        hl_applied_count += 1
        if cid is not None:
            append_comment_xml(comments_root, cid, title_line, body_lines, iso_now)
            added_comment_ids.append(cid)
        matched_ids.append(fid)

    # 回写修改后的 XML 到新 ZIP 副本
    entries["word/document.xml"] = ET.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
    )
    if added_comment_ids:
        entries["word/comments.xml"] = ET.tostring(
            comments_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )
        if "[Content_Types].xml" in entries:
            entries["[Content_Types].xml"] = ensure_content_types_has_comments(entries["[Content_Types].xml"])
        rels_key = "word/_rels/document.xml.rels"
        entries[rels_key] = ensure_rels_has_comments(entries.get(rels_key))

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with zipfile.ZipFile(args.output, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for fname, content in entries.items():
            zout.writestr(fname, content)

    integrity = verify_output_docx(args.output, added_comment_ids, hl_applied_count)

    result = {
        "inputDocx": os.path.abspath(args.input),
        "outputDocx": os.path.abspath(args.output),
        "style": args.style,
        "totalFindings": len(findings),
        "matchedCount": len(matched_ids),
        "unmatchedCount": len(unmatched),
        "unmatched": unmatched,
        "integrityCheck": integrity,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))

    if not integrity["passed"]:
        sys.exit(2)
    if unmatched and not args.allow_partial:
        sys.exit(1)


if __name__ == "__main__":
    main()
