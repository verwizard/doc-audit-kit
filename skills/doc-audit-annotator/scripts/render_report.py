#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
render_report.py
依据标准 findings.json 生成可分享的 Markdown 审校问题对照清单（doc-audit-kit 核心引擎）
"""

import argparse
import json
import os
import sys
from collections import OrderedDict

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

SEVERITY_LABELS = {
    "CRITICAL": "🔴 致命",
    "HIGH": "🟠 高危",
    "INFO": "⚪ 提示",
}


def esc(text):
    return str(text or "").replace("|", "\\|").replace("\r\n", " ").replace("\n", " ").strip()


def build_markdown(data):
    meta = data.get("meta", {})
    findings = data.get("findings", [])
    offset = meta.get("footerPageOffset")

    crit_cnt = sum(1 for f in findings if str(f.get("severity", "")).upper() == "CRITICAL")
    high_cnt = sum(1 for f in findings if str(f.get("severity", "")).upper() == "HIGH")
    info_cnt = sum(1 for f in findings if str(f.get("severity", "")).upper() == "INFO")

    lines = []
    lines.append("# 正式文档审校与标黄问题清单")
    lines.append("")
    lines.append(f"- **源文件**: `{os.path.basename(meta.get('sourceFile', ''))}`")
    if meta.get("profile"):
        lines.append(f"- **审校 Profile**: `{meta['profile']}`")
    if meta.get("scope"):
        lines.append(f"- **审校范围**: {meta['scope']}")
    if meta.get("auditedAt"):
        lines.append(f"- **审校时间**: {meta['auditedAt']}")
    lines.append(
        f"- **问题汇总**: 共 **{len(findings)}** 处（致命 `{crit_cnt}` / 高危 `{high_cnt}` / 提示 `{info_cnt}`）"
    )
    lines.append("")

    if not findings:
        lines.append("本次审校范围内未检出待修订问题。")
        return "\n".join(lines)

    groups = OrderedDict()
    for f in findings:
        sec = f.get("section") or "通用 / 未分章节"
        groups.setdefault(sec, []).append(f)

    for sec, items in groups.items():
        lines.append(f"## {sec}")
        lines.append("")
        lines.append("| 编号 | 级别 | 页码（PDF / 页脚） | 类别 | 标注原文 / 目标 | 简明原因与修改要点 |")
        lines.append("| :--- | :--- | :--- | :--- | :--- | :--- |")
        for it in items:
            fid = esc(it.get("id", ""))
            sev = SEVERITY_LABELS.get(str(it.get("severity", "HIGH")).upper(), "🟠 高危")
            p_no = it.get("page", "")
            ft = it.get("footerPage")
            if ft is None and isinstance(p_no, int) and isinstance(offset, int):
                ft = p_no + offset
            page_str = f"P{p_no} / 第{ft}页" if ft is not None else f"P{p_no}"
            cat = esc(it.get("category") or it.get("shortTitle") or "")
            if it.get("targetType") == "image_region":
                quote = "（嵌入式图片/截图区域）"
            elif it.get("targetType") == "page_banner":
                quote = "（整页级提示）"
            else:
                q_raw = str(it.get("quote", ""))
                quote = esc(q_raw if len(q_raw) <= 68 else q_raw[:66] + "…")
            reason = esc(it.get("briefReason") or it.get("detailComment") or "")
            lines.append(f"| {fid} | {sev} | {page_str} | {cat} | `{quote}` | {reason} |")
        lines.append("")

    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="从 findings.json 生成 Markdown 审校问题清单")
    parser.add_argument("--findings", required=True, help="输入的 findings.json 文件路径")
    parser.add_argument("--output", help="输出 Markdown 文件路径（省略则打印到 stdout）")
    args = parser.parse_args()

    with open(args.findings, "r", encoding="utf-8-sig") as f:
        data = json.load(f)

    md = build_markdown(data)
    if args.output:
        os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(md)
        print(f"已生成审校清单: {args.output}")
    else:
        print(md)


if __name__ == "__main__":
    main()
