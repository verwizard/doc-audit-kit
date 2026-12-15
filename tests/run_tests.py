#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tests/run_tests.py (doc-audit-kit v2.0)
零外部测试框架依赖的 9 组全合成自动化回归测试套件 + ZERO_LEAKS 纯净度门禁。

所有测试夹具（PDF / DOCX / JSON）均在系统临时目录动态生成并在结束时自动销毁，
绝不向插件仓库写入任何真实申报书、企业名称或测试产物。
"""

import json
import os
import re
import subprocess
import sys
import tempfile
import traceback
import zipfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

import docx
import fitz
from lxml import etree as ET


REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL_DIR = os.path.join(REPO_ROOT, "skills", "doc-audit-annotator")
SCRIPTS_DIR = os.path.join(SKILL_DIR, "scripts")
sys.path.insert(0, SCRIPTS_DIR)
import _schema_check  # noqa: E402

SCAN_JS = os.path.join(SCRIPTS_DIR, "scan-ai-residue.mjs")
PDF_INSPECT = os.path.join(SCRIPTS_DIR, "pdf_inspect.py")
PDF_ANNOTATE = os.path.join(SCRIPTS_DIR, "pdf_annotate.py")
AUDIT_XCHK = os.path.join(SCRIPTS_DIR, "audit_crosscheck.py")
DOCX_INSPECT = os.path.join(SCRIPTS_DIR, "docx_inspect.py")
DOCX_ANNOTATE = os.path.join(SCRIPTS_DIR, "docx_annotate.py")
RENDER_REPORT = os.path.join(SCRIPTS_DIR, "render_report.py")

FONT_PATH = None
for _fp in (
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\simhei.ttf",
    r"C:\Windows\Fonts\simsun.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
):
    if os.path.isfile(_fp):
        FONT_PATH = _fp
        break

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def run_cmd(cmd, expect_codes=(0,)):
    env = {**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    if proc.returncode not in expect_codes:
        raise AssertionError(
            f"命令退出码异常 {proc.returncode} (期望 {expect_codes}): {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout[:1200]}\nSTDERR:\n{proc.stderr[:1200]}"
        )
    return proc


def make_valid_id(area, yyyymmdd, seq3):
    base17 = f"{area}{yyyymmdd}{seq3}"
    weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    check_map = "10X98765432"
    chk = check_map[sum(int(base17[i]) * weights[i] for i in range(17)) % 11]
    return base17 + chk


def add_cn_lines(page, lines, x=56, y_start=60, lh=18, fs=10.5):
    y = y_start
    for ln in lines:
        page.insert_text(
            fitz.Point(x, y),
            ln,
            fontsize=fs,
            fontname="cjk",
            fontfile=FONT_PATH,
            color=(0.1, 0.1, 0.1),
        )
        y += lh
    return y


# ==============================================================================
# Test 1: PDF 硬扫描回归（6类 BLOCK + R07 裸 Markdown + W05 零宽 + 跨页 + 重叠去重 + 签名线 + --profile）
# ==============================================================================
def test_01_pdf_hard_scan(tmp):
    pdf_path = os.path.join(tmp, "t1_scan.pdf")
    doc = fitz.open()

    p1 = doc.new_page(width=595, height=842)
    add_cn_lines(p1, [
        "第一部分 立项依据",
        "本段正常内容无问题，且支持科学验证。",
        "此处残留**未转换加粗语法**及（同一示例储氢论文）草稿速记。",
        "另外预算中列支申请书润色费用共计五万元。",
        "这一句包含零宽\u200b空格测试。",
        "混合重叠短语：须逐项核实补充材料。",
        "甲方（公章）：__________________",
        "日期：__2026__年__12__月__15__日",
        "跨页测试句尾部写到须据实",
    ])
    p2 = doc.new_page(width=595, height=842)
    add_cn_lines(p2, [
        "补充完整试验基线数据，且遵循规范。",
    ])
    doc.save(pdf_path)
    doc.close()

    out_json = os.path.join(tmp, "t1_findings.json")
    p = run_cmd(
        ["node", SCAN_JS, pdf_path, "--strict", "--profile", "grant-proposal", "--json", "--findings-out", out_json],
        expect_codes=(1,),
    )
    res = json.loads(p.stdout)
    rule_ids = {f["ruleId"] for f in res["findings"]}
    locs = [f["location"] for f in res["findings"]]

    assert "R07_RAW_MARKDOWN_LEAK" in rule_ids, f"未检出 R07: {rule_ids}"
    assert "R02_PENDING_VERIFY" in rule_ids, f"未检出 R02 同一论文速记: {rule_ids}"
    assert "W04_FORBIDDEN_GRANT_EXPENSE" in rule_ids, f"未检出 W04: {rule_ids}"
    assert any("#CROSS" in lc for lc in locs), f"未检出跨页断句: {locs}"
    assert not any("日期" in f["match"] for f in res["findings"]), "签名横线误报为占位符"

    # 在纯文本/Markdown 上验证 W05 不可见零宽字符（PDF 字体子集化会吞掉无字形 \u200b）
    md_zw = os.path.join(tmp, "t1_zwsp.md")
    with open(md_zw, "w", encoding="utf-8") as f:
        f.write("正常正文含零宽\u200b空格与窄空格\u202f测试。\n")
    p_zw = run_cmd(["node", SCAN_JS, md_zw, "--strict", "--json"], expect_codes=(1,))
    res_zw = json.loads(p_zw.stdout)
    assert "W05_INVISIBLE_AI_CHARS" in {f["ruleId"] for f in res_zw["findings"]}, f"未检出 W05: {res_zw}"

    # 验证跨规则重叠去重：同一“须逐项核实补充”不应同时出 2 条重叠命中
    overlap_hits = [f for f in res["findings"] if "须逐项核实" in f["match"]]
    assert len(overlap_hits) == 1, f"跨规则重叠未去重: {overlap_hits}"

    # 验证 --profile general-formal 跳过 W04
    p_gen = run_cmd(
        ["node", SCAN_JS, pdf_path, "--strict", "--profile", "general-formal", "--json"],
        expect_codes=(1,),
    )
    res_gen = json.loads(p_gen.stdout)
    assert "W04_FORBIDDEN_GRANT_EXPENSE" not in {f["ruleId"] for f in res_gen["findings"]}, "--profile general-formal 未跳过 W04"

    # 验证导出的 findings.json 通过 Schema v1.1 校验
    _schema_check.load_and_validate_findings(out_json, mode="pdf")


# ==============================================================================
# Test 2: DOCX 硬扫描回归（去 <w:del> 不误报 + 脚注/实体解码 + Schema v1.1）
# ==============================================================================
def test_02_docx_hard_scan(tmp):
    docx_path = os.path.join(tmp, "t2_scan.docx")
    d = docx.Document()
    d.add_paragraph("正式正文不含已删草稿。")
    d.add_paragraph("本行含裸 Markdown：**关键指标** 以及待核实数据，并夹带零宽\u200b字符。")
    d.save(docx_path)

    # 注入 <w:del> 修订删除节点（含 BLOCK 词“须据实补充”，必须被忽略）以及 word/footnotes.xml（含真实 BLOCK 词“待确认”）
    with zipfile.ZipFile(docx_path, "r") as zin:
        entries = {i.filename: zin.read(i.filename) for i in zin.infolist()}

    doc_root = ET.fromstring(entries["word/document.xml"])
    first_p = doc_root.findall(f".//{W}p")[0]
    del_el = ET.SubElement(first_p, f"{W}del")
    del_el.set(f"{W}id", "99")
    del_el.set(f"{W}author", "Tester")
    r_el = ET.SubElement(del_el, f"{W}r")
    dt_el = ET.SubElement(r_el, f"{W}delText")
    dt_el.text = "这段是修订删除的须据实补充旧草稿"
    entries["word/document.xml"] = ET.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # 脚注使用十进制数字实体编码“待确认”（&#24453;&#30830;&#35748;）
    entries["word/footnotes.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:footnotes xmlns:w="{W_NS}">'
        '<w:footnote w:id="1"><w:p><w:r><w:t>脚注指标&#24453;&#30830;&#35748;。</w:t></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    ).encode("utf-8")

    with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in entries.items():
            zout.writestr(k, v)

    out_json = os.path.join(tmp, "t2_findings.json")
    p = run_cmd(
        ["node", SCAN_JS, docx_path, "--strict", "--json", "--findings-out", out_json],
        expect_codes=(1,),
    )
    res = json.loads(p.stdout)
    matches = [f["match"] for f in res["findings"]]
    locs = [f["location"] for f in res["findings"]]

    assert not any("须据实补充" in m for m in matches), f"<w:del> 修订删除文本被误报: {matches}"
    assert any("**关键指标**" in m for m in matches), f"DOCX 未检出裸 Markdown: {matches}"
    assert "W05_INVISIBLE_AI_CHARS" in {f["ruleId"] for f in res["findings"]}, "DOCX 未检出 W05 零宽字符"
    assert any("word/footnotes.xml" in lc for lc in locs), f"DOCX 未检出脚注实体解码命中: {locs}"

    payload = _schema_check.load_and_validate_findings(out_json, mode="docx")
    assert payload["meta"]["docType"] == "docx"
    assert all(f["page"] is None for f in payload["findings"])


# ==============================================================================
# Test 3: pdf_inspect.py 回归（跳过目录页 + limitHint 不错绑 + 降级章节 + 扫描件拼图）
# ==============================================================================
def test_03_pdf_inspect(tmp):
    from PIL import Image

    pdf_path = os.path.join(tmp, "t3_inspect.pdf")
    img_path = os.path.join(tmp, "scan_tile.png")
    Image.new("RGB", (400, 560), (235, 240, 245)).save(img_path)

    doc = fitz.open()
    # P1: 目录页（必须跳过）
    p1 = doc.new_page(width=595, height=842)
    add_cn_lines(p1, [
        "目 录",
        "第一部分 项目背景…… 1",
        "第二部分 研究方案…… 2",
        "第三部分 附件材料…… 3",
    ])
    # P2: 第一部分（紧接子标题“一、现状（限800字以内）”，父节 limitHint 必须为 None！）
    p2 = doc.new_page(width=595, height=842)
    add_cn_lines(p2, [
        "第一部分 项目背景",
        "一、国内外现状",
        "（限800字以内）",
        "这里是项目背景正文内容，用于验证中文字数统计与双口径纯正文字数统计。",
        "- 1 -",
    ])
    # P3: 第二部分（自身紧跟限1500字以内）
    p3 = doc.new_page(width=595, height=842)
    add_cn_lines(p3, [
        "第二部分 研究方案",
        "（限1500字以内）",
        "这里是研究方案正文，阐述总体技术路线与核心研究目标。",
        "- 2 -",
    ])
    # P4: 纯扫描图片页
    p4 = doc.new_page(width=595, height=842)
    p4.insert_image(fitz.Rect(40, 40, 555, 800), filename=img_path)
    doc.save(pdf_path)
    doc.close()

    sheets_dir = os.path.join(tmp, "t3_sheets")
    hd_dir = os.path.join(tmp, "t3_hd")
    p = run_cmd([
        sys.executable, PDF_INSPECT, pdf_path, "--json",
        "--render-scanned-sheets", sheets_dir,
        "--render-pages", "2", "--render-dir", hd_dir, "--dpi", "120",
    ])
    info = json.loads(p.stdout)
    assert info["tocPages"] == [1], f"目录页识别失败: {info['tocPages']}"
    assert len(info["sections"]) == 2, f"章节数应为2（跳过目录）: {info['sections']}"
    assert info["sections"][0]["limitHint"] is None, f"父章节错绑了子节字数限制: {info['sections'][0]}"
    assert info["sections"][1]["limitHint"] == 1500, f"第二部分字数限制识别失败: {info['sections'][1]}"
    assert info["scannedPages"] == [4], f"纯扫描页识别失败: {info['scannedPages']}"
    assert len(info["renderedScannedSheets"]) == 1 and os.path.isfile(info["renderedScannedSheets"][0])
    assert len(info["renderedHighDpiPages"]) == 1 and os.path.isfile(info["renderedHighDpiPages"][0])


# ==============================================================================
# Test 4: pdf_annotate.py 边界压测（90度旋转页 + 非零原点 + 10条高密度防溢出 + 跨页高亮 + 避让二维码 + 防覆盖）
# ==============================================================================
def test_04_pdf_annotate_stress(tmp):
    from PIL import Image

    pdf_path = os.path.join(tmp, "t4_stress.pdf")
    qr_path = os.path.join(tmp, "qr.png")
    Image.new("RGB", (90, 90), (40, 40, 40)).save(qr_path)

    doc = fitz.open()
    # P1: 10 条高密度标注 + 右上角二维码（验证 page_banner 避让 + 10 条卡片零底边裁切）
    p1 = doc.new_page(width=595, height=842)
    p1.insert_image(fitz.Rect(485, 22, 560, 97), filename=qr_path)
    lines_p1 = [f"条目{i:02d}：高密度卡片测试短语编号K{i:02d}，用于压测三级防溢出排版。" for i in range(1, 11)]
    lines_p1.append("本页最后一行跨页测试短语开头部分写到非正式")
    add_cn_lines(p1, lines_p1, y_start=120, lh=26)

    # P2: 跨页续句 + 非零原点 MediaBox
    p2 = doc.new_page(width=595, height=842)
    p2.set_mediabox(fitz.Rect(30, 30, 625, 872))
    add_cn_lines(p2, [
        "跨页续写核心指标并附带非零原点测试句。",
        "特殊字形测试句：↵ 回车符与 ≥ 95% 指标说明。",
    ], x=70, y_start=90)

    # P3: 90° 旋转页
    p3 = doc.new_page(width=595, height=842)
    add_cn_lines(p3, ["旋转页面标黄精准定位测试句子。"], x=60, y_start=120)
    p3.set_rotation(90)

    doc.save(pdf_path)
    doc.close()

    findings = {
        "meta": {"sourceFile": pdf_path, "docType": "pdf"},
        "findings": [
            {
                "id": f"D-{i:02d}", "page": 1, "severity": "CRITICAL" if i <= 3 else ("HIGH" if i <= 7 else "INFO"),
                "targetType": "text", "quote": f"测试短语编号K{i:02d}",
                "shortTitle": f"高密度测试项{i:02d}",
                "briefReason": f"这是第{i:02d}条用于验证高密度单页卡片三级自适应防溢出且零裁切的长原因描述文本。",
            }
            for i in range(1, 11)
        ] + [
            {
                "id": "B-01", "page": 1, "severity": "CRITICAL", "targetType": "page_banner",
                "shortTitle": "整页缺失预警", "briefReason": "测试页顶警示徽章自动避让右上角二维码。",
            },
            {
                "id": "X-01", "page": 1, "severity": "HIGH", "targetType": "text",
                "quote": "写到非正式跨页续写核心指标",
                "shortTitle": "跨页断句高亮", "briefReason": "验证跨页断句双向标黄并锚定起始页卡片。",
            },
            {
                "id": "G-01", "page": 2, "severity": "INFO", "targetType": "text",
                "quote": "特殊字形测试句",
                "shortTitle": "含↵和≥符号测试", "briefReason": "正文出现 ↵ 回车符且指标 ≥ 95%，须确认无豆腐块乱码。",
            },
            {
                "id": "R-01", "page": 3, "severity": "HIGH", "targetType": "text",
                "quote": "旋转页面标黄精准定位",
                "shortTitle": "旋转页定位验证", "briefReason": "验证 90 度旋转页归一化后精准标黄与右侧栏无裁切。",
            },
        ],
    }
    # 故意带 UTF-8 BOM 写入 JSON 测试兼容性
    fj = os.path.join(tmp, "t4_findings_bom.json")
    with open(fj, "w", encoding="utf-8-sig") as f:
        json.dump(findings, f, ensure_ascii=False, indent=2)

    # 验证覆盖原文件硬拦截 (exit 2)
    run_cmd([sys.executable, PDF_ANNOTATE, pdf_path, pdf_path, "--findings", fj], expect_codes=(2,))

    out_pdf = os.path.join(tmp, "t4_annotated.pdf")
    prev_dir = os.path.join(tmp, "t4_previews")
    p = run_cmd([sys.executable, PDF_ANNOTATE, pdf_path, out_pdf, "--findings", fj, "--render-previews", prev_dir])
    res = json.loads(p.stdout)
    assert res["matchedCount"] == 14, f"应全部 14 条命中: {res}"
    assert res["unmatchedCount"] == 0, f"存在未匹配项: {res['unmatched']}"
    assert res["crossPageCount"] == 1, f"跨页高亮未生效: {res}"
    assert res["overflowClippedCount"] == 0, f"高密度页发生底边裁切: {res}"
    assert len(res["previewImages"]) == 3


# ==============================================================================
# Test 5: audit_crosscheck.py 回归（全规则检出 + 默认宁缺毋滥 + 全链路身份证脱敏）
# ==============================================================================
def test_05_audit_crosscheck(tmp):
    docx_path = os.path.join(tmp, "t5_proposal.docx")
    d = docx.Document()
    d.add_paragraph("第一部分 基本信息")

    # 基本信息表：指南编号污染、预算算术不平 + 自筹比例不足、法人名“王甲”
    t_info = d.add_table(rows=5, cols=2)
    rows_info = [
        ("项目名称", "3.1 虚构示范工程关键技术研发"),
        ("牵头申报单位", "星河虚拟科技有限公司"),
        ("法定代表人", "王甲"),
        ("起止时间", "2026年01月至2028年12月"),
        ("经费预算", "总预算 1000.00 万元，其中中央财政资金 500.00 万元，地方财政资金 0.00 万元，单位自筹资金 400.00 万元"),
    ]
    for r_i, (k, v) in enumerate(rows_info):
        t_info.cell(r_i, 0).text = k
        t_info.cell(r_i, 1).text = v

    d.add_paragraph("第二部分 课题设置")
    d.add_paragraph("课题1：高频变换器拓扑设计与控制方法研究")
    d.add_paragraph("课题2：大规模示范场站施工集成与并网试验")
    d.add_paragraph("第四部分 进度安排")
    # 故意写反课题 1 与课题 2
    d.add_paragraph("课题1：大规模示范场站施工集成与并网试验")
    d.add_paragraph("课题2：高频变换器拓扑设计与控制方法研究")

    # 团队表：6 人，0 高中级职称，1 人超 60 岁负责人，1 个重复身份证，1 人年人月 > 12，1 人无关专业
    id_old = make_valid_id("310101", "19600501", "123")  # 2026 年 66 岁
    id_dup = make_valid_id("320501", "19900101", "234")
    id_3 = make_valid_id("320501", "19910202", "345")
    id_4 = make_valid_id("320501", "19920303", "456")
    id_5 = make_valid_id("320501", "19930404", "567")

    t_team = d.add_table(rows=7, cols=7)
    headers = ["姓名", "证件号码", "专业技术职称", "专业", "投入工作时间（人月）", "人员分类代码", "工作单位"]
    for c_i, h in enumerate(headers):
        t_team.cell(0, c_i).text = h
    team_rows = [
        ("赵一", id_old, "E", "电气工程", "24", "A", "星河虚拟科技有限公司"),
        ("钱二", id_dup, "E", "电力电子", "42", "B", "星河虚拟科技有限公司"),  # 42/3=14月/年 > 12
        ("钱二", id_dup, "E", "电力电子", "18", "C", "星河虚拟科技有限公司"),  # 重复身份证
        ("孙三", id_3, "E", "视觉传达设计", "18", "C", "星河虚拟科技有限公司"),
        ("李四", id_4, "E", "自动化", "18", "C", "星河虚拟科技有限公司"),
        ("周五", id_5, "E", "控制工程", "18", "C", "星河虚拟科技有限公司"),
    ]
    for r_i, row in enumerate(team_rows, start=1):
        for c_i, val in enumerate(row):
            t_team.cell(r_i, c_i).text = val

    # 协议签章页：牵头单位法人变成“王乙”（与基本信息表“王甲”矛盾），且签字人“吴九”不在团队表
    d.add_paragraph("星河虚拟科技有限公司 联合申报协议")
    d.add_paragraph("法定代表人：王乙")
    d.add_paragraph("课题负责人（签字）：吴九")
    d.add_paragraph("执行标准：GB/T 99999-2099，并遵循相关国家标准。")
    # v2.1 附件确定性红线测试句（4 项：非货币自筹、无偿志愿聘任、合同专用章、仅对来样负责）
    d.add_paragraph("自筹说明：以现有设备折价作为单位自筹经费出资。")
    d.add_paragraph("聘任协议条款二：本聘任为志愿性服务，甲方不支付聘任费。")
    d.add_paragraph("甲方盖章（合同专用章）：星河虚拟科技有限公司")
    d.add_paragraph("第三方检测说明：本报告仅对来样负责。")
    d.save(docx_path)

    rep_json = os.path.join(tmp, "t5_report.json")
    find_def = os.path.join(tmp, "t5_findings_default.json")
    find_all = os.path.join(tmp, "t5_findings_all.json")

    run_cmd([
        sys.executable, AUDIT_XCHK, docx_path,
        "--ref-year", "2026", "--min-match-ratio", "2.0",
        "--json", "--out", rep_json, "--findings-out", find_def,
    ])
    run_cmd([
        sys.executable, AUDIT_XCHK, docx_path,
        "--ref-year", "2026", "--min-match-ratio", "2.0",
        "--include-info", "--findings-out", find_all,
    ])

    raw_rep = open(rep_json, "r", encoding="utf-8").read()
    raw_def = open(find_def, "r", encoding="utf-8").read()
    # 断言全链路零完整 18 位身份证号泄露
    for raw_id in (id_old, id_dup, id_3, id_4, id_5):
        assert raw_id not in raw_rep, f"核验报告泄露完整身份证号: {raw_id}"
        assert raw_id not in raw_def, f"findings.json 泄露完整身份证号: {raw_id}"

    rep = json.loads(raw_rep)
    rids = {it["ruleId"] for it in rep["issues"]}
    for must_have in (
        "XC-BUDGET-MISSING", "XC-BUDGET-SUM", "XC-BUDGET-RATIO",
        "XC-NAME-GUIDE", "XC-LEGAL-REP-MISMATCH", "XC-TASK-SWAP",
        "XC-TEAM-AGE60", "XC-TEAM-DUP", "XC-TEAM-TITLE",
        "XC-TEAM-PM-OVER", "XC-LEAD-NOT-IN-TEAM", "XC-STD-YEAR",
        "XC-TEAM-MAJOR-CLUE",
        "XC-FUND-NONMONETARY", "XC-LEGAL-VOLUNTEER", "XC-LEGAL-STAMP", "XC-TEST-SAMPLEONLY",
    ):
        assert must_have in rids, f"缺少预期检出规则 {must_have}，实际检出: {rids}"

    # 校验默认 --findings-out 不含 INFO，--include-info 包含 INFO
    f_def = _schema_check.load_and_validate_findings(find_def, mode="docx")
    f_all = _schema_check.load_and_validate_findings(find_all, mode="docx")
    assert all(f["severity"] != "INFO" for f in f_def["findings"]), "默认 findings-out 不应包含 INFO"
    assert any(f["severity"] == "INFO" for f in f_all["findings"]), "--include-info 应包含 INFO"


# ==============================================================================
# Test 6: docx_inspect + docx_annotate 端到端闭环（跨 Run 拆词 + 表格 + 既有批注兼容 + 防覆盖）
# ==============================================================================
def test_06_docx_end_to_end(tmp):
    src_docx = os.path.join(tmp, "t6_src.docx")
    d = docx.Document()
    d.add_heading("第一部分 项目概述", level=1)
    p = d.add_paragraph()
    p.add_run("核心参数基准")
    r_b = p.add_run("须据实")
    r_b.bold = True
    p.add_run("补充完善。")
    tbl = d.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "任务"
    tbl.cell(0, 1).text = "说明"
    tbl.cell(1, 0).text = "任务1"
    tbl.cell(1, 1).text = "场地条件待确认，后续再行确定。"
    d.save(src_docx)

    # 预先写入 1 条既有批注（id=5），验证新批注自动从 id=6 递增且不破坏原批注
    with zipfile.ZipFile(src_docx, "r") as zin:
        entries = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    entries["word/comments.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:comments xmlns:w="{W_NS}">'
        '<w:comment w:id="5" w:author="Reviewer"><w:p><w:r><w:t>历史批注保留测试</w:t></w:r></w:p></w:comment>'
        "</w:comments>"
    ).encode("utf-8")
    with zipfile.ZipFile(src_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in entries.items():
            zout.writestr(k, v)

    # 体检
    pi = run_cmd([sys.executable, DOCX_INSPECT, src_docx, "--json"])
    ins = json.loads(pi.stdout)
    assert ins["hiddenRisks"]["existingComments"] == 1

    # 硬扫描直通导出 findings.json
    fj = os.path.join(tmp, "t6_hard.json")
    run_cmd(["node", SCAN_JS, src_docx, "--strict", "--findings-out", fj], expect_codes=(1,))

    # 防覆盖拦截
    run_cmd([sys.executable, DOCX_ANNOTATE, src_docx, src_docx, "--findings", fj], expect_codes=(2,))

    # 渲染 default（标黄 + 批注）与 highlight-only（纯标黄）
    out_def = os.path.join(tmp, "t6_annotated.docx")
    pa = run_cmd([sys.executable, DOCX_ANNOTATE, src_docx, out_def, "--findings", fj, "--style", "default"])
    res = json.loads(pa.stdout)
    assert res["matchedCount"] >= 3 and res["unmatchedCount"] == 0
    assert res["integrityCheck"]["passed"] is True
    assert res["integrityCheck"]["pythonDocxRoundtrip"] is True

    # 确认原 id=5 批注完整保留，且新批注从 6 起递增
    with zipfile.ZipFile(out_def, "r") as zf:
        c_root = ET.fromstring(zf.read("word/comments.xml"))
        ids = {int(c.attrib[f"{W}id"]) for c in c_root.findall(f".//{W}comment")}
        assert 5 in ids and 6 in ids, f"既有批注兼容失败: {ids}"

    out_hl = os.path.join(tmp, "t6_hl_only.docx")
    ph = run_cmd([sys.executable, DOCX_ANNOTATE, src_docx, out_hl, "--findings", fj, "--style", "highlight-only"])
    res_hl = json.loads(ph.stdout)
    assert res_hl["integrityCheck"]["addedComments"] == 0 and res_hl["integrityCheck"]["passed"] is True


# ==============================================================================
# Test 7: render_report.py 回归（兼容 PDF 与 DOCX 两类 findings.json）
# ==============================================================================
def test_07_render_report(tmp):
    for mode, sample in [
        ("pdf", {
            "meta": {"sourceFile": "demo.pdf", "docType": "pdf", "footerPageOffset": -1},
            "findings": [{
                "id": "1-1", "page": 7, "severity": "CRITICAL", "targetType": "text",
                "quote": "示例文本", "shortTitle": "示例致命", "briefReason": "测试 PDF 清单渲染。", "source": "hard-scan",
            }],
        }),
        ("docx", {
            "meta": {"sourceFile": "demo.docx", "docType": "docx"},
            "findings": [{
                "id": "XC-01", "page": None, "location": "word/document.xml#P12",
                "severity": "HIGH", "targetType": "text", "quote": "示例段落",
                "shortTitle": "示例高危", "briefReason": "测试 DOCX 清单渲染。", "source": "crosscheck",
            }],
        }),
    ]:
        fj = os.path.join(tmp, f"t7_{mode}.json")
        md = os.path.join(tmp, f"t7_{mode}.md")
        with open(fj, "w", encoding="utf-8") as f:
            json.dump(sample, f, ensure_ascii=False)
        run_cmd([sys.executable, RENDER_REPORT, "--findings", fj, "--output", md])
        txt = open(md, "r", encoding="utf-8").read()
        assert "正式文档审校与标黄问题清单" in txt
        if mode == "pdf":
            assert "P7 / 第6页" in txt
        else:
            assert "word/document.xml#P12" in txt


# ==============================================================================
# Test 8: 插件元信息、子代理契约与 Skill 路径自检
# ==============================================================================
def test_08_plugin_manifest_and_agent(_tmp):
    allowed_keys = {
        "name", "displayName", "description", "version", "logo",
        "suggestedPrompts", "author", "homepage", "repository", "disabled",
    }
    pj = json.loads(open(os.path.join(REPO_ROOT, "plugin.json"), "r", encoding="utf-8").read())
    unknown = set(pj.keys()) - allowed_keys
    assert not unknown, f"plugin.json 包含非法顶层字段: {unknown}"
    assert pj["name"] == "doc-audit-kit"
    assert os.path.isfile(os.path.join(REPO_ROOT, pj["logo"]))
    assert 1 <= len(pj.get("suggestedPrompts", [])) <= 3

    agent_md = os.path.join(REPO_ROOT, "agents", "doc-auditor.md")
    assert os.path.isfile(agent_md), "缺少 agents/doc-auditor.md"
    agent_txt = open(agent_md, "r", encoding="utf-8").read()
    assert "name: doc-auditor" in agent_txt
    assert "subagent: true" in agent_txt and "mainAgent: false" in agent_txt
    assert "edit_file" not in agent_txt.split("---")[1], "只读审校子代理不应授予 edit_file 权限"

    skill_txt = open(os.path.join(SKILL_DIR, "SKILL.md"), "r", encoding="utf-8").read()
    for rel in re.findall(r"\]\(\./([^)]+)\)", skill_txt):
        full = os.path.normpath(os.path.join(SKILL_DIR, rel))
        assert os.path.isfile(full), f"SKILL.md 引用了不存在的相对路径: ./{rel}"

    # v2.1 校验附件验真知识库 38 条规则完整性
    att_profile = os.path.join(SKILL_DIR, "references", "profiles", "grant-proposal-attachments.md")
    assert os.path.isfile(att_profile), "缺少 grant-proposal-attachments.md"
    att_txt = open(att_profile, "r", encoding="utf-8").read()
    expected_codes = (
        [f"FIN-{i:02d}" for i in range(1, 13)]
        + [f"FUND-{i:02d}" for i in range(1, 10)]
        + [f"LEGAL-{i:02d}" for i in range(1, 10)]
        + [f"TEST-{i:02d}" for i in range(1, 9)]
    )
    missing_codes = [c for c in expected_codes if f"**{c}**" not in att_txt]
    assert not missing_codes, f"grant-proposal-attachments.md 缺少规则编号: {missing_codes}"


# ==============================================================================
# Test 9: 全目录 ZERO_LEAKS 纯净度扫描（零私有本机路径、零真实身份证号、支持环境变量扩展词表）
# ==============================================================================
def test_09_zero_leaks(_tmp):
    patterns = [
        r"[A-Za-z]:\\Users\\[^\\\s\"'`]+\\(?!\.gemini)",
        r"[A-Za-z]:\\Master\\",
        r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)",
    ]
    extra = os.environ.get("DOC_AUDIT_FORBIDDEN_REGEX", "").strip()
    if extra:
        patterns.append(extra)
    leak_re = re.compile("|".join(patterns))
    text_exts = {".md", ".json", ".py", ".mjs", ".js", ".txt", ".svg", ".yml", ".yaml"}
    hits = []
    for dirpath, dirnames, filenames in os.walk(REPO_ROOT):
        dirnames[:] = [d for d in dirnames if d not in (".git", "__pycache__", "node_modules")]
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in text_exts:
                continue
            full = os.path.join(dirpath, fn)
            rel = os.path.relpath(full, REPO_ROOT).replace("\\", "/")
            if rel in ("tests/run_tests.py", "tools/sync_plugin.py"):
                continue
            with open(full, "r", encoding="utf-8", errors="ignore") as f:
                for lno, ln in enumerate(f, start=1):
                    m = leak_re.search(ln)
                    if m:
                        hits.append(f"{rel}:{lno}: {m.group(0)}")
    assert not hits, f"ZERO_LEAKS 失败，检出敏感或本地路径泄露:\n" + "\n".join(hits)


TESTS = [
    ("1. PDF 硬扫描回归 (R07/W04/W05/跨页/去重/profile)", test_01_pdf_hard_scan),
    ("2. DOCX 硬扫描回归 (去<w:del>/脚注实体/Schema v1.1)", test_02_docx_hard_scan),
    ("3. pdf_inspect 回归 (TOC跳过/limitHint/扫描拼图/高清切片)", test_03_pdf_inspect),
    ("4. pdf_annotate 边界压测 (旋转页/非零原点/10条防溢出/跨页)", test_04_pdf_annotate_stress),
    ("5. audit_crosscheck 回归 (17规则检出/宁缺毋滥/身份证脱敏)", test_05_audit_crosscheck),
    ("6. Word docx 无损闭环 (跨Run切分/表格/既有批注兼容/往返)", test_06_docx_end_to_end),
    ("7. render_report 回归 (PDF & DOCX 双兼容)", test_07_render_report),
    ("8. 插件清单、子代理契约与 Skill 路径自检", test_08_plugin_manifest_and_agent),
    ("9. 全仓库 ZERO_LEAKS 纯净度门禁", test_09_zero_leaks),
]


def main():
    if not FONT_PATH:
        sys.stderr.write("未找到系统 CJK 字体，无法执行合成 PDF 测试。\n")
        sys.exit(2)

    passed = 0
    failed = 0
    with tempfile.TemporaryDirectory(prefix="doc_audit_kit_test_") as tmp:
        for name, fn in TESTS:
            try:
                fn(tmp)
                print(f"[PASS] {name}")
                passed += 1
            except Exception as exc:
                print(f"[FAIL] {name}: {exc}")
                traceback.print_exc()
                failed += 1

    print(f"\n=== 回归测试汇总: {passed}/{len(TESTS)} PASS | {failed} FAIL ===")
    sys.exit(0 if failed == 0 else 1)


if __name__ == "__main__":
    main()
