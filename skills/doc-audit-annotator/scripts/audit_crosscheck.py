#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_crosscheck.py (doc-audit-kit v2.0)
科技项目申报书确定性交叉核验引擎（支持 .pdf 与 .docx 只读输入）

核心核验模块：
  1. 团队成员定量与合规体检：结合结构化表格抽取 + 文本兜底，校验 18 位身份证校验位与表内查重、
     年龄与 2026 弹性退休衔接、职称结构、人月超限/机械凑整、无关专业线索
  2. 经费预算算术与自筹比例体检：总经费=国拨+地方+自筹+其他、各课题经费合计校核、自筹配套比例、第七部分预算表缺失检测
  3. 跨章节核心实体一致性核验：项目名称指南编号污染、牵头单位法定代表人前后不一致、课题 1-N 编号写反、签字负责人不在团队表
  4. 标准/专利/引文格式体检：国标/行标年份合法性、中国专利号格式校验、空泛回避标准号预警

隐私与克制原则：
  - 全链路强制对 18 位身份证号脱敏（3101**********1234），绝不原样输出完整身份证号
  - --findings-out 默认仅导出高置信 CRITICAL/HIGH 硬冲突进入标黄层（软性 INFO 线索仅放统计报告，加 --include-info 才标黄）
"""

import argparse
import datetime
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")


ID_CARD_RE = re.compile(
    r"(?<!\d)([1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx])(?!\d)"
)
ID_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
ID_CHECK_MAP = "10X98765432"

PERSON_STOPWORDS = {
    "签字", "签章", "盖章", "姓名", "单位", "日期", "时间", "或者", "委托",
    "代表", "授权", "公章", "电话", "手机", "邮箱", "职务", "职称", "信息",
    "名称", "地址", "法定", "项目", "课题", "负责", "参与", "牵头", "甲方",
    "乙方", "丙方", "承诺", "声明", "确认", "审核", "意见", "无", "暂无",
    "证件号码", "身份证", "证件类型", "出生日期", "居民", "性别", "男", "女",
    "本科", "硕士", "博士", "学士", "其他", "骨干", "人员", "合计", "总计",
    "序号", "专业", "工作单位", "所属课题", "代理人", "法人", "签字盖章",
}

OFFTOPIC_MAJOR_KEYWORDS = [
    "国际经济与贸易", "视觉传达设计", "市场营销", "旅游管理", "酒店管理",
    "汉语言文学", "学前教育", "音乐表演", "美术学", "播音与主持",
    "服装设计", "广告学", "RPA开发", "人力资源管理",
]

STD_CODE_RE = re.compile(
    r"\b((?:GB/T|GB|DL/T|DL|NB/T|NB|HG/T|JB/T|SY/T|ISO|IEC)\s*[A-Za-z0-9./-]{2,20}-(\d{4}))\b"
)
PATENT_RE = re.compile(r"\b((?:CN|ZL)\s*\d{8,14}(?:\.[\dXx])?[A-Za-z]?)\b")
DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s,;，；）)]+)\b")
VAGUE_STD_RE = re.compile(
    r"(?:遵循|执行|符合|按照)(?:国家|行业|现行|适用|相关|有关){1,3}(?:安全)?(?:规范|标准|规定)"
)


def mask_id_card(id_str):
    s = str(id_str or "").strip()
    if len(s) == 18:
        return s[:4] + "*" * 10 + s[-4:]
    return s


def scrub_id_cards_in_text(text):
    if not text:
        return text
    return ID_CARD_RE.sub(lambda m: mask_id_card(m.group(1)), str(text))


def scrub_obj(obj):
    if isinstance(obj, str):
        return scrub_id_cards_in_text(obj)
    if isinstance(obj, list):
        return [scrub_obj(x) for x in obj]
    if isinstance(obj, dict):
        return {k: scrub_obj(v) for k, v in obj.items()}
    return obj


def verify_id_checksum(id18):
    s = id18.upper()
    if len(s) != 18 or not s[:17].isdigit():
        return False
    total = sum(int(s[i]) * ID_WEIGHTS[i] for i in range(17))
    return ID_CHECK_MAP[total % 11] == s[17]


def parse_id_info(id18, ref_year, duration_years):
    birth_y = int(id18[6:10])
    birth_m = int(id18[10:12])
    birth_d = int(id18[12:14])
    gender = "男" if int(id18[16]) % 2 == 1 else "女"
    age_ref = ref_year - birth_y
    age_end = age_ref + duration_years
    retire_threshold = 63 if gender == "男" else 58
    return {
        "maskedId": mask_id_card(id18),
        "validChecksum": verify_id_checksum(id18),
        "birthYear": birth_y,
        "birthDate": f"{birth_y:04d}-{birth_m:02d}-{birth_d:02d}",
        "gender": gender,
        "ageAtRefYear": age_ref,
        "ageAtProjectEnd": age_end,
        "exceeds60AtStart": age_ref > 60,
        "retireRiskAtEnd": age_end > retire_threshold,
    }


def clean_cell(val):
    if val is None:
        return ""
    return re.sub(r"\s+", "", str(val)).strip()


def clean_cell_keep_space(val):
    if val is None:
        return ""
    return re.sub(r"[\r\n]+", " ", str(val)).strip()


def is_valid_cn_name(name):
    if not name or not re.fullmatch(r"[\u4e00-\u9fff]{2,4}", name):
        return False
    if name in PERSON_STOPWORDS:
        return False
    for bad in ("签字", "签章", "盖章", "证件", "号码", "日期", "法定", "代表", "单位", "课题", "项目", "负责", "电话", "手机"):
        if bad in name:
            return False
    return True


def decode_xml_entities(s):
    s = re.sub(r"&#x([0-9a-fA-F]+);", lambda m: chr(int(m.group(1), 16)), s)
    s = re.sub(r"&#(\d+);", lambda m: chr(int(m.group(1), 10)), s)
    return (
        s.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
    )


def load_document(file_path):
    """读取 PDF / DOCX 为 (doc_type, blocks, tables)。仅对关键表单页启用 PDF 表格识别以保持秒级速度。"""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        try:
            import fitz
        except ImportError:
            sys.stderr.write("缺少 PyMuPDF 依赖，请先安装：pip install pymupdf\n")
            sys.exit(2)
        doc = fitz.open(file_path)
        blocks = []
        tables = []
        in_team_window = 0

        for idx in range(len(doc)):
            p_no = idx + 1
            page = doc[idx]
            h_page = page.rect.height
            d = page.get_text("dict")
            lines = []
            for b in d.get("blocks", []):
                if b.get("type") != 0:
                    continue
                for l in b.get("lines", []):
                    txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
                    if not txt:
                        continue
                    x0, y0, x1, y1 = l["bbox"]
                    if (y1 - y0) > 80 and len(txt) <= 20:
                        continue
                    if y0 > h_page - 70 and re.search(r"第\s*\d+\s*页\s*/\s*共\s*\d+\s*页", txt):
                        continue
                    lines.append((y0, x0, txt))
            lines.sort(key=lambda it: (round(it[0] / 3.0), it[1]))
            clean_lines = [t for _, _, t in lines]
            page_text = "\n".join(clean_lines)
            blocks.append({
                "page": p_no,
                "location": f"P{p_no}",
                "lines": clean_lines,
                "text": page_text,
            })

            # 仅对前 6 页（基本信息表）以及团队/人员/预算表所在页区间运行 find_tables()
            is_team_trigger = bool(re.search(r"(?:项目参加人员|主要参与人员|研究团队|证件号码|专业技术职称)", page_text))
            if is_team_trigger:
                in_team_window = 6
            need_table = (p_no <= 6) or (in_team_window > 0) or bool(re.search(r"(?:经费预算|项目基本信息表)", page_text))
            if need_table and len(page_text) >= 30:
                try:
                    found = page.find_tables()
                    for t_idx, tab in enumerate(found.tables):
                        rows = tab.extract() or []
                        if rows:
                            tables.append({
                                "page": p_no,
                                "location": f"P{p_no}",
                                "tableIndex": t_idx,
                                "rows": rows,
                            })
                    # 如果本页没找到多列表格则提前结束团队延续窗口
                    if in_team_window > 0 and not any(len(t["rows"][0]) >= 6 for t in tables if t["page"] == p_no and t["rows"]):
                        in_team_window = 0
                    elif in_team_window > 0 and not is_team_trigger:
                        in_team_window -= 1
                except Exception:
                    pass
        doc.close()
        return "pdf", blocks, tables

    if ext == ".docx":
        blocks = []
        tables = []
        with zipfile.ZipFile(file_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                raise ValueError("无效的 .docx 文件：缺少 word/document.xml")
            xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
        xml = re.sub(r"<w:del\b[\s\S]*?</w:del>", "", xml, flags=re.IGNORECASE)
        xml = re.sub(r"<w:moveFrom\b[\s\S]*?</w:moveFrom>", "", xml, flags=re.IGNORECASE)
        raw_paras = re.split(r"</w:p>", xml, flags=re.IGNORECASE)
        lines = []
        for p in raw_paras:
            if not re.search(r"<w:p(?:\s|>)", p, flags=re.IGNORECASE):
                continue
            txt = decode_xml_entities(
                re.sub(r"<[^>]+>", "", re.sub(r"<w:(?:tab|br)[^>]*/>", " ", p, flags=re.IGNORECASE))
            ).strip()
            if txt:
                lines.append(txt)
        blocks.append({
            "page": None,
            "location": "word/document.xml",
            "lines": lines,
            "text": "\n".join(lines),
        })

        # 提取 Word 结构化表格
        try:
            import docx
            d = docx.Document(file_path)
            for t_idx, tbl in enumerate(d.tables):
                rows = []
                for row in tbl.rows:
                    rows.append([cell.text.strip() for cell in row.cells])
                if rows:
                    tables.append({
                        "page": None,
                        "location": f"table[{t_idx}]",
                        "tableIndex": t_idx,
                        "rows": rows,
                    })
        except Exception:
            pass
        return "docx", blocks, tables

    raise ValueError(f"暂不支持的文件类型: {ext}（支持 .pdf / .docx）")


def detect_duration_years(full_text, explicit_years=None):
    if explicit_years is not None:
        return explicit_years
    m = re.search(
        r"(?:起止时间|实施年限|执行期|研究期限)[^\n]{0,20}(20\d{2})\s*[年./-]\s*(\d{1,2})?\s*月?\s*[至到—–-]+\s*(20\d{2})\s*[年./-]\s*(\d{1,2})?",
        full_text,
    )
    if m:
        y1, m1, y2, m2 = int(m.group(1)), int(m.group(2) or 1), int(m.group(3)), int(m.group(4) or 12)
        months = (y2 - y1) * 12 + (m2 - m1) + 1
        if 6 <= months <= 120:
            return max(1.0, round(months / 12.0, 2))
    m_yr = re.search(r"(?:实施周期|执行期|项目周期|周期为)\s*[:：]?\s*(\d)\s*年", full_text)
    if m_yr:
        return float(m_yr.group(1))
    return 3.0


def classify_title(raw_title):
    s = clean_cell(raw_title)
    if not s:
        return "未识别"
    # 剥离可能渗入的水印单字（如“非正式上报材料”）
    code_m = re.search(r"([A-E])", s.upper())
    if re.search(r"(?:正高|副高|高级|教授|研究员)", s):
        return "高级"
    if re.search(r"(?:中级|工程师|讲师|助理研究员)", s):
        return "中级"
    if re.search(r"(?:初级|助理工程师|助教)", s):
        return "初级"
    if code_m and len(s) <= 4:
        c = code_m.group(1)
        if c in ("A", "B"):
            return "高级"
        if c == "C":
            return "中级"
        if c == "D":
            return "初级"
        if c == "E":
            return "其他/无"
    if "其他" in s or "无" in s:
        return "其他/无"
    return "未识别"


def classify_role(raw_role):
    s = clean_cell(raw_role)
    if "项目负责人" in s:
        return "项目负责人"
    if "课题负责人" in s or "任务负责人" in s:
        return "课题负责人"
    code_m = re.search(r"([A-D])", s.upper())
    if code_m and len(s) <= 4:
        c = code_m.group(1)
        if c == "A":
            return "项目负责人"
        if c == "B":
            return "课题负责人"
        return "骨干/成员"
    return "骨干/成员"


def parse_team_from_tables(tables, ref_year, duration_years):
    """优先从结构化 2D 表格（支持跨页续表）精确抽取团队成员列表。"""
    records = []
    active_colmap = None
    active_ncols = None

    for tbl in tables:
        rows = tbl["rows"]
        if not rows:
            continue
        pno = tbl["page"]
        loc = tbl["location"]
        ncols = len(rows[0])

        # 查找本表是否包含团队表头行
        header_row_idx = None
        colmap = {}
        for r_i, row in enumerate(rows[:4]):
            cells = [clean_cell(c) for c in row]
            joined = "".join(cells)
            if "姓名" in joined and ("证件号码" in joined or "身份证" in joined or "专业技术职称" in joined or "人月" in joined):
                header_row_idx = r_i
                for c_i, cell in enumerate(cells):
                    if "姓名" in cell:
                        colmap["name"] = c_i
                    elif "证件号码" in cell or "身份证" in cell:
                        colmap["id"] = c_i
                    elif "职称" in cell:
                        colmap["title"] = c_i
                    elif "专业" in cell and "职称" not in cell:
                        colmap["major"] = c_i
                    elif "人月" in cell or "工作时间" in cell:
                        colmap["pm"] = c_i
                    elif "分类代码" in cell or "分工" in cell or "角色" in cell:
                        colmap["role"] = c_i
                    elif "工作单位" in cell or "所在单位" in cell:
                        colmap["unit"] = c_i
                break

        if header_row_idx is not None and "name" in colmap:
            active_colmap = colmap
            active_ncols = ncols
            data_rows = rows[header_row_idx + 1 :]
        elif active_colmap is not None and ncols == active_ncols:
            # 续表页（无重复表头）
            data_rows = rows
        else:
            continue

        for row in data_rows:
            if len(row) != active_ncols:
                continue
            name_raw = clean_cell(row[active_colmap["name"]]) if "name" in active_colmap else ""
            # 跳过小计/累计/空行
            if not name_raw or re.search(r"(?:合计|累计|总计|姓名|填表说明)", name_raw):
                continue
            # 清洗名字中渗入的水印字符或数字
            name_m = re.search(r"([\u4e00-\u9fff]{2,4})", name_raw)
            name = name_m.group(1) if name_m and is_valid_cn_name(name_m.group(1)) else ""

            id_raw = ""
            if "id" in active_colmap:
                id_cell = clean_cell(row[active_colmap["id"]])
                m_id = ID_CARD_RE.search(id_cell)
                if m_id:
                    id_raw = m_id.group(1).upper()
            if not id_raw:
                # 在整行内搜寻 18 位身份证号
                row_joined = "".join(clean_cell(c) for c in row)
                m_id = ID_CARD_RE.search(row_joined)
                if m_id:
                    id_raw = m_id.group(1).upper()

            if not name and not id_raw:
                continue

            title_lvl = classify_title(row[active_colmap["title"]]) if "title" in active_colmap else "未识别"
            role = classify_role(row[active_colmap["role"]]) if "role" in active_colmap else "骨干/成员"
            major = clean_cell(row[active_colmap["major"]]) if "major" in active_colmap else ""
            pm = None
            if "pm" in active_colmap:
                pm_cell = clean_cell(row[active_colmap["pm"]])
                m_pm = re.search(r"(\d+(?:\.\d+)?)", pm_cell)
                if m_pm:
                    val = float(m_pm.group(1))
                    if 0.5 <= val <= 120:
                        pm = val

            id_info = parse_id_info(id_raw, ref_year, duration_years) if id_raw else None
            records.append({
                "idRaw": id_raw,
                "idInfo": id_info,
                "name": name or "（未识别姓名）",
                "role": role,
                "titleLevel": title_lvl,
                "major": major,
                "personMonths": pm,
                "page": pno,
                "location": loc,
            })
    return records


def parse_team_from_text_fallback(blocks, ref_year, duration_years):
    """无标准表格时的文本行兜底抽取（兼容自由格式或纯文本合成申报书）。"""
    records = []
    for blk in blocks:
        lines = blk["lines"]
        page = blk["page"]
        loc = blk["location"]
        # 跳过前 4 页基本信息表，除非全文不足 6 页（例如短测试文档）
        if page is not None and page <= 4 and len(blocks) > 6:
            continue
        for i, ln in enumerate(lines):
            # 合并当前行与下一纯数字尾行以兼容身份证折行
            probe = ln
            if i + 1 < len(lines) and re.fullmatch(r"[\dXx]{2,12}", lines[i + 1].strip()):
                probe = ln + lines[i + 1].strip()
            for m in ID_CARD_RE.finditer(probe):
                id_raw = m.group(1).upper()
                before = probe.split(m.group(1))[0]
                cands = re.findall(r"([\u4e00-\u9fff]{2,4})", before)
                name = ""
                for c in reversed(cands):
                    if is_valid_cn_name(c):
                        name = c
                        break
                if not name:
                    for back in range(1, 4):
                        if i - back >= 0 and is_valid_cn_name(lines[i - back].strip()):
                            name = lines[i - back].strip()
                            break
                win_text = " ".join(lines[max(0, i - 2) : min(len(lines), i + 6)])
                role = classify_role(win_text)
                title_lvl = classify_title(win_text)
                pm = None
                m_pm = re.search(r"(?:投入|人月|工作时间)[^\d]{0,6}(\d{1,3}(?:\.\d+)?)\s*(?:个月|月)?", win_text)
                if m_pm:
                    val = float(m_pm.group(1))
                    if 0.5 <= val <= 120:
                        pm = val
                records.append({
                    "idRaw": id_raw,
                    "idInfo": parse_id_info(id_raw, ref_year, duration_years),
                    "name": name or "（未识别姓名）",
                    "role": role,
                    "titleLevel": title_lvl,
                    "major": win_text,
                    "personMonths": pm,
                    "page": page,
                    "location": loc,
                })
    return records


def check_team(blocks, tables, ref_year, duration_years):
    issues = []
    records = parse_team_from_tables(tables, ref_year, duration_years)
    if not records:
        records = parse_team_from_text_fallback(blocks, ref_year, duration_years)

    seen_ids = defaultdict(list)
    title_counts = Counter()
    pm_values = []
    offtopic_hits = []
    member_names = set()

    for rec in records:
        nm = rec["name"]
        if nm and nm != "（未识别姓名）":
            member_names.add(nm)
        id_raw = rec["idRaw"]
        id_info = rec["idInfo"]
        pno = rec["page"]
        loc = rec["location"]
        role = rec["role"]

        key = id_raw if id_raw else f"NAME:{nm}:{pno}"
        seen_ids[key].append(rec)

        if len(seen_ids[key]) == 1:
            title_counts[rec["titleLevel"]] += 1
            if rec["personMonths"] is not None:
                pm_values.append((nm, role, rec["personMonths"], pno, loc))
            for kw in OFFTOPIC_MAJOR_KEYWORDS:
                if kw in rec["major"]:
                    offtopic_hits.append((nm, kw, pno, loc))
                    break

        if id_info and not id_info["validChecksum"]:
            issues.append({
                "ruleId": "XC-TEAM-ID-INVALID",
                "severity": "HIGH",
                "page": pno,
                "location": loc,
                "section": "项目团队/人员表",
                "category": "团队证件校验失败",
                "quote": nm if nm != "（未识别姓名）" else id_info["maskedId"][:4],
                "shortTitle": "身份证校验位异常",
                "briefReason": f"成员 {nm}（{id_info['maskedId']}）18位身份证校验位不合法，须核对原始证件。",
            })

        if id_info and len(seen_ids[key]) == 1 and role in ("项目负责人", "课题负责人"):
            if id_info["exceeds60AtStart"]:
                issues.append({
                    "ruleId": "XC-TEAM-AGE60",
                    "severity": "CRITICAL",
                    "page": pno,
                    "location": loc,
                    "section": "项目团队/人员表",
                    "category": "负责人超龄红线",
                    "quote": nm if nm != "（未识别姓名）" else role,
                    "shortTitle": "负责人超60岁红线",
                    "briefReason": f"{role} {nm}（{id_info['maskedId']}）{ref_year}年约{id_info['ageAtRefYear']}岁，超常规60周岁上限，须核对指南年龄截点。",
                })
            elif id_info["retireRiskAtEnd"]:
                issues.append({
                    "ruleId": "XC-TEAM-RETIRE",
                    "severity": "HIGH",
                    "page": pno,
                    "location": loc,
                    "section": "项目团队/人员表",
                    "category": "弹性退休衔接风险",
                    "quote": nm if nm != "（未识别姓名）" else role,
                    "shortTitle": "执行期跨退休年龄",
                    "briefReason": f"{role} {nm}（{id_info['maskedId']}）预计结题时约{id_info['ageAtProjectEnd']}岁，触发2026弹性退休衔接核查，须附延退/返聘承诺。",
                })

    # 团队表内身份证查重
    for key, occs in seen_ids.items():
        if not key.startswith("NAME:") and len(occs) >= 2:
            dup = occs[1]
            issues.append({
                "ruleId": "XC-TEAM-DUP",
                "severity": "CRITICAL",
                "page": dup["page"],
                "location": dup["location"],
                "section": "项目团队/人员表",
                "category": "团队成员重复填报",
                "quote": dup["name"] if dup["name"] != "（未识别姓名）" else mask_id_card(key)[:4],
                "shortTitle": "身份证号重复填报",
                "briefReason": f"成员 {dup['name']}（{mask_id_card(key)}）在项目团队表中重复出现 {len(occs)} 次，须核查去重。",
            })

    unique_count = len(seen_ids)
    if unique_count >= 5:
        first = records[0]
        sen = title_counts.get("高级", 0)
        mid = title_counts.get("中级", 0)
        if sen == 0 and mid == 0:
            issues.append({
                "ruleId": "XC-TEAM-TITLE",
                "severity": "CRITICAL",
                "page": first["page"],
                "location": first["location"],
                "section": "项目团队/人员表",
                "category": "团队职称结构严重失衡",
                "quote": first["name"] if first["name"] != "（未识别姓名）" else "专业技术职称",
                "shortTitle": "全队0高级0中级职称",
                "briefReason": f"已解析 {unique_count} 名唯一成员中高级职称 0 人、中级职称 0 人（其他/未识别 {unique_count} 人），核心科研梯队严重缺失。",
            })
        elif sen == 0:
            issues.append({
                "ruleId": "XC-TEAM-TITLE",
                "severity": "HIGH",
                "page": first["page"],
                "location": first["location"],
                "section": "项目团队/人员表",
                "category": "团队缺少高级职称专家",
                "quote": first["name"] if first["name"] != "（未识别姓名）" else "专业技术职称",
                "shortTitle": "全队无高级职称人员",
                "briefReason": f"已解析 {unique_count} 名成员中高级职称 0 人，难以支撑国家级重大项目技术攻关。",
            })

    for nm, role, pm, pno, loc in pm_values:
        per_year = pm / max(1.0, duration_years)
        if per_year > 12.01:
            issues.append({
                "ruleId": "XC-TEAM-PM-OVER",
                "severity": "CRITICAL",
                "page": pno,
                "location": loc,
                "section": "项目团队/人员表",
                "category": "工作人月超法定上限",
                "quote": nm if nm != "（未识别姓名）" else str(int(pm)),
                "shortTitle": "年投入超12个月红线",
                "briefReason": f"{role} {nm} 填报投入 {pm:g} 个月（约 {per_year:.1f} 月/年），超过每年 12 个月物理上限。",
            })
        elif role == "项目负责人" and per_year < 6.0:
            issues.append({
                "ruleId": "XC-TEAM-PM-PI",
                "severity": "HIGH",
                "page": pno,
                "location": loc,
                "section": "项目团队/人员表",
                "category": "负责人投入不足",
                "quote": nm if nm != "（未识别姓名）" else "项目负责人",
                "shortTitle": "负责人年投入不足6月",
                "briefReason": f"项目负责人 {nm} 填报投入 {pm:g} 个月（约 {per_year:.1f} 月/年），低于常规 ≥6 个月/年要求。",
            })

    if len(pm_values) >= 10:
        pm_counter = Counter(int(round(x[2])) for x in pm_values)
        top2_sum = sum(cnt for _, cnt in pm_counter.most_common(2))
        if top2_sum / float(len(pm_values)) >= 0.85:
            top_desc = "、".join(f"{val}月({cnt}人)" for val, cnt in pm_counter.most_common(2))
            issues.append({
                "ruleId": "XC-TEAM-PM-UNIFORM",
                "severity": "INFO",
                "page": pm_values[0][3],
                "location": pm_values[0][4],
                "section": "项目团队/人员表",
                "category": "人月分布高度机械凑整",
                "quote": pm_values[0][0],
                "shortTitle": "全员人月高度机械均一",
                "briefReason": f"{len(pm_values)} 名成员中 {top2_sum} 人集中在 {top_desc}，存在机械凑整嫌疑，建议按真实任务量细化。",
            })

    if offtopic_hits:
        sample = "、".join(f"{nm}({kw})" for nm, kw, _, _ in offtopic_hits[:4])
        issues.append({
            "ruleId": "XC-TEAM-MAJOR-CLUE",
            "severity": "INFO",
            "page": offtopic_hits[0][2],
            "location": offtopic_hits[0][3],
            "section": "项目团队/人员表",
            "category": "团队专业匹配度复核线索",
            "quote": offtopic_hits[0][1],
            "shortTitle": "存在疑似无关专业成员",
            "briefReason": f"检测到 {len(offtopic_hits)} 名成员专业似与工程核心弱相关（如 {sample}），请人工复核其任务分工合理性。",
        })

    stats = {
        "uniqueMemberCount": unique_count,
        "durationYears": duration_years,
        "titleDistribution": dict(title_counts),
        "parsedPersonMonthCount": len(pm_values),
        "offtopicMajorClues": len(offtopic_hits),
        "memberNames": sorted(member_names),
    }
    return issues, stats


def parse_wan_amount(val_str, unit_str):
    v = float(val_str.replace(",", ""))
    if unit_str and "亿" in unit_str:
        return round(v * 10000.0, 4)
    return round(v, 4)


def extract_basic_info_from_tables(tables):
    """从前部基本信息表抽取项目名称、牵头单位、法定代表人、总预算/国拨/自筹。"""
    info = {
        "projectName": None, "projectNameLoc": None, "projectNamePage": None,
        "leadUnit": None,
        "basicLegalRep": None, "basicLegalRepPage": None, "basicLegalRepLoc": None,
        "totalWan": None, "centralWan": None, "localWan": None, "selfWan": None, "otherWan": None,
        "budgetPage": None, "budgetLoc": None, "budgetQuote": None,
    }

    for tbl in tables:
        pno = tbl["page"]
        if pno is not None and pno > 6:
            continue
        loc = tbl["location"]
        for row in tbl["rows"]:
            non_empty = [clean_cell_keep_space(c) for c in row if clean_cell_keep_space(c)]
            if not non_empty:
                continue
            row_str = " ".join(non_empty)

            # 键值对单元格扫描
            for idx, cell in enumerate(non_empty):
                compact = clean_cell(cell)
                nxt = non_empty[idx + 1] if idx + 1 < len(non_empty) else ""
                if compact == "项目名称" and nxt and not info["projectName"]:
                    info["projectName"] = nxt
                    info["projectNamePage"] = pno
                    info["projectNameLoc"] = loc
                elif re.fullmatch(r"(?:项目)?牵头(?:申报)?单位(?:名称)?", compact) and nxt and not info["leadUnit"]:
                    info["leadUnit"] = clean_cell(nxt)
                elif compact in ("单位名称", "申报单位名称") and nxt and not info["leadUnit"]:
                    if re.search(r"(?:有限公司|大学|学院|研究院|研究所|中心|集团)$", clean_cell(nxt)):
                        info["leadUnit"] = clean_cell(nxt)
                elif ("法定代表人" in compact or "法人代表" in compact) and nxt and not info["basicLegalRep"]:
                    cand = clean_cell(nxt)
                    if is_valid_cn_name(cand):
                        info["basicLegalRep"] = cand
                        info["basicLegalRepPage"] = pno
                        info["basicLegalRepLoc"] = loc

            # 国科管基本信息表“经费预算”复合单元格解析
            if "总预算" in row_str and ("中央财政" in row_str or "自筹" in row_str):
                info["budgetPage"] = pno
                info["budgetLoc"] = loc
                nums = [float(x.replace(",", "")) for x in re.findall(r"(?<![.\d])(\d+(?:,\d{3})*\.\d{1,2}|\d{2,})(?![.\d])", row_str)]
                # 先尝试显式标签紧跟数值
                m_t = re.search(r"总预算[^\d]{0,10}([0-9][0-9,]*(?:\.\d+)?)", row_str)
                m_c = re.search(r"中央财政(?:专项)?资金[^\d]{0,10}([0-9][0-9,]*(?:\.\d+)?)", row_str)
                m_l = re.search(r"地方财政资金[^\d]{0,10}([0-9][0-9,]*(?:\.\d+)?)", row_str)
                m_s = re.search(r"(?:单位自筹资金|自筹经费|其他来源资金)[^\d]{0,10}([0-9][0-9,]*(?:\.\d+)?)", row_str)
                m_o = re.search(r"其他渠道获得资金[^\d]{0,10}([0-9][0-9,]*(?:\.\d+)?)", row_str)

                # 国科管 PDF 常见样式：标签排在前、浮点数值成组排在后（总预算 / 中央 / 地方 / 单位自筹 / 其他渠道）
                if m_t and m_c and m_s:
                    info["totalWan"] = float(m_t.group(1).replace(",", ""))
                    info["centralWan"] = float(m_c.group(1).replace(",", ""))
                    info["localWan"] = float(m_l.group(1).replace(",", "")) if m_l else 0.0
                    info["selfWan"] = float(m_s.group(1).replace(",", ""))
                    info["otherWan"] = float(m_o.group(1).replace(",", "")) if m_o else 0.0
                    info["budgetQuote"] = m_t.group(0)[:24]
                elif len(nums) >= 4:
                    # 按国科管固定顺序：[总预算, 中央财政, 地方财政, 单位自筹, (其他渠道)]
                    info["totalWan"] = nums[0]
                    info["centralWan"] = nums[1]
                    if len(nums) >= 5:
                        info["localWan"] = nums[2]
                        info["selfWan"] = nums[3]
                        info["otherWan"] = nums[4]
                    else:
                        info["localWan"] = nums[2]
                        info["selfWan"] = nums[3]
                        info["otherWan"] = 0.0
                    info["budgetQuote"] = str(nums[0])
    return info


def check_budget(blocks, basic_info, full_text, min_match_ratio=None):
    issues = []
    front_blocks = blocks[: min(len(blocks), 10)]

    def find_amount(patterns):
        for blk in front_blocks:
            txt = blk["text"]
            for pat in patterns:
                m = re.search(pat, txt)
                if m:
                    amt = parse_wan_amount(m.group(1), m.group(2) if m.lastindex >= 2 else "万元")
                    if amt >= 0:
                        return amt, blk["page"], blk["location"], m.group(0).strip()
        return None, None, None, None

    total_amt = basic_info["totalWan"]
    central_amt = basic_info["centralWan"]
    self_amt = basic_info["selfWan"]
    local_amt = basic_info["localWan"] or 0.0
    other_amt = basic_info["otherWan"] or 0.0
    p_tot, loc_tot, q_tot = basic_info["budgetPage"], basic_info["budgetLoc"], basic_info["budgetQuote"]

    if total_amt is None:
        total_amt, p_tot, loc_tot, q_tot = find_amount([
            r"(?:项目总经费|经费总额|总预算|总投资)\s*[（(]?(?:万元)?[）)]?\s*[:：]?\s*([0-9][0-9,]*(?:\.\d+)?)\s*(亿元|万元)?",
        ])
    if central_amt is None:
        central_amt, _, _, _ = find_amount([
            r"(?:中央财政(?:专项)?(?:经费|资金)?|国拨经费|申请国拨)\s*[（(]?(?:万元)?[）)]?\s*[:：]?\s*([0-9][0-9,]*(?:\.\d+)?)\s*(亿元|万元)?",
        ])
    if self_amt is None:
        self_amt, _, _, _ = find_amount([
            r"(?:单位自筹资金|自筹经费|其他来源(?:资金|经费)?|企业自筹|配套经费)\s*[（(]?(?:万元)?[）)]?\s*[:：]?\s*([0-9][0-9,]*(?:\.\d+)?)\s*(亿元|万元)?",
        ])

    has_multi_parts = bool(re.search(r"第[一二三四五六]部分", full_text))
    has_part7_budget = bool(re.search(r"第七部分\s*[^\n]{0,12}(?:经费|预算)", full_text))
    has_budget_table = bool(re.search(r"(?:设备费|业务费|劳务费|直接费用|间接费用)\s*[0-9]", full_text))
    if has_multi_parts and not has_part7_budget and not has_budget_table:
        issues.append({
            "ruleId": "XC-BUDGET-MISSING",
            "severity": "CRITICAL",
            "page": p_tot or (blocks[0]["page"] if blocks else None),
            "location": loc_tot or (blocks[0]["location"] if blocks else "word/document.xml"),
            "section": "经费预算",
            "category": "必备预算章节缺失",
            "quote": q_tot or "总预算",
            "shortTitle": "缺第七部分经费预算",
            "briefReason": "全文未检测到“第七部分 经费预算”及科目明细表（设备费/业务费/劳务费），属形式审查重大缺项。",
        })

    if total_amt is not None and central_amt is not None and self_amt is not None:
        non_central = self_amt + local_amt + other_amt
        diff = abs((central_amt + non_central) - total_amt)
        if diff > max(0.5, total_amt * 0.005):
            issues.append({
                "ruleId": "XC-BUDGET-SUM",
                "severity": "CRITICAL",
                "page": p_tot,
                "location": loc_tot,
                "section": "基本信息/经费预算",
                "category": "总经费算术不平",
                "quote": q_tot or str(total_amt),
                "shortTitle": "分项之和不等于总经费",
                "briefReason": f"中央财政({central_amt:g}万)+自筹及其他({non_central:g}万)={central_amt+non_central:g}万，与总经费({total_amt:g}万)相差 {diff:g} 万元。",
            })

    match_ratio = None
    if central_amt and central_amt > 0 and self_amt is not None:
        non_central = self_amt + local_amt + other_amt
        match_ratio = round(non_central / central_amt, 2)
        if min_match_ratio is not None and match_ratio < min_match_ratio:
            issues.append({
                "ruleId": "XC-BUDGET-RATIO",
                "severity": "CRITICAL",
                "page": p_tot,
                "location": loc_tot,
                "section": "基本信息/经费预算",
                "category": "自筹配套比例不达标",
                "quote": q_tot or str(self_amt),
                "shortTitle": "自筹配套比例不足",
                "briefReason": f"配套/国拨比例为 {match_ratio:.2f}:1（{non_central:g}万/{central_amt:g}万），低于最低配套要求 {min_match_ratio:g}:1。",
            })

    task_budgets = {}
    for blk in blocks:
        for m in re.finditer(
            r"课题\s*([1-9])[^\n]{0,40}?(?:总经费|经费|预算)\s*[:：]?\s*([0-9][0-9,]*(?:\.\d+)?)\s*(亿元|万元)",
            blk["text"],
        ):
            t_no = int(m.group(1))
            amt = parse_wan_amount(m.group(2), m.group(3))
            if t_no not in task_budgets and amt > 0:
                task_budgets[t_no] = (amt, blk["page"], blk["location"], m.group(0)[:28])

    task_sum = round(sum(v[0] for v in task_budgets.values()), 2) if task_budgets else None
    if total_amt is not None and len(task_budgets) >= 2 and task_sum is not None:
        diff_t = abs(task_sum - total_amt)
        if diff_t > max(1.0, total_amt * 0.01):
            first_t = sorted(task_budgets.items())[0][1]
            issues.append({
                "ruleId": "XC-BUDGET-TASK-SUM",
                "severity": "HIGH",
                "page": first_t[1],
                "location": first_t[2],
                "section": "课题经费分解",
                "category": "课题预算合计不平",
                "quote": first_t[3],
                "shortTitle": "各课题预算合计不平",
                "briefReason": f"已抽取 {len(task_budgets)} 个课题预算合计 {task_sum:g} 万元，与项目总经费 {total_amt:g} 万元存在 {diff_t:g} 万元差额。",
            })

    stats = {
        "totalBudgetWan": total_amt,
        "centralBudgetWan": central_amt,
        "selfFundedWan": self_amt,
        "selfToCentralRatio": match_ratio,
        "taskBudgetsWan": {f"课题{k}": v[0] for k, v in sorted(task_budgets.items())},
        "taskBudgetSumWan": task_sum,
        "hasPart7Budget": has_part7_budget or has_budget_table,
    }
    return issues, stats


def _title_chars(s):
    return set(re.findall(r"[\u4e00-\u9fffA-Za-z0-9]", s or ""))


def _jaccard(a, b):
    if not a or not b:
        return 0.0
    return len(a & b) / float(len(a | b))


def check_consistency(blocks, basic_info, member_names):
    issues = []

    # 1) 项目名称指南编号污染检查
    pname = basic_info["projectName"]
    p_pn, loc_pn = basic_info["projectNamePage"], basic_info["projectNameLoc"]
    if not pname:
        for blk in blocks[: min(len(blocks), 5)]:
            m_pn = re.search(r"项目名称\s*[:：]?\s*([^\n]{4,80})", blk["text"])
            if m_pn:
                pname = m_pn.group(1).strip()
                p_pn, loc_pn = blk["page"], blk["location"]
                break
    if pname and re.match(r"^(?:指南\s*)?\d+\.\d+(?:\.\d+)?\s+", pname):
        issues.append({
            "ruleId": "XC-NAME-GUIDE",
            "severity": "HIGH",
            "page": p_pn,
            "location": loc_pn,
            "section": "封面/基本信息表",
            "category": "项目名称含指南编号",
            "quote": pname[:28],
            "shortTitle": "项目名误抄指南编号",
            "briefReason": f"项目名称“{pname[:24]}…”误带入指南方向编号，应删除编号仅保留规范项目名称。",
        })

    # 2) 牵头单位法定代表人一致性检查
    lead_unit = basic_info["leadUnit"] or ""
    if not lead_unit:
        for blk in blocks[: min(len(blocks), 5)]:
            m_lu = re.search(
                r"(?:牵头(?:申报)?单位|项目牵头单位)\s*(?:名称)?\s*[:：]?\s*([\u4e00-\u9fff()（）]{4,30}(?:有限公司|大学|学院|研究院|研究所|中心|集团))",
                blk["text"],
            )
            if m_lu:
                lead_unit = m_lu.group(1).strip()
                break

    lead_legal_reps = []
    if basic_info["basicLegalRep"]:
        lead_legal_reps.append((
            basic_info["basicLegalRep"],
            basic_info["basicLegalRepPage"],
            basic_info["basicLegalRepLoc"],
            basic_info["basicLegalRep"],
        ))

    for blk in blocks:
        lines = blk["lines"]
        page = blk["page"]
        in_front = (page is not None and page <= 5) or (page is None)
        for i, ln in enumerate(lines):
            m_lr = re.search(
                r"法定代表人(?:（签章）|\(签章\)|（签字）|\(签字\))?\s*[:：]\s*([\u4e00-\u9fff]{2,4})",
                ln,
            )
            if not m_lr and re.fullmatch(r"法定代表人(?:[（(][^）)]{0,6}[）)])?[:：]?", ln.strip()):
                if i + 1 < len(lines) and is_valid_cn_name(lines[i + 1].strip()):
                    m_lr = re.match(r"^([\u4e00-\u9fff]{2,4})$", lines[i + 1].strip())
            if not m_lr:
                continue
            rep = m_lr.group(1).strip()
            if not is_valid_cn_name(rep):
                continue
            ctx = "\n".join(lines[max(0, i - 6) : min(len(lines), i + 4)])
            is_lead_ctx = in_front or (lead_unit and lead_unit in ctx and "乙方" not in ctx) or ("牵头单位" in ctx and "乙方" not in ctx[:30])
            if is_lead_ctx:
                lead_legal_reps.append((rep, page, blk["location"], rep))

    unique_lead_reps = []
    for rep, pno, loc, q in lead_legal_reps:
        if rep not in [x[0] for x in unique_lead_reps]:
            unique_lead_reps.append((rep, pno, loc, q))
    if len(unique_lead_reps) >= 2:
        names_desc = " / ".join(f"{r[0]}({r[2]})" for r in unique_lead_reps[:4])
        first_r = unique_lead_reps[0]
        issues.append({
            "ruleId": "XC-LEGAL-REP-MISMATCH",
            "severity": "CRITICAL",
            "page": first_r[1],
            "location": first_r[2],
            "section": "基本信息/协议签章",
            "category": "法定代表人前后不一致",
            "quote": first_r[0],
            "shortTitle": "牵头单位法人前后矛盾",
            "briefReason": f"牵头单位法定代表人出现多个不同姓名：{names_desc}，与营业执照/公章冲突属形式审查一票否决项。",
        })

    # 3) 课题 1-N 标题跨章节写反检测
    task_mentions = defaultdict(list)
    for blk in blocks:
        for ln in blk["lines"]:
            m_t = re.match(r"^课题\s*([1-9])\s*[：:]\s*([^\n]{6,48})$", ln.strip())
            if m_t:
                t_no = int(m_t.group(1))
                t_title = re.sub(r"[（(].*?[）)]", "", m_t.group(2)).strip(" ：:。；，")
                if len(t_title) >= 5:
                    task_mentions[t_no].append((t_title, blk["page"], blk["location"], ln.strip()[:36]))

    canonical = {}
    for t_no, occs in task_mentions.items():
        if occs:
            canonical[t_no] = (occs[0][0], _title_chars(occs[0][0]))

    reported_swaps = set()
    for t_no, occs in task_mentions.items():
        base_title, base_set = canonical[t_no]
        for title, pno, loc, raw_ln in occs[1:]:
            cur_set = _title_chars(title)
            sim_self = _jaccard(cur_set, base_set)
            if sim_self < 0.30:
                for other_no, (other_t, other_set) in canonical.items():
                    if other_no == t_no:
                        continue
                    if _jaccard(cur_set, other_set) >= 0.45:
                        key = (t_no, pno, loc)
                        if key not in reported_swaps:
                            reported_swaps.add(key)
                            issues.append({
                                "ruleId": "XC-TASK-SWAP",
                                "severity": "CRITICAL",
                                "page": pno,
                                "location": loc,
                                "section": "课题设置/进度安排",
                                "category": "跨章节课题编号写反",
                                "quote": raw_ln[:28],
                                "shortTitle": f"课题{t_no}与课题{other_no}写反",
                                "briefReason": f"此处“课题{t_no}”内容与前文“课题{other_no}（{other_t[:14]}…）”高度重合，疑似课题编号前后颠倒。",
                            })
                        break

    # 4) 签字课题负责人是否缺失于团队表
    if len(member_names) >= 5:
        member_set = set(member_names)
        missing_signers = {}
        for blk in blocks:
            for ln in blk["lines"]:
                m_s = re.search(
                    r"课题(?:（任务）|\(任务\))?负责人(?:（签字）|\(签字\))?\s*[:：]\s*([\u4e00-\u9fff]{2,4})",
                    ln,
                )
                if m_s:
                    nm = m_s.group(1).strip()
                    if is_valid_cn_name(nm) and nm not in member_set and nm not in missing_signers:
                        missing_signers[nm] = (blk["page"], blk["location"])
        for nm, (pno, loc) in missing_signers.items():
            issues.append({
                "ruleId": "XC-LEAD-NOT-IN-TEAM",
                "severity": "HIGH",
                "page": pno,
                "location": loc,
                "section": "联合协议/签章页",
                "category": "签字人不在项目团队表",
                "quote": nm,
                "shortTitle": "签字负责人不在团队表",
                "briefReason": f"协议/附件中签字的课题负责人“{nm}”未出现在项目主要参与人员名单中，存在重大一致性缺陷。",
            })

    stats = {
        "detectedLeadUnit": lead_unit or None,
        "leadLegalRepsDetected": [r[0] for r in unique_lead_reps],
        "taskIndicesTracked": sorted(task_mentions.keys()),
    }
    return issues, stats


def check_refs(blocks, ref_year):
    issues = []
    standards = []
    patents = []
    dois = []
    vague_locs = []

    for blk in blocks:
        txt = blk["text"]
        for m in STD_CODE_RE.finditer(txt):
            code, yr = m.group(1), int(m.group(2))
            standards.append((code, yr, blk["page"], blk["location"]))
            if yr < 1950 or yr > ref_year + 1:
                issues.append({
                    "ruleId": "XC-STD-YEAR",
                    "severity": "HIGH",
                    "page": blk["page"],
                    "location": blk["location"],
                    "section": "标准与引用",
                    "category": "标准编号年份异常",
                    "quote": code,
                    "shortTitle": "标准号年份异常",
                    "briefReason": f"标准编号“{code}”年份({yr})超出合理区间，疑似 AI 幻觉或笔误，须人工回源核验。",
                })
        for m in PATENT_RE.finditer(txt):
            pat = re.sub(r"\s+", "", m.group(1))
            patents.append((pat, blk["page"], blk["location"]))
            digits = re.sub(r"^(?:CN|ZL)", "", pat).split(".")[0]
            digits = re.sub(r"[A-Za-z]+$", "", digits)
            if len(digits) not in (8, 9, 12, 13):
                issues.append({
                    "ruleId": "XC-PATENT-FMT",
                    "severity": "HIGH",
                    "page": blk["page"],
                    "location": blk["location"],
                    "section": "代表性成果/专利",
                    "category": "专利编号格式异常",
                    "quote": m.group(1),
                    "shortTitle": "专利号位数格式异常",
                    "briefReason": f"专利号“{pat}”主体数字位数为 {len(digits)} 位（中国专利号常规为 8/9/12/13 位），须核验真伪。",
                })
        for m in DOI_RE.finditer(txt):
            dois.append(m.group(1))
        for m in VAGUE_STD_RE.finditer(txt):
            vague_locs.append((m.group(0), blk["page"], blk["location"]))

    if vague_locs and len(standards) == 0:
        q0, p0, loc0 = vague_locs[0]
        issues.append({
            "ruleId": "XC-STD-VAGUE",
            "severity": "INFO",
            "page": p0,
            "location": loc0,
            "section": "标准与安全合规",
            "category": "标准依据空泛回避",
            "quote": q0,
            "shortTitle": "空泛写相关标准缺国标号",
            "briefReason": f"正文多次写“{q0}”但全文未见任何具体国标/行标编号（GB/T、DL/T 等），建议补充明确标准号。",
        })

    stats = {
        "standardCount": len(set(s[0] for s in standards)),
        "patentCount": len(set(p[0] for p in patents)),
        "doiCount": len(set(dois)),
        "vagueStandardMentions": len(vague_locs),
    }
    return issues, stats


NONMONETARY_SELF_FUND_RE = re.compile(
    r"(?:(?:现有|存量|既有)(?:设备|仪器|固定资产|厂房|土地)[^\n。；]{0,12}(?:折价|作价|折旧|估值|充抵)[^\n。；]{0,12}(?:自筹|配套|其他来源)"
    r"|(?:实物出资|专利作价|无形资产估值)[^\n。；]{0,12}(?:自筹|配套|其他来源))"
)
VOLUNTEER_APPT_RE = re.compile(r"(?:志愿性服务|无偿志愿|不支付聘任费|不支付报酬[^\n。；]{0,8}聘任)")
INVALID_SEAL_RE = re.compile(r"(?:合同专用章|财务专用章|投标专用章|业务专用章)")
SAMPLE_ONLY_RE = re.compile(r"(?:仅对来样负责|样品由委托方自送)")
NEGATION_PREFIX_RE = re.compile(r"(?:不得|严禁|禁止|不能|不可|取消|而非|替代)\s*$")


def check_attachment_redlines(blocks):
    """v2.1 新增：基于 Deep Research 附件验真红线的 4 项高置信确定性拦截。"""
    issues = []
    seen_rules = set()
    counts = Counter()

    rules_spec = [
        (
            "XC-FUND-NONMONETARY", "CRITICAL", "经费预算/自筹证明", "非货币资产折价充抵自筹",
            "禁止非货币资产充抵自筹", NONMONETARY_SELF_FUND_RE,
            "依据财教〔2025〕2号第22条（FUND-01），严禁使用现有设备/厂房/专利等非货币资产折价充抵自筹资金。",
        ),
        (
            "XC-LEGAL-VOLUNTEER", "CRITICAL", "聘任协议/人员附件", "跨单位无偿志愿聘任高危",
            "无偿志愿聘任协议高危", VOLUNTEER_APPT_RE,
            "依据 LEGAL-08 跨单位负责人聘任合规红线，聘任协议含“无偿/志愿性服务/不支付聘任费”条款极易触发挂名否决，须改签正式劳动或双聘协议。",
        ),
        (
            "XC-LEGAL-STAMP", "CRITICAL", "协议/承诺书签章", "误用非法人行政公章",
            "疑似误用非法人公章", INVALID_SEAL_RE,
            "依据 LEGAL-01 签章刚性红线，国家级科技项目核心协议与承诺书须加盖独立法人行政公章，不得以合同专用章/财务章/业务章替代。",
        ),
        (
            "XC-TEST-SAMPLEONLY", "HIGH", "第三方检测/验收附件", "委托送检免责替代现场测试",
            "检测报告仅对来样负责", SAMPLE_ONLY_RE,
            "依据市场监管总局令第101号第10条（TEST-06），重大示范验证与装备考核不得以“仅对来样负责”的委托送检报告替代抽样封样与现场见证测试。",
        ),
    ]

    for blk in blocks:
        txt = blk["text"]
        for rid, sev, sec, cat, stitle, regex, reason in rules_spec:
            for m in regex.finditer(txt):
                prefix = txt[max(0, m.start() - 12) : m.start()]
                if NEGATION_PREFIX_RE.search(prefix):
                    continue
                counts[rid] += 1
                key = (rid, blk["page"], blk["location"])
                if key in seen_rules:
                    continue
                seen_rules.add(key)
                issues.append({
                    "ruleId": rid,
                    "severity": sev,
                    "page": blk["page"],
                    "location": blk["location"],
                    "section": sec,
                    "category": cat,
                    "quote": m.group(0)[:36],
                    "shortTitle": stitle,
                    "briefReason": reason,
                })
                break

    stats = {
        "nonMonetarySelfFundHits": counts.get("XC-FUND-NONMONETARY", 0),
        "volunteerAppointmentHits": counts.get("XC-LEGAL-VOLUNTEER", 0),
        "invalidSealHits": counts.get("XC-LEGAL-STAMP", 0),
        "sampleOnlyTestHits": counts.get("XC-TEST-SAMPLEONLY", 0),
    }
    return issues, stats


def build_findings_payload(source_file, doc_type, all_issues, include_info=False):
    selected = [
        it for it in all_issues
        if include_info or it["severity"] in ("CRITICAL", "HIGH")
    ]
    findings = []
    for idx, it in enumerate(selected, start=1):
        findings.append({
            "id": f"XC-{idx:02d}",
            "page": it["page"] if doc_type == "pdf" else None,
            "location": it["location"],
            "section": it.get("section", ""),
            "severity": it["severity"],
            "category": it.get("category", "确定性交叉核验"),
            "targetType": "text",
            "quote": it["quote"],
            "contextBefore": "",
            "contextAfter": "",
            "shortTitle": it["shortTitle"][:14],
            "briefReason": it["briefReason"],
            "detailComment": f"核验规则：{it['ruleId']}（{it.get('category', '')}）\n位置：{it['location']}\n说明：{it['briefReason']}",
            "source": "crosscheck",
            "ruleId": it["ruleId"],
        })
    payload = {
        "meta": {
            "sourceFile": os.path.abspath(source_file),
            "docType": doc_type,
            "profile": "grant-proposal",
            "scope": os.path.basename(source_file),
            "auditedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(),
        },
        "findings": findings,
    }
    return scrub_obj(payload)


def format_human_report(report):
    lines = []
    meta = report["meta"]
    lines.append(f"=== 申报书确定性交叉核验报告: {os.path.basename(meta['sourceFile'])} ===")
    lines.append(
        f"文档类型: {meta['docType']} | 基准年: {meta['refYear']} | 估算执行期: {meta['durationYears']} 年"
    )
    cnt = report["summary"]
    lines.append(
        f"检出总计: {cnt['totalIssues']} 项（CRITICAL={cnt['critical']} / HIGH={cnt['high']} / INFO={cnt['info']}）"
    )

    t = report["stats"]["team"]
    lines.append(
        f"\n[团队定量] 唯一成员: {t['uniqueMemberCount']} 人 | 职称分布: {t['titleDistribution']} | "
        f"解析人月: {t['parsedPersonMonthCount']} 人 | 专业复核线索: {t['offtopicMajorClues']} 条"
    )
    b = report["stats"]["budget"]
    lines.append(
        f"[经费预算] 总经费: {b['totalBudgetWan']}万 | 国拨: {b['centralBudgetWan']}万 | 自筹: {b['selfFundedWan']}万 | "
        f"配套/国拨比: {b['selfToCentralRatio']} | 第七部分预算表: {'有' if b['hasPart7Budget'] else '缺失'}"
    )
    c = report["stats"]["consistency"]
    lines.append(
        f"[实体一致] 牵头单位: {c['detectedLeadUnit']} | 检出法人名: {c['leadLegalRepsDetected']} | 追踪课题号: {c['taskIndicesTracked']}"
    )
    r = report["stats"]["refs"]
    lines.append(
        f"[标准引文] 具体标准号: {r['standardCount']} | 专利号: {r['patentCount']} | DOI: {r['doiCount']} | 空泛标准表述: {r['vagueStandardMentions']}"
    )
    a = report["stats"].get("attachments", {})
    if a:
        lines.append(
            f"[附件红线] 非货币自筹: {a.get('nonMonetarySelfFundHits', 0)} | 无偿志愿聘任: {a.get('volunteerAppointmentHits', 0)} | "
            f"非法人公章: {a.get('invalidSealHits', 0)} | 仅对来样负责: {a.get('sampleOnlyTestHits', 0)}"
        )

    if report["issues"]:
        lines.append("\n[问题明细（身份证号已全链路强制脱敏）]")
        for i, it in enumerate(report["issues"], start=1):
            lines.append(
                f"  {i:02d}. [{it['severity']}] {it['location']} | {it['ruleId']} | {it['shortTitle']}: {it['briefReason']}"
            )
    else:
        lines.append("\n未检出确定性硬冲突或异常线索。")
    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(description="科技项目申报书确定性交叉核验引擎 (v2.1)")
    parser.add_argument("input", help="目标申报书路径（支持 .pdf / .docx）")
    parser.add_argument("--ref-year", type=int, default=datetime.datetime.now().year, help="申报基准年份（默认当年）")
    parser.add_argument("--duration-years", type=float, help="显式指定项目执行年限（默认自动识别或 3 年）")
    parser.add_argument("--min-match-ratio", type=float, help="可选：最低自筹/中央财政配套比例（如 2.0 或 3.0）")
    parser.add_argument("--include-info", action="store_true", help="--findings-out 时连同启发式 INFO 线索一并导出至标黄层（默认仅导 CRITICAL/HIGH）")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出核验报告")
    parser.add_argument("--out", help="将核验报告写入指定文件")
    parser.add_argument("--findings-out", help="导出符合 findings.schema.json v1.1 的 JSON（可直通 pdf_annotate.py / docx_annotate.py）")
    args = parser.parse_args()

    if not os.path.isfile(args.input):
        sys.stderr.write(f"文件不存在: {args.input}\n")
        sys.exit(2)

    try:
        doc_type, blocks, tables = load_document(args.input)
    except Exception as exc:
        sys.stderr.write(f"读取文档失败: {exc}\n")
        sys.exit(2)

    full_text = "\n".join(b["text"] for b in blocks)
    duration_years = detect_duration_years(full_text, args.duration_years)
    basic_info = extract_basic_info_from_tables(tables)

    team_issues, team_stats = check_team(blocks, tables, args.ref_year, duration_years)
    budget_issues, budget_stats = check_budget(blocks, basic_info, full_text, args.min_match_ratio)
    cons_issues, cons_stats = check_consistency(blocks, basic_info, team_stats["memberNames"])
    ref_issues, ref_stats = check_refs(blocks, args.ref_year)
    att_issues, att_stats = check_attachment_redlines(blocks)

    all_issues = team_issues + budget_issues + cons_issues + ref_issues + att_issues
    sev_order = {"CRITICAL": 0, "HIGH": 1, "INFO": 2}
    all_issues.sort(key=lambda x: (sev_order.get(x["severity"], 9), x["page"] or 0, x["ruleId"]))

    report = scrub_obj({
        "meta": {
            "sourceFile": os.path.abspath(args.input),
            "docType": doc_type,
            "refYear": args.ref_year,
            "durationYears": duration_years,
            "minMatchRatio": args.min_match_ratio,
            "checkedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(),
        },
        "summary": {
            "totalIssues": len(all_issues),
            "critical": sum(1 for x in all_issues if x["severity"] == "CRITICAL"),
            "high": sum(1 for x in all_issues if x["severity"] == "HIGH"),
            "info": sum(1 for x in all_issues if x["severity"] == "INFO"),
        },
        "stats": {
            "team": {k: v for k, v in team_stats.items() if k != "memberNames"},
            "budget": budget_stats,
            "consistency": cons_stats,
            "refs": ref_stats,
            "attachments": att_stats,
        },
        "issues": all_issues,
    })

    if args.findings_out:
        payload = build_findings_payload(args.input, doc_type, all_issues, include_info=args.include_info)
        os.makedirs(os.path.dirname(os.path.abspath(args.findings_out)), exist_ok=True)
        with open(args.findings_out, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)

    out_text = json.dumps(report, ensure_ascii=False, indent=2) if args.json else format_human_report(report)
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(out_text)
        print(f"已输出确定性交叉核验报告至: {args.out}")
    else:
        print(out_text)


if __name__ == "__main__":
    main()
