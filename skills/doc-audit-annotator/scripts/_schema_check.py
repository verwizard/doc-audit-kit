#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
_schema_check.py
统一 findings.json 运行时校验模块（doc-audit-kit v2.0 核心共享库）

兼容 jsonschema 3.2+ (Draft-07) 与无第三方依赖的纯 Python 回退校验。
"""

import json
import os

VALID_SEVERITIES = {"CRITICAL", "HIGH", "INFO"}
VALID_TARGET_TYPES = {"text", "image_region", "page_banner", "table_cell", "document_banner"}
VALID_SOURCES = {"hard-scan", "crosscheck", "semantic-audit", "manual"}


class FindingsValidationError(ValueError):
    """findings.json 结构或业务语义校验失败。"""


def _schema_path():
    here = os.path.dirname(os.path.abspath(__file__))
    return os.path.normpath(os.path.join(here, "..", "schemas", "findings.schema.json"))


def _validate_with_jsonschema(data):
    try:
        import jsonschema
    except ImportError:
        return []

    sp = _schema_path()
    if not os.path.isfile(sp):
        return []

    with open(sp, "r", encoding="utf-8-sig") as f:
        schema = json.load(f)

    validator = jsonschema.Draft7Validator(schema)
    errors = []
    for err in sorted(validator.iter_errors(data), key=lambda e: list(e.path)):
        loc = ".".join(str(p) for p in err.path) or "<root>"
        errors.append(f"[Schema] {loc}: {err.message}")
    return errors


def _validate_fallback(data):
    errors = []
    if not isinstance(data, dict):
        return ["[结构] 根节点必须是 JSON 对象"]

    meta = data.get("meta")
    if not isinstance(meta, dict):
        errors.append("[结构] 缺少 meta 对象")
    elif not isinstance(meta.get("sourceFile"), str) or not meta.get("sourceFile").strip():
        errors.append("[结构] meta.sourceFile 必须为非空字符串")

    findings = data.get("findings")
    if not isinstance(findings, list):
        errors.append("[结构] 缺少 findings 数组")
        return errors

    for idx, item in enumerate(findings):
        tag = f"findings[{idx}]"
        if not isinstance(item, dict):
            errors.append(f"[结构] {tag} 必须是对象")
            continue
        for req in ("id", "severity", "targetType", "shortTitle", "briefReason"):
            if req not in item or item[req] is None:
                errors.append(f"[必填缺失] {tag}.{req} 缺失")
        sev = str(item.get("severity", "")).upper()
        if sev and sev not in VALID_SEVERITIES:
            errors.append(f"[枚举非法] {tag}.severity={item.get('severity')!r}，允许: {sorted(VALID_SEVERITIES)}")
        tt = item.get("targetType")
        if tt and tt not in VALID_TARGET_TYPES:
            errors.append(f"[枚举非法] {tag}.targetType={tt!r}，允许: {sorted(VALID_TARGET_TYPES)}")
        src = item.get("source")
        if src is not None and src not in VALID_SOURCES:
            errors.append(f"[枚举非法] {tag}.source={src!r}，允许: {sorted(VALID_SOURCES)}")
        bbox = item.get("bbox")
        if bbox is not None:
            if not (isinstance(bbox, list) and len(bbox) == 4 and all(isinstance(v, (int, float)) for v in bbox)):
                errors.append(f"[类型错误] {tag}.bbox 必须是 4 个数字组成的数组")
    return errors


def validate_findings_data(data, mode="any"):
    """校验 findings 数据对象；mode 可选 'any' / 'pdf' / 'docx' / 'report'。"""
    errors = _validate_with_jsonschema(data)
    if not errors:
        # 即使 jsonschema 不可用，也执行基础回退检查
        if not isinstance(data, dict) or not isinstance(data.get("findings"), list):
            errors.extend(_validate_fallback(data))
    # 无论 jsonschema 是否存在，都做业务语义检查
    if isinstance(data, dict) and isinstance(data.get("findings"), list):
        for idx, item in enumerate(data["findings"]):
            if not isinstance(item, dict):
                continue
            fid = item.get("id", f"#{idx}")
            tag = f"findings[{idx}](id={fid})"
            tt = item.get("targetType", "text")
            if tt in ("text", "table_cell"):
                q = item.get("quote")
                if not isinstance(q, str) or not q.strip():
                    errors.append(f"[语义] {tag}: targetType='{tt}' 时必须提供非空 quote 原文")
            if mode == "pdf":
                p = item.get("page")
                if not isinstance(p, int) or isinstance(p, bool) or p < 1:
                    errors.append(f"[语义] {tag}: PDF 渲染模式要求 page 为 >=1 的整数（当前: {p!r}）")
            elif mode == "docx":
                if tt == "image_region":
                    errors.append(f"[语义] {tag}: Word (.docx) 标注暂不支持 targetType='image_region'")

    if errors:
        msg = "findings.json 校验失败（共 {} 项）：\n  - {}".format(
            len(errors), "\n  - ".join(errors[:15])
        )
        if len(errors) > 15:
            msg += f"\n  ... 另有 {len(errors) - 15} 项错误已省略"
        raise FindingsValidationError(msg)
    return data


def load_and_validate_findings(file_path, mode="any"):
    """读取 UTF-8/UTF-8-BOM JSON 文件并校验，返回解析后的 dict。"""
    with open(file_path, "r", encoding="utf-8-sig") as f:
        data = json.load(f)
    return validate_findings_data(data, mode=mode)
