#!/usr/bin/env node
/**
 * scan-ai-residue.mjs (doc-audit-kit v2.0)
 * 零 npm 依赖 AI 生成内容硬扫描脚本（支持 Markdown / TXT / HTML / TeX / Word .docx / PDF .pdf）
 *
 * 用法：
 *   node scan-ai-residue.mjs <文件或目录...> [选项]
 *
 * 选项：
 *   --strict                   将 WARN 级告警也视为拦截失败（退出码 1）
 *   --profile <name>           按文体 Profile 过滤专属规则（如 grant-proposal / general-formal）
 *   --no-annots                扫描 PDF 时跳过批注注释层（避免对已标注副本自激误报）
 *   --json                     输出机器可读的 JSON 结果
 *   --report <file.md>         将扫描结果写入 Markdown 报告文件
 *   --findings-out <file.json> 导出符合 doc-audit-kit/findings/v1.1 协议的 JSON（可直通 pdf_annotate.py / docx_annotate.py）
 *   --rules <rules.json>       使用自定义规则词典
 *   --include-code-blocks      同时扫描 Markdown 代码块内部（默认跳过代码块以降低误报）
 *   --help                     显示帮助
 *
 * 退出码：
 *   0 = 通过（无 BLOCK；--strict 模式下无 BLOCK 且无 WARN）
 *   1 = 拦截失败（存在未清理的 AI 提示词/自检批注/占位符/待核实/裸 Markdown 残留）
 *   2 = 参数错误或文件读取异常
 */

import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DEFAULT_RULES_PATH = path.join(__dirname, "ai-residue-rules.json");

function parseArgs(argv) {
  const opts = {
    targets: [],
    strict: false,
    profile: null,
    noAnnots: false,
    json: false,
    reportPath: null,
    findingsOutPath: null,
    rulesPath: DEFAULT_RULES_PATH,
    includeCodeBlocks: false,
    help: false,
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "--strict") {
      opts.strict = true;
    } else if (arg === "--no-annots") {
      opts.noAnnots = true;
    } else if (arg === "--json") {
      opts.json = true;
    } else if (arg === "--include-code-blocks") {
      opts.includeCodeBlocks = true;
    } else if (arg === "--help" || arg === "-h") {
      opts.help = true;
    } else if (arg === "--profile") {
      opts.profile = argv[++i];
      if (!opts.profile) throw new Error("--profile 缺少文体名称参数");
    } else if (arg === "--report") {
      opts.reportPath = argv[++i];
      if (!opts.reportPath) throw new Error("--report 缺少输出路径参数");
    } else if (arg === "--findings-out") {
      opts.findingsOutPath = argv[++i];
      if (!opts.findingsOutPath) throw new Error("--findings-out 缺少输出路径参数");
    } else if (arg === "--rules") {
      opts.rulesPath = argv[++i];
      if (!opts.rulesPath) throw new Error("--rules 缺少规则文件路径参数");
    } else if (arg.startsWith("-")) {
      throw new Error(`未知选项: ${arg}`);
    } else {
      opts.targets.push(arg);
    }
  }
  return opts;
}

function printHelp() {
  console.log(`AI 生成内容硬扫描工具 (doc-audit-kit / scan-ai-residue v2.0)

用法:
  node scan-ai-residue.mjs <文件或目录...> [选项]

选项:
  --strict                   将 WARN 也作为拦截失败项（退出码 1）
  --profile <name>           按文体 Profile 过滤专属规则（如 grant-proposal / general-formal）
  --no-annots                扫描 PDF 时跳过批注注释层
  --json                     输出 JSON 格式结果
  --report <file.md>         生成 Markdown 体检报告
  --findings-out <file.json> 导出标准 findings.json v1.1（供 pdf_annotate.py / docx_annotate.py 直通标注）
  --rules <rules.json>       指定自定义规则文件（默认同目录 ai-residue-rules.json）
  --include-code-blocks      扫描 Markdown 代码块内部（默认跳过）
  -h, --help                 显示此帮助信息

豁免语法:
  在确需保留示例的文本行末尾添加 <!-- ai-audit-ignore --> 可跳过该行检测。`);
}

function loadRules(rulesPath) {
  const raw = fs.readFileSync(rulesPath, "utf8").replace(/^\uFEFF/, "");
  const config = JSON.parse(raw);
  const compiledRules = config.rules.map((rule) => ({
    ...rule,
    extensions: rule.extensions
      ? new Set(rule.extensions.map((e) => e.toLowerCase()))
      : null,
    profiles: rule.profiles
      ? new Set(rule.profiles.map((p) => p.toLowerCase()))
      : null,
    regexes: rule.patterns.map((p) => new RegExp(p, "giu")),
  }));
  const allowlistRegexes = (config.allowlistPatterns || []).map(
    (p) => new RegExp(p, "iu"),
  );
  return {
    ignoreDirs: new Set(config.ignoreDirs || []),
    ignoreFiles: new Set((config.ignoreFiles || []).map((f) => f.toLowerCase())),
    supportedExtensions: new Set(
      (config.supportedExtensions || []).map((e) => e.toLowerCase()),
    ),
    allowlistRegexes,
    rules: compiledRules,
  };
}

function decodeXmlEntities(str) {
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      try {
        return String.fromCodePoint(parseInt(hex, 16));
      } catch {
        return "";
      }
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      try {
        return String.fromCodePoint(parseInt(dec, 10));
      } catch {
        return "";
      }
    })
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

/**
 * 零依赖读取 .docx (ZIP) 内的 XML 文本（含正文 document.xml、页眉页脚、批注、脚注、尾注）
 * 自动剔除 Word 修订模式下已删除的 <w:del>...</w:del> 节点，避免误报历史草稿。
 */
function extractDocxLines(filePath) {
  const buf = fs.readFileSync(filePath);
  let eocdOffset = -1;
  const minOffset = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minOffset; i -= 1) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error(`不是有效的 .docx (ZIP) 文件: ${filePath}`);
  }

  const cdEntries = buf.readUInt16LE(eocdOffset + 10);
  const cdOffset = buf.readUInt32LE(eocdOffset + 16);

  const xmlParts = [];
  let ptr = cdOffset;
  for (let idx = 0; idx < cdEntries; idx += 1) {
    if (buf.readUInt32LE(ptr) !== 0x02014b50) break;
    const compressionMethod = buf.readUInt16LE(ptr + 10);
    const compressedSize = buf.readUInt32LE(ptr + 20);
    const fileNameLen = buf.readUInt16LE(ptr + 28);
    const extraLen = buf.readUInt16LE(ptr + 30);
    const commentLen = buf.readUInt16LE(ptr + 32);
    const localHeaderOffset = buf.readUInt32LE(ptr + 42);
    const entryName = buf
      .subarray(ptr + 46, ptr + 46 + fileNameLen)
      .toString("utf8");
    ptr += 46 + fileNameLen + extraLen + commentLen;

    const isTargetXml =
      entryName === "word/document.xml" ||
      entryName === "word/comments.xml" ||
      entryName === "word/footnotes.xml" ||
      entryName === "word/endnotes.xml" ||
      /^word\/(?:header|footer)\d*\.xml$/i.test(entryName);

    if (!isTargetXml) continue;

    if (buf.readUInt32LE(localHeaderOffset) !== 0x04034b50) continue;
    const lhNameLen = buf.readUInt16LE(localHeaderOffset + 26);
    const lhExtraLen = buf.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const compressed = buf.subarray(dataStart, dataStart + compressedSize);

    let xmlBytes;
    if (compressionMethod === 0) {
      xmlBytes = compressed;
    } else if (compressionMethod === 8) {
      xmlBytes = zlib.inflateRawSync(compressed);
    } else {
      continue;
    }
    xmlParts.push({ name: entryName, xml: xmlBytes.toString("utf8") });
  }

  // 稳定排序：document.xml 优先，其次 footnotes/endnotes/header/footer/comments
  const partOrder = (name) => {
    if (name === "word/document.xml") return 0;
    if (name === "word/footnotes.xml") return 1;
    if (name === "word/endnotes.xml") return 2;
    if (name.startsWith("word/header")) return 3;
    if (name.startsWith("word/footer")) return 4;
    return 5;
  };
  xmlParts.sort((a, b) => partOrder(a.name) - partOrder(b.name) || a.name.localeCompare(b.name));

  const lines = [];
  for (const part of xmlParts) {
    // 剔除 Word 修订模式下已删除的 <w:del>...</w:del> 及 <w:moveFrom>...</w:moveFrom>
    const cleanedXml = part.xml
      .replace(/<w:del\b[\s\S]*?<\/w:del>/gi, "")
      .replace(/<w:moveFrom\b[\s\S]*?<\/w:moveFrom>/gi, "");

    // 跳过 DocAuditKit 自身写入的批注，防止对标注版 .docx 自激误报
    if (part.name === "word/comments.xml") {
      const commentBlocks = cleanedXml.match(/<w:comment\b[\s\S]*?<\/w:comment>/gi) || [];
      let cIdx = 0;
      for (const blk of commentBlocks) {
        if (/w:author="DocAuditKit"/i.test(blk)) continue;
        const text = decodeXmlEntities(
          blk
            .replace(/<w:tab[^>]*\/>/gi, "\t")
            .replace(/<w:br[^>]*\/>/gi, " ")
            .replace(/<[^>]+>/g, ""),
        ).trim();
        if (!text) continue;
        cIdx += 1;
        lines.push({
          location: `${part.name}#C${cIdx}`,
          lineNo: cIdx,
          text,
        });
      }
      continue;
    }

    const paragraphs = cleanedXml.split(/<\/w:p>/i);
    let paraNum = 0;
    for (const para of paragraphs) {
      // 仅处理真正包含 <w:p 的段落块
      if (!/<w:p(?:\s|>)/i.test(para)) continue;
      paraNum += 1;
      const text = decodeXmlEntities(
        para
          .replace(/<w:tab[^>]*\/>/gi, "\t")
          .replace(/<w:br[^>]*\/>/gi, " ")
          .replace(/<[^>]+>/g, ""),
      ).trim();
      if (!text) continue;
      lines.push({
        location: `${part.name}#P${paraNum}`,
        lineNo: paraNum,
        text,
      });
    }
  }
  return { lines, warnings: [] };
}

const PDF_PYTHON_EXTRACTOR = String.raw`
import json, re, sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

pdf_path = sys.argv[1]
skip_annots = len(sys.argv) > 2 and sys.argv[2] == "1"

CJK_RE = re.compile(r"[\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef]")
HEADING_START_RE = re.compile(
    r"^(?:第[一二三四五六七八九十百千万\d]+[部分章节条项]"
    r"|[一二三四五六七八九十]+[、.]"
    r"|[（(][一二三四五六七八九十\d]+[）)]"
    r"|课题\s*\d+\s*[：:]"
    r"|\d+[.、]\s*\S"
    r"|注\s*[：:]|备注\s*[：:]"
    r"|(?:日期|时间|甲方|乙方|丙方|签字|签章|盖章|单位(?:（公章）|\(公章\)|名称)?|法定代表人|项目负责人|课题(?:（任务）|\(任务\))?负责人)(?:[（(][^：:]{0,10}[）)])?\s*[：:])"
)
SENT_END_RE = re.compile(r"(?:[。！？；：.!?;:]|_{3,})$")
FOOTER_RE = re.compile(
    r"^(?:第\s*\d+\s*页\s*/\s*共\s*\d+\s*页|[-—–]\s*\d+\s*[-—–]|Page\s*\d+(?:\s*/\s*\d+)?|\d+\s*/\s*\d+|\d{1,4})$",
    re.IGNORECASE,
)
RAIL_HEADER_RE = re.compile(r"^审校标黄原因简注（")


def join_cjk(a, b):
    a = a.rstrip()
    b = b.lstrip()
    if not a:
        return b
    if not b:
        return a
    if CJK_RE.search(a[-1]) or CJK_RE.search(b[0]):
        return a + b
    return a + " " + b


def add_cross_page_items(items, page_ends):
    """为相邻正文页补建跨页接缝扫描窗口，防止跨页断句漏检。"""
    for i in range(len(page_ends) - 1):
        p1, tail1 = page_ends[i]
        p2, head2 = page_ends[i + 1]
        if p2 != p1 + 1 or not tail1 or not head2:
            continue
        if SENT_END_RE.search(tail1) or HEADING_START_RE.match(head2):
            continue
        tail_seg = tail1[-80:]
        head_seg = head2[:80]
        joined = join_cjk(tail_seg, head_seg)
        split_idx = len(tail_seg.rstrip())
        items.append({
            "location": f"P{p1}-P{p2}#CROSS",
            "lineNo": 0,
            "text": joined,
            "crossSplitIndex": split_idx,
            "crossStartPage": p1,
        })


def merge_plain_page_lines(page_no, raw_lines):
    cleaned = [ln.strip() for ln in raw_lines if ln and ln.strip() and not FOOTER_RE.match(ln.strip())]
    items = []
    if not cleaned:
        return items
    buf = cleaned[0]
    start_ln = 1
    end_ln = 1
    for idx in range(1, len(cleaned)):
        cur = cleaned[idx]
        ln_no = idx + 1
        should_split = (
            bool(SENT_END_RE.search(buf))
            or bool(HEADING_START_RE.match(cur))
            or len(buf) < 12
        )
        if should_split:
            loc = f"P{page_no}#L{start_ln}" if start_ln == end_ln else f"P{page_no}#L{start_ln}-L{end_ln}"
            items.append({"location": loc, "lineNo": start_ln, "text": buf})
            buf = cur
            start_ln = ln_no
            end_ln = ln_no
        else:
            buf = join_cjk(buf, cur)
            end_ln = ln_no
    loc = f"P{page_no}#L{start_ln}" if start_ln == end_ln else f"P{page_no}#L{start_ln}-L{end_ln}"
    items.append({"location": loc, "lineNo": start_ln, "text": buf})
    return items


def extract_with_fitz(path):
    import fitz
    doc = fitz.open(path)
    items = []
    warnings = []
    text_pages = 0
    page_ends = []
    annotated_copy_pages = 0

    for p_idx in range(len(doc)):
        page = doc[p_idx]
        page_no = p_idx + 1
        h_page = page.rect.height
        w_page = page.rect.width
        d = page.get_text("dict")

        # 探测是否为本插件生成的标黄旁注版，若检测到旁注栏头则记录右侧栏起点并跳过旁注区
        rail_cutoff_x = None
        for b in d.get("blocks", []):
            if b.get("type") != 0:
                continue
            for l in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
                if RAIL_HEADER_RE.match(txt):
                    rail_cutoff_x = l["bbox"][0] - 12.0
                    annotated_copy_pages += 1
                    break
            if rail_cutoff_x is not None:
                break

        # 按阅读顺序排列 block（行带分组避免打乱多栏）
        text_blocks = [b for b in d.get("blocks", []) if b.get("type") == 0]
        text_blocks.sort(key=lambda b: (round(b["bbox"][1] / 12.0), b["bbox"][0]))

        raw_lines = []
        for b in text_blocks:
            b_lines = sorted(b.get("lines", []), key=lambda l: (l["bbox"][1], l["bbox"][0]))
            for l in b_lines:
                txt = "".join(s.get("text", "") for s in l.get("spans", [])).strip()
                if not txt:
                    continue
                x0, y0, x1, y1 = l["bbox"]
                w = max(1.0, x1 - x0)
                h = max(1.0, y1 - y0)
                if rail_cutoff_x is not None and x0 >= rail_cutoff_x:
                    continue
                if w > 80 and h > 80 and len(txt) <= 20:
                    continue
                if y0 > h_page - 70 and FOOTER_RE.match(txt):
                    continue
                raw_lines.append((x0, y0, x1, y1, h, txt))

        page_items = []
        if raw_lines:
            text_pages += 1
            buf_text = raw_lines[0][5]
            prev = raw_lines[0]
            start_ln = 1
            end_ln = 1
            for idx in range(1, len(raw_lines)):
                cur = raw_lines[idx]
                ln_no = idx + 1
                px0, py0, px1, py1, ph, _ = prev
                cx0, cy0, cx1, cy1, ch, ctxt = cur
                v_gap = cy0 - py1
                h_overlap = min(px1, cx1) - max(px0, cx0)
                same_col = h_overlap > 10 and (-4 <= v_gap <= max(ph, ch) * 1.45)
                prev_ends_blank = bool(re.search(r"_{3,}$", buf_text))
                new_indent = (cx0 - px0 > 14) and (bool(SENT_END_RE.search(buf_text)) or len(buf_text) < 28)
                new_heading = bool(HEADING_START_RE.match(ctxt)) and (
                    prev_ends_blank or bool(SENT_END_RE.search(buf_text)) or len(buf_text) < 36
                )
                if same_col and not prev_ends_blank and not new_indent and not new_heading:
                    buf_text = join_cjk(buf_text, ctxt)
                    end_ln = ln_no
                    prev = cur
                else:
                    loc = f"P{page_no}#L{start_ln}" if start_ln == end_ln else f"P{page_no}#L{start_ln}-L{end_ln}"
                    page_items.append({"location": loc, "lineNo": start_ln, "text": buf_text})
                    buf_text = ctxt
                    start_ln = ln_no
                    end_ln = ln_no
                    prev = cur
            loc = f"P{page_no}#L{start_ln}" if start_ln == end_ln else f"P{page_no}#L{start_ln}-L{end_ln}"
            page_items.append({"location": loc, "lineNo": start_ln, "text": buf_text})
            items.extend(page_items)
            page_ends.append((page_no, page_items[-1]["text"]))

        if not skip_annots and rail_cutoff_x is None:
            annots = list(page.annots() or [])
            for a_idx, annot in enumerate(annots, start=1):
                info = annot.info or {}
                title = (info.get("title") or "").strip()
                content = (info.get("content") or "").strip()
                # 跳过插件自身写入的标准弹窗批注
                if re.match(r"^\[[^\]]+\]\[(致命|高危|提示)\]", title):
                    continue
                if content:
                    items.append({
                        "location": f"P{page_no}#Annot{a_idx}",
                        "lineNo": a_idx,
                        "text": content,
                    })

    # 记录首页句首用于跨页拼接
    page_first_map = {}
    for it in items:
        m = re.match(r"^P(\d+)#L1(?:-|$)", it["location"])
        if m:
            pno = int(m.group(1))
            if pno not in page_first_map:
                page_first_map[pno] = it["text"]
    pair_list = []
    for i in range(len(page_ends) - 1):
        p1, tail1 = page_ends[i]
        p2 = page_ends[i + 1][0]
        if p2 == p1 + 1 and p2 in page_first_map:
            pair_list.append((p1, tail1, p2, page_first_map[p2]))
    for p1, tail1, p2, head2 in pair_list:
        if SENT_END_RE.search(tail1) or HEADING_START_RE.match(head2):
            continue
        tail_seg = tail1[-80:]
        head_seg = head2[:80]
        joined = join_cjk(tail_seg, head_seg)
        items.append({
            "location": f"P{p1}-P{p2}#CROSS",
            "lineNo": 0,
            "text": joined,
            "crossSplitIndex": len(tail_seg.rstrip()),
            "crossStartPage": p1,
        })

    if annotated_copy_pages > 0:
        warnings.append(
            f"检测到目标 PDF 含 {annotated_copy_pages} 页本插件生成的右侧旁注栏，已自动跳过旁注栏文本与插件弹窗批注。"
        )

    page_count = len(doc)
    doc.close()
    return {
        "engine": "pymupdf",
        "pageCount": page_count,
        "textPages": text_pages,
        "items": items,
        "warnings": warnings,
    }


def extract_with_pdfplumber(path):
    import pdfplumber
    items = []
    text_pages = 0
    with pdfplumber.open(path) as pdf:
        page_count = len(pdf.pages)
        for p_idx, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            page_items = merge_plain_page_lines(p_idx + 1, txt.splitlines())
            if page_items:
                text_pages += 1
                items.extend(page_items)
    return {"engine": "pdfplumber", "pageCount": page_count, "textPages": text_pages, "items": items, "warnings": []}


def extract_with_pypdf(path):
    try:
        from pypdf import PdfReader
        engine = "pypdf"
    except ImportError:
        from PyPDF2 import PdfReader
        engine = "PyPDF2"
    reader = PdfReader(path)
    page_count = len(reader.pages)
    items = []
    text_pages = 0
    for p_idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        page_items = merge_plain_page_lines(p_idx + 1, txt.splitlines())
        if page_items:
            text_pages += 1
            items.extend(page_items)
    return {"engine": engine, "pageCount": page_count, "textPages": text_pages, "items": items, "warnings": []}


for fn in (extract_with_fitz, extract_with_pdfplumber, extract_with_pypdf):
    try:
        res = fn(pdf_path)
        print(json.dumps(res, ensure_ascii=False))
        sys.exit(0)
    except ImportError:
        continue

sys.stderr.write("NO_PYTHON_PDF_ENGINE\n")
sys.exit(3)
`;

function joinCjkLines(a, b) {
  const left = a.trimEnd();
  const right = b.trimStart();
  if (!left) return right;
  if (!right) return left;
  const cjk = /[\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff00-\uffef]/;
  if (cjk.test(left[left.length - 1]) || cjk.test(right[0])) {
    return left + right;
  }
  return `${left} ${right}`;
}

function mergePlainPdfPageLines(pageNo, rawLines) {
  const footerRe =
    /^(?:第\s*\d+\s*页\s*\/\s*共\s*\d+\s*页|[-—–]\s*\d+\s*[-—–]|Page\s*\d+(?:\s*\/\s*\d+)?|\d+\s*\/\s*\d+|\d{1,4})$/i;
  const cleaned = rawLines
    .map((l) => l.trim())
    .filter((l) => l && !footerRe.test(l));
  if (cleaned.length === 0) return [];
  const headingStart =
    /^(?:第[一二三四五六七八九十百千万\d]+[部分章节条项]|[一二三四五六七八九十]+[、.]|[（(][一二三四五六七八九十\d]+[）)]|课题\s*\d+\s*[：:]|\d+[.、]\s*\S|注\s*[：:]|备注\s*[：:]|(?:日期|时间|甲方|乙方|丙方|签字|签章|盖章|单位(?:（公章）|\(公章\)|名称)?|法定代表人|项目负责人|课题(?:（任务）|\(任务\))?负责人)(?:[（(][^：:]{0,10}[）)])?\s*[：:])/;
  const sentEnd = /(?:[。！？；：.!?;:]|_{3,})$/;

  const items = [];
  let buf = cleaned[0];
  let startLn = 1;
  let endLn = 1;

  for (let i = 1; i < cleaned.length; i += 1) {
    const cur = cleaned[i];
    const lnNo = i + 1;
    const shouldSplit =
      sentEnd.test(buf) || headingStart.test(cur) || buf.length < 12;
    if (shouldSplit) {
      const location =
        startLn === endLn
          ? `P${pageNo}#L${startLn}`
          : `P${pageNo}#L${startLn}-L${endLn}`;
      items.push({ location, lineNo: startLn, text: buf });
      buf = cur;
      startLn = lnNo;
      endLn = lnNo;
    } else {
      buf = joinCjkLines(buf, cur);
      endLn = lnNo;
    }
  }
  const location =
    startLn === endLn
      ? `P${pageNo}#L${startLn}`
      : `P${pageNo}#L${startLn}-L${endLn}`;
  items.push({ location, lineNo: startLn, text: buf });
  return items;
}

function extractPdfLines(filePath, noAnnots) {
  const pyEnv = {
    ...process.env,
    PYTHONUTF8: "1",
    PYTHONIOENCODING: "utf-8",
  };
  const spawnOpts = {
    encoding: "utf8",
    maxBuffer: 64 * 1024 * 1024,
    env: pyEnv,
    windowsHide: true,
  };

  for (const pyBin of ["python", "python3"]) {
    const res = spawnSync(
      pyBin,
      ["-c", PDF_PYTHON_EXTRACTOR, filePath, noAnnots ? "1" : "0"],
      spawnOpts,
    );
    if (res.error) continue;
    if (res.status === 0 && res.stdout) {
      const parsed = JSON.parse(res.stdout);
      if (parsed.pageCount > 0 && parsed.items.length === 0) {
        throw new Error(
          `PDF 未提取到可选中文本层（共 ${parsed.pageCount} 页），可能为纯扫描图片件，请先 OCR 或视觉核验`,
        );
      }
      return { lines: parsed.items, warnings: parsed.warnings || [] };
    }
    if (res.status !== 3 && res.stderr) {
      throw new Error(`Python PDF 解析异常: ${res.stderr.trim()}`);
    }
  }

  const poppler = spawnSync("pdftotext", ["-enc", "UTF-8", filePath, "-"], spawnOpts);
  if (!poppler.error && poppler.status === 0) {
    const pages = (poppler.stdout || "").split("\f");
    if (pages.length > 0 && pages[pages.length - 1].trim() === "") {
      pages.pop();
    }
    const items = [];
    for (let i = 0; i < pages.length; i += 1) {
      items.push(...mergePlainPdfPageLines(i + 1, pages[i].split(/\r?\n/)));
    }
    if (pages.length > 0 && items.length === 0) {
      throw new Error(
        `PDF 未提取到可选中文本层（共 ${pages.length} 页），可能为纯扫描图片件，请先 OCR 或视觉核验`,
      );
    }
    return { lines: items, warnings: [] };
  }

  throw new Error(
    `未检测到可用的 PDF 解析引擎。请安装其一后重试：pip install pymupdf（推荐），或 pip install pypdf，或安装 Poppler (pdftotext)。`,
  );
}

function readDocumentLines(filePath, opts) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".docx") {
    return extractDocxLines(filePath);
  }
  if (ext === ".pdf") {
    return extractPdfLines(filePath, opts.noAnnots);
  }

  const raw = fs.readFileSync(filePath, "utf8").replace(/^\uFEFF/, "");
  const splitLines = raw.split(/\r?\n/);
  const isMarkdown = ext === ".md" || ext === ".markdown";
  const lines = [];
  let inFence = false;
  let fenceChar = "";

  for (let i = 0; i < splitLines.length; i += 1) {
    const text = splitLines[i];
    if (isMarkdown && !opts.includeCodeBlocks) {
      const trimmed = text.trimStart();
      const fenceMatch = trimmed.match(/^(`{3,}|~{3,})/);
      if (fenceMatch) {
        const ch = fenceMatch[1][0];
        if (!inFence) {
          inFence = true;
          fenceChar = ch;
        } else if (ch === fenceChar) {
          inFence = false;
          fenceChar = "";
        }
        continue;
      }
      if (inFence) continue;
    }
    lines.push({
      location: `L${i + 1}`,
      lineNo: i + 1,
      text,
    });
  }
  return { lines, warnings: [] };
}

function collectFiles(targets, config) {
  const files = [];
  const visited = new Set();

  function walk(targetPath, isExplicit) {
    const resolved = path.resolve(targetPath);
    if (visited.has(resolved)) return;
    visited.add(resolved);

    if (!fs.existsSync(resolved)) {
      throw new Error(`路径不存在: ${targetPath}`);
    }
    const stat = fs.statSync(resolved);
    if (stat.isFile()) {
      const ext = path.extname(resolved).toLowerCase();
      if (isExplicit || config.supportedExtensions.has(ext)) {
        files.push(resolved);
      }
      return;
    }
    if (stat.isDirectory()) {
      const entries = fs.readdirSync(resolved, { withFileTypes: true });
      for (const entry of entries) {
        if (entry.isDirectory()) {
          if (config.ignoreDirs.has(entry.name)) continue;
          walk(path.join(resolved, entry.name), false);
        } else if (entry.isFile()) {
          if (config.ignoreFiles.has(entry.name.toLowerCase())) continue;
          const ext = path.extname(entry.name).toLowerCase();
          if (config.supportedExtensions.has(ext)) {
            walk(path.join(resolved, entry.name), false);
          }
        }
      }
    }
  }

  for (const t of targets) {
    walk(t, true);
  }
  return files;
}

function visualizeInvisible(str) {
  return String(str)
    .replace(/\u200b/g, "\\u200b")
    .replace(/\u200c/g, "\\u200c")
    .replace(/\u200d/g, "\\u200d")
    .replace(/\u202f/g, "\\u202f");
}

function makeSnippet(text, index, matchLen) {
  const start = Math.max(0, index - 24);
  const end = Math.min(text.length, index + matchLen + 36);
  const prefix = start > 0 ? "…" : "";
  const suffix = end < text.length ? "…" : "";
  return `${prefix}${visualizeInvisible(text.slice(start, end).trim())}${suffix}`;
}

function severityRank(sev) {
  return sev === "BLOCK" ? 2 : 1;
}

function scanFile(filePath, config, opts) {
  const ext = path.extname(filePath).toLowerCase();
  const profileFilter = opts.profile ? opts.profile.toLowerCase() : null;
  const activeRules = config.rules.filter((rule) => {
    if (rule.extensions && !rule.extensions.has(ext)) return false;
    if (rule.profiles && profileFilter && !rule.profiles.has(profileFilter)) return false;
    return true;
  });

  const { lines, warnings } = readDocumentLines(filePath, opts);
  const findings = [];

  for (const item of lines) {
    if (/ai-audit-ignore/i.test(item.text)) continue;

    // 收集该行跨全部激活规则的所有命中，再执行跨规则重叠去重（BLOCK 优先、较长区间优先）
    const allMatches = [];
    for (let rIdx = 0; rIdx < activeRules.length; rIdx += 1) {
      const rule = activeRules[rIdx];
      for (const regex of rule.regexes) {
        regex.lastIndex = 0;
        let match;
        while ((match = regex.exec(item.text)) !== null) {
          const matchedText = match[0];
          if (!matchedText) break;

          const start = match.index;
          const end = match.index + matchedText.length;

          // 跨页接缝窗口仅保留真正跨越页边界的命中，避免与单页扫描重复
          if (typeof item.crossSplitIndex === "number") {
            if (!(start < item.crossSplitIndex && end > item.crossSplitIndex)) {
              continue;
            }
          }

          const isAllowlisted = config.allowlistRegexes.some((ar) =>
            ar.test(matchedText),
          );
          if (isAllowlisted) continue;

          allMatches.push({
            start,
            end,
            text: matchedText,
            rule,
            ruleOrder: rIdx,
          });
        }
      }
    }

    if (allMatches.length === 0) continue;

    allMatches.sort(
      (a, b) =>
        severityRank(b.rule.severity) - severityRank(a.rule.severity) ||
        b.end - b.start - (a.end - a.start) ||
        a.ruleOrder - b.ruleOrder ||
        a.start - b.start,
    );

    const kept = [];
    for (const m of allMatches) {
      const overlaps = kept.some((k) => m.start < k.end && m.end > k.start);
      if (!overlaps) kept.push(m);
    }
    kept.sort((a, b) => a.start - b.start);

    for (const m of kept) {
      const ctxBefore = item.text.slice(Math.max(0, m.start - 18), m.start).trim();
      const ctxAfter = item.text.slice(m.end, Math.min(item.text.length, m.end + 18)).trim();
      const isInvisibleRule = m.rule.id === "W05_INVISIBLE_AI_CHARS";
      // 若命中纯不可见字符，标黄 quote 附带前后各 2 字便于可视化高亮锚定
      const quoteForAnnot = isInvisibleRule
        ? item.text.slice(Math.max(0, m.start - 2), Math.min(item.text.length, m.end + 2))
        : m.text;
      findings.push({
        file: filePath,
        location: item.location,
        lineNo: item.lineNo,
        ruleId: m.rule.id,
        category: m.rule.category,
        severity: m.rule.severity,
        match: isInvisibleRule ? visualizeInvisible(m.text) : m.text,
        quoteForAnnot,
        contextBefore: ctxBefore,
        contextAfter: ctxAfter,
        snippet: makeSnippet(item.text, m.start, m.text.length),
        advice: m.rule.advice,
      });
    }
  }
  return { findings, warnings };
}

function buildMarkdownReport(summary, findings) {
  const lines = [];
  lines.push("# AI 生成内容防残留硬扫描报告");
  lines.push("");
  lines.push(`- **扫描时间**: ${summary.scannedAt}`);
  lines.push(`- **扫描文件数**: ${summary.filesScanned}`);
  if (summary.profile) {
    lines.push(`- **文体 Profile**: \`${summary.profile}\``);
  }
  lines.push(`- **致命硬伤 (BLOCK)**: ${summary.blockCount}`);
  lines.push(`- **高危复核 (WARN)**: ${summary.warnCount}`);
  lines.push(`- **判定结果**: ${summary.passed ? "✅ PASS" : "❌ FAIL（禁止直接交付）"}`);
  lines.push("");

  if (findings.length === 0) {
    lines.push("未检出 AI 提示词、自检批注、待核实标记、裸 Markdown 或占位符残留。");
    return lines.join("\n");
  }

  lines.push("## 命中明细");
  lines.push("");
  lines.push("| 级别 | 规则 | 文件位置 | 命中词 | 原文上下文 | 处置建议 |");
  lines.push("| :--- | :--- | :--- | :--- | :--- | :--- |");
  for (const f of findings) {
    const rel = path.relative(process.cwd(), f.file).replace(/\\/g, "/");
    const esc = (s) => String(s).replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
    lines.push(
      `| ${f.severity} | ${f.ruleId} (${esc(f.category)}) | \`${esc(rel)}:${f.location}\` | \`${esc(f.match)}\` | ${esc(f.snippet)} | ${esc(f.advice)} |`,
    );
  }
  return lines.join("\n");
}

function printHumanSummary(summary, findings, warnings) {
  const icon = summary.passed ? "PASS" : "FAIL";
  console.log(
    `[AI-Residue Audit] ${icon} | 文件: ${summary.filesScanned} | BLOCK: ${summary.blockCount} | WARN: ${summary.warnCount}`,
  );
  for (const w of warnings) {
    console.log(`  [提示] ${w}`);
  }
  if (findings.length === 0) {
    console.log("未检出 AI 提示词、自检批注、待核实提醒、裸 Markdown 或模板占位符残留。");
    return;
  }

  const byFile = new Map();
  for (const f of findings) {
    if (!byFile.has(f.file)) byFile.set(f.file, []);
    byFile.get(f.file).push(f);
  }

  for (const [file, list] of byFile.entries()) {
    const rel = path.relative(process.cwd(), file).replace(/\\/g, "/");
    console.log(`\n文件: ${rel} (${list.length} 处命中)`);
    for (const f of list) {
      console.log(
        `  [${f.severity}] ${f.location} | ${f.ruleId} (${f.category}) | 命中: "${f.match}"`,
      );
      console.log(`      上下文: ${f.snippet}`);
    }
  }
}

function detectDocType(targetFiles) {
  if (targetFiles.length !== 1) return "text";
  const ext = path.extname(targetFiles[0]).toLowerCase();
  if (ext === ".pdf") return "pdf";
  if (ext === ".docx") return "docx";
  return "text";
}

function buildFindingsSchemaPayload(summary, findings, targetFiles) {
  const docType = detectDocType(targetFiles);
  const mapped = [];
  let idx = 0;
  for (const f of findings) {
    idx += 1;
    const isPdf = path.extname(f.file).toLowerCase() === ".pdf";
    const pageMatch = String(f.location || "").match(/^P(\d+)/i);
    const page = isPdf && pageMatch ? Number(pageMatch[1]) : null;
    const mappedSeverity = f.severity === "BLOCK" ? "CRITICAL" : "HIGH";
    const shortCat = String(f.category || "AI残留")
      .replace(/（.*?）/g, "")
      .slice(0, 14);
    const displayMatch =
      f.match.length > 22 ? `${f.match.slice(0, 20)}…` : f.match;
    const briefReason =
      f.severity === "BLOCK"
        ? `正文残留“${displayMatch}”（${shortCat}），属正式稿禁留项，须彻底清除或改写。`
        : `命中高危措辞“${displayMatch}”（${shortCat}），建议人工核实并改写为确定表述。`;
    mapped.push({
      id: `HS-${String(idx).padStart(2, "0")}`,
      page,
      location: f.location || null,
      section: "",
      severity: mappedSeverity,
      category: f.category,
      targetType: "text",
      quote: f.quoteForAnnot || f.match,
      contextBefore: f.contextBefore || "",
      contextAfter: f.contextAfter || "",
      shortTitle: shortCat,
      briefReason,
      detailComment: `规则：${f.ruleId}（${f.category}）\n位置：${f.location}\n命中：${f.match}\n上下文：${f.snippet}\n建议：${f.advice}`,
      source: "hard-scan",
      ruleId: f.ruleId,
    });
  }
  return {
    meta: {
      sourceFile:
        targetFiles.length === 1 ? targetFiles[0] : targetFiles.join(", "),
      docType,
      profile: summary.profile || "hard-scan",
      scope:
        targetFiles.length === 1
          ? path.basename(targetFiles[0])
          : `${targetFiles.length} files`,
      auditedAt: summary.scannedAt,
    },
    findings: mapped,
  };
}

function main() {
  let opts;
  try {
    opts = parseArgs(process.argv.slice(2));
  } catch (err) {
    console.error(`参数错误: ${err.message}`);
    process.exit(2);
  }

  if (opts.help) {
    printHelp();
    process.exit(0);
  }

  const targets = opts.targets.length > 0 ? opts.targets : ["."];

  let config;
  let files;
  try {
    config = loadRules(opts.rulesPath);
    files = collectFiles(targets, config);
  } catch (err) {
    console.error(`初始化失败: ${err.message}`);
    process.exit(2);
  }

  const reportResolved = opts.reportPath ? path.resolve(opts.reportPath) : null;
  const findingsOutResolved = opts.findingsOutPath
    ? path.resolve(opts.findingsOutPath)
    : null;
  const targetFiles = files.filter((f) => {
    const rf = path.resolve(f);
    if (reportResolved && rf === reportResolved) return false;
    if (findingsOutResolved && rf === findingsOutResolved) return false;
    return true;
  });

  const findings = [];
  const allWarnings = [];
  for (const file of targetFiles) {
    try {
      const res = scanFile(file, config, opts);
      findings.push(...res.findings);
      allWarnings.push(...res.warnings);
    } catch (err) {
      console.error(`读取文件失败 (${file}): ${err.message}`);
      process.exit(2);
    }
  }

  const blockCount = findings.filter((f) => f.severity === "BLOCK").length;
  const warnCount = findings.filter((f) => f.severity === "WARN").length;
  const passed = opts.strict
    ? blockCount === 0 && warnCount === 0
    : blockCount === 0;

  const summary = {
    scannedAt: new Date().toISOString(),
    filesScanned: targetFiles.length,
    profile: opts.profile,
    blockCount,
    warnCount,
    strict: opts.strict,
    passed,
  };

  if (opts.reportPath) {
    const md = buildMarkdownReport(summary, findings);
    fs.mkdirSync(path.dirname(path.resolve(opts.reportPath)), {
      recursive: true,
    });
    fs.writeFileSync(opts.reportPath, md, "utf8");
  }

  if (opts.findingsOutPath) {
    const payload = buildFindingsSchemaPayload(summary, findings, targetFiles);
    fs.mkdirSync(path.dirname(path.resolve(opts.findingsOutPath)), {
      recursive: true,
    });
    fs.writeFileSync(
      opts.findingsOutPath,
      JSON.stringify(payload, null, 2),
      "utf8",
    );
  }

  if (opts.json) {
    console.log(JSON.stringify({ summary, warnings: allWarnings, findings }, null, 2));
  } else {
    printHumanSummary(summary, findings, allWarnings);
  }

  process.exit(passed ? 0 : 1);
}

main();
