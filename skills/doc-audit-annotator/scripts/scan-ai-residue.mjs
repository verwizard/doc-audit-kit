#!/usr/bin/env node
/**
 * scan-ai-residue.mjs
 * 零 npm 依赖 AI 生成内容硬扫描脚本（支持 Markdown / TXT / HTML / TeX / Word .docx / PDF .pdf）
 *
 * 用法：
 *   node .agents/scripts/scan-ai-residue.mjs <文件或目录...> [选项]
 *
 * 选项：
 *   --strict                   将 WARN 级告警也视为拦截失败（退出码 1）
 *   --json                     输出机器可读的 JSON 结果
 *   --report <file.md>         将扫描结果写入 Markdown 报告文件
 *   --findings-out <file.json> 导出符合 doc-audit-kit/findings/v1 协议的 JSON（可直接送入 pdf_annotate.py）
 *   --rules <rules.json>       使用自定义规则词典
 *   --include-code-blocks      同时扫描 Markdown 代码块内部（默认跳过代码块以降低误报）
 *   --help                     显示帮助
 *
 * PDF 解析说明：
 *   自动按优先级调用本机已有解析引擎：Python PyMuPDF (fitz) -> pdftotext -> Python pdfplumber / pypdf / PyPDF2，
 *   支持自动合并中文跨行断词与提取 PDF 批注（注释），并定位到具体页码与行号（P<页>#L<行>）。
 *
 * 退出码：
 *   0 = 通过（无 BLOCK；--strict 模式下无 BLOCK 且无 WARN）
 *   1 = 拦截失败（存在未清理的 AI 提示词/自检批注/占位符/待核实残留）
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
    } else if (arg === "--json") {
      opts.json = true;
    } else if (arg === "--include-code-blocks") {
      opts.includeCodeBlocks = true;
    } else if (arg === "--help" || arg === "-h") {
      opts.help = true;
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
  console.log(`AI 生成内容硬扫描工具 (scan-ai-residue)

用法:
  node .agents/scripts/scan-ai-residue.mjs <文件或目录...> [选项]

选项:
  --strict                   将 WARN 也作为拦截失败项（退出码 1）
  --json                     输出 JSON 格式结果
  --report <file.md>         生成 Markdown 体检报告
  --findings-out <file.json> 导出标准 findings.json（供 pdf_annotate.py 直接标注）
  --rules <rules.json>       指定自定义规则文件（默认同目录 ai-residue-rules.json）
  --include-code-blocks   扫描 Markdown 代码块内部（默认跳过）
  -h, --help              显示此帮助信息

豁免语法:
  在确需保留示例的文本行末尾添加 <!-- ai-audit-ignore --> 可跳过该行检测。`);
}

function loadRules(rulesPath) {
  const raw = fs.readFileSync(rulesPath, "utf8");
  const config = JSON.parse(raw);
  const compiledRules = config.rules.map((rule) => ({
    ...rule,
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

/**
 * 零依赖读取 .docx (ZIP) 内的 XML 文本（含正文 document.xml、页眉页脚 header/footer 与批注 comments.xml）
 */
function extractDocxLines(filePath) {
  const buf = fs.readFileSync(filePath);
  // 查找 End of Central Directory (0x06054b50)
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

  const lines = [];
  for (const part of xmlParts) {
    // 按 Word 段落 </w:p> 切分，保留表格与批注内的纯文本
    const paragraphs = part.xml.split(/<\/w:p>/i);
    let paraNum = 0;
    for (const para of paragraphs) {
      const text = para
        .replace(/<w:tab[^>]*\/>/gi, "\t")
        .replace(/<w:br[^>]*\/>/gi, " ")
        .replace(/<[^>]+>/g, "")
        .replace(/&amp;/g, "&")
        .replace(/&lt;/g, "<")
        .replace(/&gt;/g, ">")
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .trim();
      if (!text) continue;
      paraNum += 1;
      lines.push({
        location: `${part.name}#P${paraNum}`,
        lineNo: paraNum,
        text,
      });
    }
  }
  return lines;
}

const PDF_PYTHON_EXTRACTOR = String.raw`
import json, re, sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

pdf_path = sys.argv[1]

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


def merge_plain_page_lines(page_no, raw_lines):
    cleaned = [ln.strip() for ln in raw_lines if ln and ln.strip()]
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
    text_pages = 0
    for p_idx in range(len(doc)):
        page = doc[p_idx]
        page_no = p_idx + 1
        d = page.get_text("dict")
        raw_lines = []
        for b in d.get("blocks", []):
            if b.get("type") != 0:
                continue
            for l in b.get("lines", []):
                txt = "".join(s.get("text", "") for s in l.get("spans", "")).strip()
                if not txt:
                    continue
                x0, y0, x1, y1 = l["bbox"]
                h = max(1.0, y1 - y0)
                # 跳过超大斜向水印框（例如跨页斜排“非正式上报材料”）
                if h > 80 and len(txt) <= 20:
                    continue
                raw_lines.append((x0, y0, x1, y1, h, txt))

        if raw_lines:
            text_pages += 1
            # 合并同一列/段落内的自动折行，避免中文短语因换页折行被拆断而漏检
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
                    items.append({"location": loc, "lineNo": start_ln, "text": buf_text})
                    buf_text = ctxt
                    start_ln = ln_no
                    end_ln = ln_no
                    prev = cur
            loc = f"P{page_no}#L{start_ln}" if start_ln == end_ln else f"P{page_no}#L{start_ln}-L{end_ln}"
            items.append({"location": loc, "lineNo": start_ln, "text": buf_text})

        # 提取 PDF 批注/便签注释
        annots = list(page.annots() or [])
        for a_idx, annot in enumerate(annots, start=1):
            info = annot.info or {}
            content = (info.get("content") or "").strip()
            if content:
                items.append({
                    "location": f"P{page_no}#Annot{a_idx}",
                    "lineNo": a_idx,
                    "text": content,
                })
    page_count = len(doc)
    doc.close()
    return {"engine": "pymupdf", "pageCount": page_count, "textPages": text_pages, "items": items}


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
    return {"engine": "pdfplumber", "pageCount": page_count, "textPages": text_pages, "items": items}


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
    return {"engine": engine, "pageCount": page_count, "textPages": text_pages, "items": items}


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
  const cleaned = rawLines.map((l) => l.trim()).filter(Boolean);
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

/**
 * 解析 .pdf 文本与批注（零 npm 依赖，自动按优先级调用 Python PyMuPDF -> pdftotext -> Python pdfplumber/pypdf）
 */
function extractPdfLines(filePath) {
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

  // 1) 优先尝试 Python（PyMuPDF -> pdfplumber -> pypdf / PyPDF2）
  for (const pyBin of ["python", "python3"]) {
    const res = spawnSync(pyBin, ["-c", PDF_PYTHON_EXTRACTOR, filePath], spawnOpts);
    if (res.error) continue;
    if (res.status === 0 && res.stdout) {
      const parsed = JSON.parse(res.stdout);
      if (parsed.pageCount > 0 && parsed.items.length === 0) {
        throw new Error(
          `PDF 未提取到可选中文本层（共 ${parsed.pageCount} 页），可能为纯扫描图片件，请先 OCR 后再扫描`,
        );
      }
      return parsed.items;
    }
    // 退出码 3 表示 Python 存在但未安装 PDF 库，继续降级到 pdftotext
    if (res.status !== 3 && res.stderr) {
      throw new Error(`Python PDF 解析异常: ${res.stderr.trim()}`);
    }
  }

  // 2) 降级尝试 pdftotext (Poppler / Xpdf / TeX Live)
  const poppler = spawnSync("pdftotext", ["-enc", "UTF-8", filePath, "-"], spawnOpts);
  if (!poppler.error && poppler.status === 0) {
    const pages = (poppler.stdout || "").split("\f");
    // 去除末尾空分页符
    if (pages.length > 0 && pages[pages.length - 1].trim() === "") {
      pages.pop();
    }
    const items = [];
    for (let i = 0; i < pages.length; i += 1) {
      items.push(...mergePlainPdfPageLines(i + 1, pages[i].split(/\r?\n/)));
    }
    if (pages.length > 0 && items.length === 0) {
      throw new Error(
        `PDF 未提取到可选中文本层（共 ${pages.length} 页），可能为纯扫描图片件，请先 OCR 后再扫描`,
      );
    }
    return items;
  }

  throw new Error(
    `未检测到可用的 PDF 解析引擎。请安装其一后重试：pip install pymupdf（推荐），或 pip install pypdf，或安装 Poppler (pdftotext)。`,
  );
}

function readDocumentLines(filePath, includeCodeBlocks) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".docx") {
    return extractDocxLines(filePath);
  }
  if (ext === ".pdf") {
    return extractPdfLines(filePath);
  }

  const raw = fs.readFileSync(filePath, "utf8");
  const splitLines = raw.split(/\r?\n/);
  const isMarkdown = ext === ".md" || ext === ".markdown";
  const lines = [];
  let inFence = false;
  let fenceChar = "";

  for (let i = 0; i < splitLines.length; i += 1) {
    const text = splitLines[i];
    if (isMarkdown && !includeCodeBlocks) {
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
  return lines;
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

function makeSnippet(text, index, matchLen) {
  const start = Math.max(0, index - 24);
  const end = Math.min(text.length, index + matchLen + 36);
  const prefix = start > 0 ? "…" : "";
  const suffix = end < text.length ? "…" : "";
  return `${prefix}${text.slice(start, end).trim()}${suffix}`;
}

function scanFile(filePath, config, opts) {
  const lines = readDocumentLines(filePath, opts.includeCodeBlocks);
  const findings = [];

  for (const item of lines) {
    if (/ai-audit-ignore/i.test(item.text)) continue;

    for (const rule of config.rules) {
      const rawMatches = [];
      for (const regex of rule.regexes) {
        regex.lastIndex = 0;
        let match;
        while ((match = regex.exec(item.text)) !== null) {
          const matchedText = match[0];
          if (!matchedText) break;

          const isAllowlisted = config.allowlistRegexes.some((ar) =>
            ar.test(matchedText),
          );
          if (isAllowlisted) continue;

          rawMatches.push({
            start: match.index,
            end: match.index + matchedText.length,
            text: matchedText,
          });
        }
      }

      // 同一规则在同一行内的重叠命中，保留更长/更具体的匹配区间，避免重复刷屏
      rawMatches.sort((a, b) => b.end - b.start - (a.end - a.start) || a.start - b.start);
      const kept = [];
      for (const m of rawMatches) {
        const overlaps = kept.some((k) => m.start < k.end && m.end > k.start);
        if (!overlaps) kept.push(m);
      }
      kept.sort((a, b) => a.start - b.start);

      for (const m of kept) {
        const ctxBefore = item.text.slice(Math.max(0, m.start - 18), m.start).trim();
        const ctxAfter = item.text.slice(m.end, Math.min(item.text.length, m.end + 18)).trim();
        findings.push({
          file: filePath,
          location: item.location,
          lineNo: item.lineNo,
          ruleId: rule.id,
          category: rule.category,
          severity: rule.severity,
          match: m.text,
          contextBefore: ctxBefore,
          contextAfter: ctxAfter,
          snippet: makeSnippet(item.text, m.start, m.text.length),
          advice: rule.advice,
        });
      }
    }
  }
  return findings;
}

function buildMarkdownReport(summary, findings) {
  const lines = [];
  lines.push("# AI 生成内容防残留硬扫描报告");
  lines.push("");
  lines.push(`- **扫描时间**: ${summary.scannedAt}`);
  lines.push(`- **扫描文件数**: ${summary.filesScanned}`);
  lines.push(`- **致命硬伤 (BLOCK)**: ${summary.blockCount}`);
  lines.push(`- **高危复核 (WARN)**: ${summary.warnCount}`);
  lines.push(`- **判定结果**: ${summary.passed ? "✅ PASS" : "❌ FAIL（禁止直接交付）"}`);
  lines.push("");

  if (findings.length === 0) {
    lines.push("未检出 AI 提示词、自检批注、待核实标记或占位符残留。");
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

function printHumanSummary(summary, findings) {
  const icon = summary.passed ? "PASS" : "FAIL";
  console.log(
    `[AI-Residue Audit] ${icon} | 文件: ${summary.filesScanned} | BLOCK: ${summary.blockCount} | WARN: ${summary.warnCount}`,
  );
  if (findings.length === 0) {
    console.log("未检出 AI 提示词、自检批注、待核实提醒或模板占位符残留。");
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

function buildFindingsSchemaPayload(summary, findings, targetFiles) {
  const mapped = [];
  let idx = 0;
  for (const f of findings) {
    idx += 1;
    const pageMatch = String(f.location || "").match(/^P(\d+)/i);
    const page = pageMatch ? Number(pageMatch[1]) : 1;
    const mappedSeverity = f.severity === "BLOCK" ? "CRITICAL" : "HIGH";
    const shortCat = String(f.category || "AI残留").replace(/（.*?）/g, "").slice(0, 12);
    mapped.push({
      id: `HS-${String(idx).padStart(2, "0")}`,
      page,
      section: "",
      severity: mappedSeverity,
      category: f.category,
      targetType: "text",
      quote: f.match,
      contextBefore: f.contextBefore || "",
      contextAfter: f.contextAfter || "",
      shortTitle: shortCat,
      briefReason: `硬扫描${f.severity}拦截（${f.ruleId}）：命中“${f.match}”，属正文禁留的AI过程残留。`,
      detailComment: `规则：${f.ruleId}（${f.category}）\n位置：${f.location}\n命中：${f.match}\n上下文：${f.snippet}\n建议：${f.advice}`,
      source: "hard-scan",
      ruleId: f.ruleId,
    });
  }
  return {
    meta: {
      sourceFile: targetFiles.length === 1 ? targetFiles[0] : targetFiles.join(", "),
      profile: "hard-scan",
      scope: targetFiles.length === 1 ? path.basename(targetFiles[0]) : `${targetFiles.length} files`,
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
  for (const file of targetFiles) {
    try {
      findings.push(...scanFile(file, config, opts));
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
    fs.writeFileSync(opts.findingsOutPath, JSON.stringify(payload, null, 2), "utf8");
  }

  if (opts.json) {
    console.log(JSON.stringify({ summary, findings }, null, 2));
  } else {
    printHumanSummary(summary, findings);
  }

  process.exit(passed ? 0 : 1);
}

main();
