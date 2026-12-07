# 正式文档审校与标黄旁注套件（`doc-audit-kit`）

一套面向**科技项目申报书、招投标书、可研/技术方案、学术论文**等正式文档的 Antigravity Plugin + 独立 CLI 核心引擎套件。

## 核心能力

1. **多格式 AI 残留硬扫描（`scan-ai-residue.mjs`）**：零 npm 依赖，支持 `.pdf / .docx / .md / .txt / .tex / .rst / .html`，拦截 6 类致命 AI 过程残留（`BLOCK`）与 3 类高危待核查措辞（`WARN`），支持 `--findings-out` 直接输出标准审校 JSON。
2. **PDF 结构化体检（`pdf_inspect.py`）**：自动识别章节页码（物理页码/页脚页码映射）、统计去水印正文字数、探测嵌入式非二维码截图（识别“截图粘贴文字”）、识别纯扫描页，并导出全文课题/核心指标索引供跨章节交叉核对。
3. **无损 PDF 标黄与分级旁注渲染（`pdf_annotate.py`）**：
   - 基于连续字符流精准匹配，自动兼容中文跨行断词与同页重字上下文消歧；
   - 自动检测缺失字形并安全替换，杜绝 `□` 豆腐块；
   - 支持 3 档样式：`default`（正文统一标黄 + 分级右侧旁注卡片）、`highlight-only`（纯标黄无旁注）、`severity-color`（按严重度三色高亮）；
   - 代码层禁止覆盖源文件，支持自动渲染标注页 PNG 预览供视觉自检。
4. **标准 Markdown 审校清单（`render_report.py`）**：基于同一份 `findings.json` 生成可直接发送团队的 Markdown 问题对照表。
5. **可扩展多文体评审知识库（`references/profiles/`）**：首期内置《国家级科技项目申报书审校红线库》与《通用正式文档基线》，预留 Deep Research 热更新槽位，可按需热插拔新文体 Profile。

## 独立 CLI 快速用法

以下脚本位于 `skills/doc-audit-annotator/scripts/`，脱离 Antigravity 亦可单独执行（需 Node.js 18+ 及 Python 3 + `PyMuPDF`）：

```bash
# 1. PDF 结构体检（章节、字数、截图、扫描页）
python scripts/pdf_inspect.py "申报书.pdf" --summary

# 2. 硬扫描并导出标准 findings JSON
node scripts/scan-ai-residue.mjs "申报书.pdf" --strict --findings-out hard-findings.json

# 3. 依据 findings.json 渲染标黄旁注版 PDF 与核验截图
python scripts/pdf_annotate.py "申报书.pdf" "申报书_标黄旁注版.pdf" --findings findings.json --style default --render-previews ./previews

# 4. 生成标准 Markdown 审校清单
python scripts/render_report.py --findings findings.json --output audit-checklist.md
```

## 扩展与热更新

- **热更新 Deep Research 政策与红线**：将调研报告按条目合入 `skills/doc-audit-annotator/references/profiles/grant-proposal.md` 中的 `DEEP_RESEARCH_SLOT` 区块即可立即生效。
- **新增文体 Profile**：在 `skills/doc-audit-annotator/references/profiles/` 下新增 `<profile>.md` 并在 `profile-routing.md` 中登记即可，无需改动任何脚本。
