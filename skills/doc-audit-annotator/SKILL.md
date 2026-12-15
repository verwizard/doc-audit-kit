---
name: doc-audit-annotator
description: >-
  Use this skill when the user wants to audit, review, inspect for AI residue,
  cross-check internal consistency, or highlight problematic passages with margin
  reason notes on formal documents (especially Chinese grant proposals, bidding
  documents, technical proposals, feasibility reports, or papers in PDF/DOCX/MD).
  Defaults to strict non-destructive review ("只审不改"): never edits the original
  file and outputs a separate yellow-highlighted annotated PDF or native Word
  (.docx) copy with margin notes/comments plus a structured Markdown/JSON checklist.
---

# 正式文档审校与标黄旁注标准流程（Doc Audit & Annotator v2.1）

本 Skill 将**确定性多引擎脚本**与**大模型专家级语义/视觉审校**串联为 6 步闭环，支持 **PDF 与 Word (`.docx`) 双向无损标黄旁注/批注**，默认严格遵守**“只审不改、绝不改动原文件、身份证脱敏、交付前强制自检”**原则。

> **长文档上下文隔离建议**：当待审文档超过 50 页或需要全本合格性评估时，优先通过 `invoke_subagent` 委派本插件内置的专用只读子代理 `doc-auditor` 在独立上下文中执行，避免撑爆主对话窗口。

## 核心脚本与参考资产（相对本 Skill 目录）

- 统一数据协议（Draft-07 / v1.1）：[findings.schema.json](./schemas/findings.schema.json)（运行时校验：[_schema_check.py](./scripts/_schema_check.py)）
- PDF 结构体检与扫描件拼图：[pdf_inspect.py](./scripts/pdf_inspect.py)
- Word (`.docx`) 结构体检：[docx_inspect.py](./scripts/docx_inspect.py)
- 零依赖 AI 残留硬扫描：[scan-ai-residue.mjs](./scripts/scan-ai-residue.mjs)（规则库 [ai-residue-rules.json](./scripts/ai-residue-rules.json)）
- 申报书确定性交叉核验引擎：[audit_crosscheck.py](./scripts/audit_crosscheck.py)
- PDF 无损标黄与自适应分级旁注渲染器：[pdf_annotate.py](./scripts/pdf_annotate.py)
- Word (`.docx`) 纯 XML 无损标黄与原生批注渲染器：[docx_annotate.py](./scripts/docx_annotate.py)
- 同源 Markdown 清单生成器：[render_report.py](./scripts/render_report.py)
- 多文体路由与热插拔规范：[profile-routing.md](./references/profile-routing.md)

---

## 六步执行流程

### 第 1 步：确认文档格式、范围、文体 Profile 与行为契约
1. 明确目标文档路径（`.pdf` / `.docx` / `.md`）及审校范围（全文或指定部分/章节）。
2. 根据 [profile-routing.md](./references/profile-routing.md) 匹配并读取对应的评审知识库（科技项目申报书读取 [grant-proposal.md](./references/profiles/grant-proposal.md)；若文档包含财务审计报告、自筹证明、联合协议、示范承诺函或第三方检测附件，同步读取 [grant-proposal-attachments.md](./references/profiles/grant-proposal-attachments.md)；其余正式文档读取 [general-formal.md](./references/profiles/general-formal.md)）。
3. 确认操作模式与样式：
   - **默认模式（只审不改）**：严禁改动原文件，不越权输出改写正文；视觉样式默认 `--style default`（PDF：统一标黄 + 分级右侧旁注卡片；DOCX：统一黄色高亮 + 原生 Word/WPS 批注气泡）。
   - 支持 `--style highlight-only`（纯标黄无旁注/批注）与 `--style severity-color`（按严重度三色高亮）。
   - 仅当用户**明确要求改写/去 AI 味润色**时才进入改写阶段，且定稿交付前必须复跑 `scan-ai-residue.mjs --strict` 清零。

### 第 2 步：确定性体检、硬扫描与交叉核验（并行执行）

#### A. PDF 文档路线
```bash
# 1) 结构体检（跳过目录页、精准绑定字数上限、估算纯正文、扫描页 3x3 接触表拼图）
python <skill_dir>/scripts/pdf_inspect.py "<input.pdf>" --summary --json --out "<scratch>/inspect.json" --render-scanned-sheets "<scratch>/scanned_sheets"

# 2) 全文 AI 残留硬扫描（含跨页断句、裸 Markdown 与零宽字符拦截，直出 Schema v1.1 JSON）
node <skill_dir>/scripts/scan-ai-residue.mjs "<input.pdf>" --strict --profile grant-proposal --findings-out "<scratch>/hard-findings.json"

# 3) 申报书确定性交叉核验（团队身份证校验/年龄与2026弹性退休/人月/职称、预算算术与配套比、法人与课题名一致；身份证全程脱敏）
python <skill_dir>/scripts/audit_crosscheck.py "<input.pdf>" --ref-year 2026 --json --out "<scratch>/crosscheck.json" --findings-out "<scratch>/crosscheck-findings.json"
```
- 切出待精读章节纯净文本：`python <skill_dir>/scripts/pdf_inspect.py "<input.pdf>" --sections "1,4,5" --out "<scratch>/scope-text.txt"`（或 `--pages "6-8,46-55"`）。
- 对 `<scratch>/scanned_sheets/sheet_*.png` 与非二维码嵌入大图用 `read_file` 目视检查；关键审计报表/签章页可用 `--render-pages "126-128" --render-dir "<scratch>/hd" --dpi 180` 放大核对。

#### B. Word (`.docx`) 文档路线
```bash
# 1) Word 结构体检（净字数、未接受修订 <w:ins>/<w:del>、遗留批注与大图）
python <skill_dir>/scripts/docx_inspect.py "<input.docx>" --summary --json --out "<scratch>/inspect.json"

# 2) 硬扫描（自动剔除 <w:del> 已删草稿，覆盖正文/表格/脚注/尾注/页眉页脚/非本插件批注）
node <skill_dir>/scripts/scan-ai-residue.mjs "<input.docx>" --strict --profile grant-proposal --findings-out "<scratch>/hard-findings.json"

# 3) 申报书确定性交叉核验
python <skill_dir>/scripts/audit_crosscheck.py "<input.docx>" --ref-year 2026 --json --out "<scratch>/crosscheck.json" --findings-out "<scratch>/crosscheck-findings.json"
```
- 按章节切片精读：`python <skill_dir>/scripts/docx_inspect.py "<input.docx>" --sections "1,4,5" --out "<scratch>/scope-text.txt"`。

### 第 3 步：按 Profile 深度语义与跨章节交叉审校
对照加载的 Profile 知识库，结合第 2 步产出的确定性结果，逐段精读 `scope-text.txt`：
1. **合并复核**：保留硬扫描与确定性交叉核验的高置信发现，剔除极罕见误报，对确定性报告中的 `INFO` 线索（如疑似无关专业、空泛标准号）结合语境判断升级或仅留文字报告。
2. **深度语义与合规红线深挖**：查出脚本抓不到的深层逻辑硬伤（指南对标跑偏、示范业主空缺、中期与结题倒挂、第三方检测利益回避、自我防卫/审稿训诫腔、代表性成果偏题、财务兜底能力与自筹严重背离）。
3. **克制与精准原则**：宁缺毋滥，绝不整页涂黄。

### 第 4 步：生成统一 `findings.json`（Schema v1.1）
严格遵循 [findings.schema.json](./schemas/findings.schema.json) 输出合并后的 `findings.json`：
- `CRITICAL`（红条 `[致命]`）：形式审查一票否决、AI 写作指令/待核实/裸 Markdown 残留、法人或课题编号写反、严重资不抵债或核心附件缺失、代表作大面积偏题。
- `HIGH`（橙条 `[高危]`）：重大示范前置条件空缺、工期倒挂、弹性退休衔接预警、AI 自我防卫/审稿腔、标准/数据关键缺失。
- `INFO`（灰条 `[提示]`）：排版层级缩进错位、轻度措辞优化、次要格式建议。
- `quote` 直接填写连续原文（无需按 PDF 折行或 Word `<w:r>` 拆分）；同页/同文重复短语务必填写 `contextBefore`/`contextAfter` 消歧；PDF 条目填 `page`，Word 条目填 `location`（如 `word/document.xml#P42`）并将 `page` 置 `null`。

### 第 5 步：无损渲染标黄副本与 Markdown 清单
```bash
# PDF 路线（自带旋转页归一化、三级防溢出、宽表格柔化连线与跨页断句高亮）
python <skill_dir>/scripts/pdf_annotate.py "<input.pdf>" "<output_annotated.pdf>" \
  --findings "<scratch>/findings.json" --style default --render-previews "<scratch>/previews"

# Word (.docx) 路线（纯 XML 无损写入原生黄色高亮 + Word/WPS 批注气泡，自带往返校验）
python <skill_dir>/scripts/docx_annotate.py "<input.docx>" "<output_annotated.docx>" \
  --findings "<scratch>/findings.json" --style default

# 同源 Markdown 审校问题清单（兼容 PDF 与 DOCX）
python <skill_dir>/scripts/render_report.py --findings "<scratch>/findings.json" --output "<scratch>/review-checklist.md"
```
- 若渲染器返回非零退出码（存在 `unmatched` 条目），必须修正 `findings.json` 中的页码/锚点或 `quote`/`context` 后重跑直至 `unmatchedCount == 0`。

### 第 6 步：强制自检与交付
1. **PDF 视觉自检**：用 `read_file` 检查 `<scratch>/previews/p*.png`（重点抽查高密度页、宽表格页、跨页高亮页、图片框选页与 `page_banner` 页），确认 `overflowClippedCount == 0`、无误标、无遮挡、无 `□` 豆腐块。
2. **Word 完整性自检**：确认 `docx_annotate.py` 输出 `integrityCheck.passed == true`、`pythonDocxRoundtrip == true` 且 `errors == []`。
3. **交付汇报**：向用户提供带可点击路径链接的标注版副本、简明问题对照表，明确说明原文件未作任何改动。
