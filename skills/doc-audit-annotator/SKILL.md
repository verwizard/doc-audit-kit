---
name: doc-audit-annotator
description: >-
  Use this skill when the user wants to audit, review, inspect for AI residue,
  cross-check internal consistency, or highlight problematic passages with margin
  reason notes on formal documents (especially Chinese grant proposals, bidding
  documents, technical proposals, feasibility reports, or papers in PDF/DOCX/MD).
  Defaults to strict non-destructive review ("只审不改"): never edits the original
  file and outputs a separate yellow-highlighted annotated PDF plus a structured
  Markdown/JSON review checklist.
---

# 正式文档审校与标黄旁注标准流程（Doc Audit & Annotator）

本 Skill 将确定性脚本引擎与大模型专家级语义审校串联为 6 步闭环，默认遵循**“只审不改、绝不改动原文件、交付前强制视觉自检”**原则。

## 核心脚本与参考资产（相对本 Skill 目录）

- 统一数据协议：[findings.schema.json](./schemas/findings.schema.json)
- PDF 结构体检器：[pdf_inspect.py](./scripts/pdf_inspect.py)
- 零依赖 AI 残留硬扫描：[scan-ai-residue.mjs](./scripts/scan-ai-residue.mjs)（规则库 [ai-residue-rules.json](./scripts/ai-residue-rules.json)）
- 通用 PDF 标黄旁注渲染器：[pdf_annotate.py](./scripts/pdf_annotate.py)
- Markdown 清单生成器：[render_report.py](./scripts/render_report.py)
- 多文体路由与热插拔规范：[profile-routing.md](./references/profile-routing.md)

---

## 六步执行流程

### 第 1 步：确认范围、文体 Profile 与行为契约
1. 明确目标文档路径、审校范围（全文或用户指定的部分/章节，如“第一、四、五部分”）。
2. 根据 [profile-routing.md](./references/profile-routing.md) 匹配并读取对应的评审知识库（如科技项目申报书优先读取 [grant-proposal.md](./references/profiles/grant-proposal.md)，其余正式文档读取 [general-formal.md](./references/profiles/general-formal.md)）。
3. 确认操作模式：
   - **默认模式（只审不改）**：严禁改动原文件，不越权输出改写正文；视觉样式默认 `--style default`（正文统一标黄 + 分级右侧旁注卡片）。
   - 若用户要求“仅纯标黄不要旁注”，使用 `--style highlight-only`（必要时加 `--no-popups`）。
   - 若用户要求“按严重度区分正文高亮颜色”，使用 `--style severity-color`。
   - 仅当用户**明确要求改写/去 AI 味润色**时，才进入改写阶段（可联动工作区已安装的 `humanizer-zh` / `lieflat-less-ai-tone` / `stop-slop`），且定稿交付前必须复跑 `scan-ai-residue.mjs --strict` 清零。

### 第 2 步：结构体检与硬扫描（并行执行）
对目标 PDF 运行结构体检与硬扫描（注意使用本 Skill 目录下的绝对脚本路径）：

```bash
# 1) 获取章节起止页、页脚页码偏移、字数统计、全文课题索引、非二维码截图与纯扫描页
python <skill_dir>/scripts/pdf_inspect.py "<input.pdf>" --summary --json --out "<scratch>/inspect.json"

# 2) 全文 AI 残留硬扫描，并导出标准 findings JSON
node <skill_dir>/scripts/scan-ai-residue.mjs "<input.pdf>" --strict --findings-out "<scratch>/hard-findings.json"
```

- 切出需要精读章节的纯净文本（避免把 200 页 PDF 整本灌进上下文）：
  ```bash
  python <skill_dir>/scripts/pdf_inspect.py "<input.pdf>" --sections "1,4,5" --out "<scratch>/scope-text.txt"
  # 或按页码：--pages "6-8,46-55"
  ```
- 若 `inspect.json` 报告目标章节内存在**非二维码嵌入式大图**（如 Word 截图粘贴文字），务必用 PyMuPDF 渲染该页并用 `read_file` 人工目视检查（排查回车符残留、截断、文字模糊或内容偏题）。

### 第 3 步：按 Profile 深度语义与跨章节交叉审校
对照加载的 Profile 知识库，逐段精读 `scope-text.txt`（而非仅依赖硬扫描），重点执行：
1. **合并复核硬扫描命中**：保留目标范围内的全部真实 `BLOCK/WARN` 命中，剔除罕见误报。
2. **跨章节一致性交叉核对**：将目标章节中提及的课题编号/名称、指标数值、参与单位分工、实施年限，与 `inspect.json` 的全文课题索引及相关页面交叉比对（严抓“课题编号写反”“进度与目标前后矛盾”等致命硬伤）。
3. **隐性 AI 痕迹与评审红线深挖**：抓出正则抓不到的 AI 草稿速记（如“同一论文”）、自我防卫/自曝短板口吻、审稿人训诫语气、代表性成果严重偏题、示范业主空缺、标准号空泛回避、版面层级缩进错位。
4. **克制与精准原则**：只标真正有修改价值的缺陷，绝不把整页正文全涂黄。

### 第 4 步：生成统一 `findings.json`
严格遵循 [findings.schema.json](./schemas/findings.schema.json) 输出合并后的 `findings.json`：
- `severity` 分级标准：
  - `CRITICAL`（红条 `[致命]`）：AI 写作红线指令/待核实批注残留、跨章节核心编号或事实写反、形式审查一票否决项、代表性成果大面积明显偏题。
  - `HIGH`（橙条 `[高危]`）：重大示范前置条件空缺（如未具名业主）、进度/中期节点明显滞后或矛盾、AI 自我防卫/审稿训诫口吻、重要数据/标准号缺失。
  - `INFO`（灰条 `[提示]`）：排版层级缩进错位、轻度措辞优化、次要格式建议。
- `quote` 直接填写连续原文，**无需手动按 PDF 折行拆分**；若同页存在重复短语，务必填写 `contextBefore` 或 `contextAfter` 供精准消歧。
- `shortTitle` 控制在 14 字以内，`briefReason` 控制在 18–55 字，确保右侧卡片紧凑清晰。

### 第 5 步：渲染标黄旁注版 PDF 与 Markdown 清单
```bash
# 1) 渲染标黄旁注版 PDF 并生成所有被标注页 PNG 预览图
python <skill_dir>/scripts/pdf_annotate.py "<input.pdf>" "<output_annotated.pdf>" \
  --findings "<scratch>/findings.json" \
  --style default \
  --render-previews "<scratch>/previews"

# 2) 生成同源 Markdown 审校问题清单（可选另存或在回复中展示）
python <skill_dir>/scripts/render_report.py \
  --findings "<scratch>/findings.json" \
  --output "<scratch>/review-checklist.md"
```
- 若 `pdf_annotate.py` 返回非零退出码（存在 `unmatched` 条目），必须根据报错修正 `findings.json` 中的页码或 `quote`/`context` 后重跑，直至 `unmatchedCount == 0`。

### 第 6 步：强制视觉自检与交付
1. 使用 `read_file` 逐页检查 `<scratch>/previews/p*.png`（至少覆盖全部高密度标注页、跨行高亮页及图片框选页），逐项确认：
   - 高亮起止精准，无单字误标、无误标页眉页脚或水印；
   - 右侧旁注卡片无重叠、无截断、无 `□` 豆腐块乱码、未遮挡正文；
   - 引导线指向准确，严重度色条清晰。
2. 若发现任何视觉瑕疵，立刻调整 `findings.json` 或渲染参数并重新渲染复核。
3. 核验通过后，向用户交付：
   - 标黄旁注版 PDF 的可点击文件路径链接（明确说明原文件未作任何改动）；
   - 按章节整理的简明问题对照表（含物理页码与页脚页码映射）。
