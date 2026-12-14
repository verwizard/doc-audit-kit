# Changelog

All notable changes to `doc-audit-kit` will be documented in this file.

## [2.0.0] - 2026-12-15

### Added
- **Word (`.docx`) 无损审校与标黄批注闭环**：
  - 新增 `docx_inspect.py`：支持纯 XML 结构体检、净正文字数统计（自动跳过 `<w:del>` 修订删除）、未接受修订与遗留批注排查。
  - 新增 `docx_annotate.py`：零 Office/LibreOffice 依赖的纯 ZIP+XML 无损渲染引擎，支持跨 `<w:r>` 连续字符流切分、原生黄色高亮（`<w:highlight>`）、MS Word & WPS 双兼容标准原生批注（`word/comments.xml`，自动兼容既有批注不冲突）以及 `python-docx` 往返完整性自检。
- **申报书确定性交叉核验引擎（`audit_crosscheck.py`）**：
  - 同时支持 `.pdf`（结构化表格抽取 + 文本兜底）与 `.docx` 输入，自动执行团队证件校验位/查重/年龄与 2026 弹性退休/职称结构/人月超限核验、预算算术与自筹配套比例核验、法人/项目名/课题编号跨章节一致性核验、以及国标/专利格式快筛。
  - 全链路强制对 18 位身份证号脱敏（`3101**********1234`），且 `--findings-out` 默认仅导出高置信 `CRITICAL`/`HIGH` 硬冲突进标黄层（宁缺毋滥，加 `--include-info` 可纳入软线索）。
- **零依赖扫描件视觉加速**：`pdf_inspect.py` 新增 `--render-scanned-sheets`（3×3 带红底大字页码接触表拼图）与 `--render-pages --dpi` 高清单页切片。
- **专用只读审校子代理（`agents/doc-auditor.md`）**：面向 50–300 页长文档在独立上下文中完成审校与视觉自检，不授予 `edit_file` 权限，避免撑爆主对话窗口。
- **运行时 Schema 校验、自动化回归测试与双目录同步**：
  - 升级 `findings.schema.json` 至 `v1.1`（Draft-07，100% 向后兼容 `v1`）并新增共享校验模块 `_schema_check.py`。
  - 新增 9 组全合成临时夹具自动化回归测试套件 `tests/run_tests.py` 与镜像同步工具 `tools/sync_plugin.py`。
  - 新增零真实数据的合成标黄效果图 `assets/demo-preview.png`。

### Fixed & Improved
- `pdf_annotate.py`：修复 90°/270° 旋转页与非零原点 `MediaBox` 坐标错位；将卡片折行升级为基于真实字形宽度的 `text_length()` 测量；引入三级自适应防溢出排版（压缩间距 → 微缩字号加宽栏 → 双列排布）；柔化宽表格远距引导线（`stroke_opacity=0.42` 沿下边缘引出）；升级 `page_banner` 为可避让右上角二维码的文字警示徽章；支持跨页断句自动双向标黄。
- `pdf_inspect.py`：修复父级章节 `limitHint` 错绑子节字数上限的 Bug；自动跳过目录页（TOC）；泛化多种页脚与降级一级标题正则；同时输出总中文字数与估算纯正文字数。
- `scan-ai-residue.mjs` & `ai-residue-rules.json`：修复 Word `.docx` 误扫 `<w:del>` 删除修订文本并补齐脚注/尾注与数字 XML 实体解码；新增 PDF 跨页接缝扫描、跨规则重叠去重、跳过已标注版旁注栏、`--profile` 与文件扩展名过滤，并新增 `R07_RAW_MARKDOWN_LEAK`（裸 Markdown 语法残留）与 `W05_INVISIBLE_AI_CHARS`（不可见零宽字符）。
- `render_report.py`：适配 Schema `v1.1`（兼容 PDF 页码与 Word 段落锚点）并新增按来源分布统计。

## [1.1.0] - 2026-12-07

### Added
- 集成 2023–2026 中国国家级科技项目申报书 Deep Research 权威合规知识库（`grant-proposal.md v2.0`：10 份官方政策文件矩阵 + 46 条红队核查规则 `F-01..A-11` + 工程示范分层标尺 + T-30..T-3 提交质控节奏）。
- `ai-residue-rules.json` 增补 `W01` 防卫/训诫口吻规则与 `W04_FORBIDDEN_GRANT_EXPENSE`（国科金发诚〔2026〕764号禁支科目）。
- `scan-ai-residue.mjs` 新增 `--findings-out` 直接导出标准审校 JSON。

## [1.0.0] - 2026-12-06

### Added
- 初始版本发布：零 npm 依赖多格式 AI 残留硬扫描、`pdf_inspect.py`、`pdf_annotate.py`（连续字符流匹配、防豆腐块字形净化、三档样式、防覆盖拦截）、`render_report.py` 与 Antigravity 全局插件封装。
